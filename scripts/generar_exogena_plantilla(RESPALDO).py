import sys
import re
from pathlib import Path
from collections import defaultdict
from copy import copy
from openpyxl import load_workbook


# =========================
# CONFIGURACION AJUSTABLE
# =========================

CONCEPTO_1001_COSTOS_GASTOS = 5016
CONCEPTO_1007_INGRESOS = 4001
CONCEPTO_1008_CXC = 1315
CONCEPTO_1009_CXP = 2205

# Ajustar con el contador si usa otras cuentas
CUENTAS_CESANTIAS_PAGADAS = {
    "510530",
    "520530",
}

TIPO_DOCUMENTO_NIT = 31
TIPO_DOCUMENTO_CC = 13
TIPO_DOCUMENTO_TRABAJADOR = 13
PAIS_COLOMBIA = 169
ENTIDAD_INFORMANTE = 1


# =========================
# UTILIDADES
# =========================

def limpiar_texto(v):
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def normalizar(v):
    s = limpiar_texto(v).upper()
    reemplazos = {
        "Á": "A", "É": "E", "Í": "I", "Ó": "O", "Ú": "U", "Ñ": "N"
    }
    for a, b in reemplazos.items():
        s = s.replace(a, b)
    return s


def limpiar_nit(v):
    s = limpiar_texto(v)
    s = re.sub(r"^NIT[:\s]*", "", s, flags=re.I)
    return re.sub(r"[^\d]", "", s)


def limpiar_cuenta(v):
    return re.sub(r"[^\d]", "", limpiar_texto(v))


def interpretar_tipo_doc(v):
    """
    Convierte TIPO DOC del libro base a:
    - texto: NIT o CC
    - codigo DIAN/exogena: 31 o 13
    """
    s = normalizar(v)
    s = re.sub(r"[^A-Z0-9]", "", s)

    if s in {"CC", "CEDULA", "CEDULADECIUDADANIA", "13"}:
        return "CC", TIPO_DOCUMENTO_CC

    if s in {"NIT", "31"}:
        return "NIT", TIPO_DOCUMENTO_NIT

    return "NIT", TIPO_DOCUMENTO_NIT


def dividir_nombre_cc(tercero):
    """
    Para CC/persona natural, asume que TERCERO viene en este orden:
    PRIMER NOMBRE SEGUNDO NOMBRE PRIMER APELLIDO SEGUNDO APELLIDO

    Ejemplo:
    LUIS FELIPE VARGAS MORALES

    Resultado:
    PRIMER NOMBRE    = LUIS
    SEGUNDO NOMBRE   = FELIPE
    PRIMER APELLIDO  = VARGAS
    SEGUNDO APELLIDO = MORALES
    """
    partes = [p for p in limpiar_texto(tercero).split(" ") if p]

    if len(partes) == 0:
        return {
            "primer_apellido": 0,
            "segundo_apellido": 0,
            "primer_nombre": 0,
            "segundo_nombre": 0,
        }

    if len(partes) == 1:
        return {
            "primer_apellido": 0,
            "segundo_apellido": 0,
            "primer_nombre": partes[0],
            "segundo_nombre": 0,
        }

    if len(partes) == 2:
        return {
            "primer_apellido": partes[1],
            "segundo_apellido": 0,
            "primer_nombre": partes[0],
            "segundo_nombre": 0,
        }

    if len(partes) == 3:
        return {
            "primer_apellido": partes[2],
            "segundo_apellido": 0,
            "primer_nombre": partes[0],
            "segundo_nombre": partes[1],
        }

    return {
        "primer_nombre": partes[0],
        "segundo_nombre": partes[1],
        "primer_apellido": partes[2],
        "segundo_apellido": " ".join(partes[3:]),
    }


def set_tercero_por_tipo_doc(
    row,
    hm,
    tipo_doc_texto,
    tercero,
    col_primer_apellido,
    col_segundo_apellido,
    col_primer_nombre,
    col_segundo_nombre,
    col_razon_social,
):
    """
    Si es CC llena nombres/apellidos y deja razon social en 0.
    Si es NIT llena razon social y deja nombres/apellidos en 0.
    """
    tipo_doc_texto = normalizar(tipo_doc_texto)

    if tipo_doc_texto == "CC":
        n = dividir_nombre_cc(tercero)

        set_col(row, hm, col_primer_apellido, n["primer_apellido"])
        set_col(row, hm, col_segundo_apellido, n["segundo_apellido"])
        set_col(row, hm, col_primer_nombre, n["primer_nombre"])
        set_col(row, hm, col_segundo_nombre, n["segundo_nombre"])
        set_col(row, hm, col_razon_social, 0)

    else:
        set_col(row, hm, col_primer_apellido, 0)
        set_col(row, hm, col_segundo_apellido, 0)
        set_col(row, hm, col_primer_nombre, 0)
        set_col(row, hm, col_segundo_nombre, 0)
        set_col(row, hm, col_razon_social, tercero or 0)


def to_number(v):
    if v is None or v == "":
        return 0.0

    if isinstance(v, (int, float)):
        return float(v)

    s = limpiar_texto(v)
    s = s.replace("$", "").replace(" ", "")

    # Formato colombiano: 1.234.567,89
    if re.match(r"^\d{1,3}(\.\d{3})+,\d+$", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")

    try:
        return float(s)
    except Exception:
        return 0.0


def redondear(v):
    return int(round(float(v or 0)))


def no_vacio(v):
    if v is None:
        return 0
    if isinstance(v, str) and v.strip() == "":
        return 0
    return v


def empieza(cuenta, prefijos):
    return any(str(cuenta).startswith(p) for p in prefijos)


def buscar_header(rows):
    for idx, row in enumerate(rows):
        texto = "|".join(normalizar(x) for x in row)
        tiene_id = (
            "NIT" in texto
            or "DOCUMENTO" in texto
            or "IDENTIFICACION" in texto
            or "CEDULA" in texto
        )
        if tiene_id and "TERCERO" in texto and "CUENTA" in texto:
            return idx
    return -1


def encontrar_columna(headers, opciones):
    headers_norm = [normalizar(h) for h in headers]

    for op in opciones:
        op_norm = normalizar(op)
        for i, h in enumerate(headers_norm):
            if h == op_norm:
                return i

    for op in opciones:
        op_norm = normalizar(op)
        for i, h in enumerate(headers_norm):
            if op_norm in h:
                return i

    return -1


def get_cell_value(row, idx):
    if idx < 0 or idx >= len(row):
        return ""
    return row[idx]


def set_col(row_dict, header_map, aliases, value):
    if isinstance(aliases, str):
        aliases = [aliases]

    for alias in aliases:
        key = header_map.get(normalizar(alias))
        if key is not None:
            row_dict[key] = no_vacio(value)
            return


def base_row(headers):
    return {h: 0 for h in headers if h is not None}


def get_headers(ws):
    headers = [cell.value for cell in ws[1]]

    # Evita escribir datos en columnas vacías que Excel/openpyxl
    # puede detectar por formato, filtro o estilo.
    while headers and (headers[-1] is None or limpiar_texto(headers[-1]) == ""):
        headers.pop()

    return headers


def header_map(headers):
    return {normalizar(h): h for h in headers if h is not None and limpiar_texto(h)}


def limpiar_hoja(ws):
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)


def guardar_estilo_fila_2(ws):
    estilos = {}
    if ws.max_row >= 2:
        for col in range(1, ws.max_column + 1):
            c = ws.cell(2, col)
            estilos[col] = {
                "font": copy(c.font),
                "fill": copy(c.fill),
                "border": copy(c.border),
                "alignment": copy(c.alignment),
                "number_format": c.number_format,
                "protection": copy(c.protection),
            }
    return estilos


def aplicar_estilo(cell, estilo):
    if not estilo:
        return
    cell.font = copy(estilo["font"])
    cell.fill = copy(estilo["fill"])
    cell.border = copy(estilo["border"])
    cell.alignment = copy(estilo["alignment"])
    cell.number_format = estilo["number_format"]
    cell.protection = copy(estilo["protection"])


def escribir_rows(ws, rows):
    headers = get_headers(ws)
    estilos = guardar_estilo_fila_2(ws)
    limpiar_hoja(ws)

    for r_idx, row_data in enumerate(rows, start=2):
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(r_idx, c_idx)
            cell.value = no_vacio(row_data.get(h, 0))
            aplicar_estilo(cell, estilos.get(c_idx))


# =========================
# LECTURA LIBRO BASE
# =========================

def leer_libro_base(excel_path):
    wb = load_workbook(excel_path, data_only=True)
    sheet_name = "Hoja1" if "Hoja1" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    header_idx = buscar_header(rows)

    if header_idx == -1:
        raise Exception("No se encontro encabezado con DOCUMENTO/NIT, TERCERO y CUENTA.")

    headers = rows[header_idx]
    data_rows = rows[header_idx + 1:]

    idx_comp = encontrar_columna(headers, [
        "COMP", "COMPROBANTE", "TIPO COMPROBANTE", "TIPO DE COMPROBANTE",
    ])

    idx_tipo_doc = encontrar_columna(headers, [
        "TIPO DOC", "TIPO_DOC", "TIPO DOCUMENTO", "TIPO DE DOCUMENTO",
    ])

    idx_nit = encontrar_columna(headers, [
        "NIT", "DOCUMENTO", "NUMERO DE IDENTIFICACION", "IDENTIFICACION", "CEDULA", "CC",
    ])

    idx_tercero = encontrar_columna(headers, [
        "TERCERO", "RAZON SOCIAL", "NOMBRE TERCERO", "NOMBRE",
    ])

    idx_cuenta = encontrar_columna(headers, [
        "CUENTA", "CUENTA NO", "CUENTA CONTABLE",
    ])

    idx_debito = encontrar_columna(headers, [
        "SUMA DE DEBITO", "DEBITO", "DÉBITO",
    ])

    idx_credito = encontrar_columna(headers, [
        "SUMA DE CREDITO", "CREDITO", "CRÉDITO",
    ])

    idx_direccion = encontrar_columna(headers, [
        "DIRECCION", "DIRECCIÓN", "DIRECCION TERCERO", "DIRECCIÓN TERCERO",
        "DIRECCION DEL TERCERO", "DIRECCIÓN DEL TERCERO", "DIRECCION BENEFICIARIO",
        "DIRECCIÓN BENEFICIARIO",
    ])

    registros = []

    ultimo_comp = ""
    ultimo_tipo_doc_texto = "NIT"
    ultimo_tipo_doc_codigo = TIPO_DOCUMENTO_NIT
    ultimo_nit = ""
    ultimo_tercero = ""
    direcciones_por_tercero = {}

    for row in data_rows:
        texto_fila = " ".join(limpiar_texto(x).upper() for x in row if x is not None)

        if not texto_fila:
            continue

        if "TOTAL GENERAL" in texto_fila or texto_fila.startswith("TOTAL "):
            continue

        comp_raw = normalizar(get_cell_value(row, idx_comp))
        if comp_raw:
            ultimo_comp = comp_raw
            comp = comp_raw
        else:
            comp = ultimo_comp

        tipo_doc_raw = get_cell_value(row, idx_tipo_doc)
        if limpiar_texto(tipo_doc_raw):
            tipo_doc_texto, tipo_doc_codigo = interpretar_tipo_doc(tipo_doc_raw)
            ultimo_tipo_doc_texto = tipo_doc_texto
            ultimo_tipo_doc_codigo = tipo_doc_codigo
        else:
            tipo_doc_texto = ultimo_tipo_doc_texto
            tipo_doc_codigo = ultimo_tipo_doc_codigo

        nit_raw = limpiar_nit(get_cell_value(row, idx_nit))
        tercero_raw = limpiar_texto(get_cell_value(row, idx_tercero))
        direccion_raw = limpiar_texto(get_cell_value(row, idx_direccion))

        nit = nit_raw or ultimo_nit
        tercero = tercero_raw or ultimo_tercero

        if nit:
            ultimo_nit = nit
        if tercero:
            ultimo_tercero = tercero

        tercero_key = (nit, normalizar(tercero))
        if direccion_raw:
            direccion = direccion_raw
            if nit or tercero:
                direcciones_por_tercero[tercero_key] = direccion_raw
        else:
            direccion = direcciones_por_tercero.get(tercero_key, "")

        cuenta = limpiar_cuenta(get_cell_value(row, idx_cuenta))
        debito = to_number(get_cell_value(row, idx_debito))
        credito = to_number(get_cell_value(row, idx_credito))

        if not cuenta:
            continue

        registros.append({
            "comp": comp,
            "tipo_doc_texto": tipo_doc_texto,
            "tipo_doc_codigo": tipo_doc_codigo,
            "nit": nit,
            "tercero": tercero,
            "direccion": direccion,
            "cuenta": cuenta,
            "debito": debito,
            "credito": credito,
            "saldo_debito": max(debito - credito, 0),
            "saldo_credito": max(credito - debito, 0),
        })

    return registros


# =========================
# REGLAS EXOGENA
# =========================

def clasificar(reg):
    comp = normalizar(reg.get("comp", ""))
    cuenta = reg["cuenta"]
    debito = reg["debito"]
    credito = reg["credito"]

    valor_credito = credito if credito > 0 else debito
    valor_debito = debito if debito > 0 else credito

    # 2276 - Cesantias pagadas al empleado
    if cuenta in CUENTAS_CESANTIAS_PAGADAS:
        return {
            "formato": "2276",
            "concepto": "CESANTIAS_PAGADAS_AL_EMPLEADO",
            "valor": debito,
        }

    # FV = factura de venta: solo cuentas 4 a formato 1007
    if comp == "FV":
        if empieza(cuenta, ["4"]):
            return {
                "formato": "1007",
                "concepto": CONCEPTO_1007_INGRESOS,
                "campo": "INGRESO_BRUTO",
                "valor": valor_credito,
            }

        return {
            "formato": "REVISION",
            "motivo": f"FV_CUENTA_NO_INGRESO_{cuenta}",
            "valor": 0,
        }

    # CE = comprobante de egreso a 1001
    if comp == "CE":
        if cuenta == "236801":
            return {
                "formato": "1001",
                "concepto": CONCEPTO_1001_COSTOS_GASTOS,
                "campo": "RETENCION_COMUN",
                "valor": valor_credito,
            }

        if empieza(cuenta, ["2365"]):
            return {
                "formato": "1001",
                "concepto": CONCEPTO_1001_COSTOS_GASTOS,
                "campo": "RETENCION_EN_LA_FUENTE",
                "valor": valor_credito,
            }

        if cuenta == "240802":
            return {
                "formato": "1001",
                "concepto": CONCEPTO_1001_COSTOS_GASTOS,
                "campo": "IVA_DEDUCIBLE",
                "valor": valor_debito,
            }

        # Pago o abono en cuenta deducible.
        # Debe tomar únicamente cuentas de costos y gastos: 5xxxxx y 6xxxxx.
        if empieza(cuenta, ["5", "6"]):
            return {
                "formato": "1001",
                "concepto": CONCEPTO_1001_COSTOS_GASTOS,
                "campo": "PAGO_DEDUCIBLE",
                "valor": valor_debito,
            }

        return {
            "formato": "REVISION",
            "motivo": f"CE_CUENTA_NO_MAPEADA_1001_{cuenta}",
            "valor": 0,
        }

    # Respaldo para libros sin COMP
    if cuenta == "236801":
        return {
            "formato": "1001",
            "concepto": CONCEPTO_1001_COSTOS_GASTOS,
            "campo": "RETENCION_COMUN",
            "valor": valor_credito,
        }

    if empieza(cuenta, ["2365"]):
        return {
            "formato": "1001",
            "concepto": CONCEPTO_1001_COSTOS_GASTOS,
            "campo": "RETENCION_EN_LA_FUENTE",
            "valor": valor_credito,
        }

    if cuenta == "240802":
        return {
            "formato": "1001",
            "concepto": CONCEPTO_1001_COSTOS_GASTOS,
            "campo": "IVA_DEDUCIBLE",
            "valor": valor_debito,
        }

    if empieza(cuenta, ["5", "6"]):
        return {
            "formato": "1001",
            "concepto": CONCEPTO_1001_COSTOS_GASTOS,
            "campo": "PAGO_DEDUCIBLE",
            "valor": valor_debito,
        }

    if empieza(cuenta, ["4"]):
        return {
            "formato": "1007",
            "concepto": CONCEPTO_1007_INGRESOS,
            "campo": "INGRESO_BRUTO",
            "valor": valor_credito,
        }

    if empieza(cuenta, ["13"]):
        return {
            "formato": "1008",
            "concepto": CONCEPTO_1008_CXC,
            "campo": "SALDO_CXC",
            "valor": reg["saldo_debito"],
        }

    if empieza(cuenta, ["22", "23", "24", "25"]):
        return {
            "formato": "1009",
            "concepto": CONCEPTO_1009_CXP,
            "campo": "SALDO_CXP",
            "valor": reg["saldo_credito"],
        }

    return {
        "formato": "REVISION",
        "motivo": f"SIN_REGLA_EXOGENA_COMP_{comp}_CUENTA_{cuenta}",
        "valor": 0,
    }


# =========================
# GENERACION DE FILAS
# =========================

def meta_grupo(g, reg):
    g["tipo_doc_texto"] = reg.get("tipo_doc_texto", g.get("tipo_doc_texto", "NIT"))
    g["tipo_doc_codigo"] = reg.get("tipo_doc_codigo", g.get("tipo_doc_codigo", TIPO_DOCUMENTO_NIT))
    g["comp"] = reg.get("comp", g.get("comp", ""))

    direccion = limpiar_texto(reg.get("direccion", ""))
    if direccion:
        g["direccion"] = direccion
    elif "direccion" not in g:
        g["direccion"] = 0


def generar_datos(registros):
    g1001 = defaultdict(lambda: {
        "pago_deducible": 0,
        "pago_no_deducible": 0,
        "iva_deducible": 0,
        "iva_no_deducible": 0,
        "retefuente": 0,
        "retefuente_asumida": 0,
        "retencion_comun": 0,
        "retencion_domicilio": 0,
        "direccion": 0,
        "cuentas": set(),
    })

    g1007 = defaultdict(lambda: {
        "ingresos": 0,
        "devoluciones": 0,
        "direccion": 0,
        "cuentas": set(),
    })

    g1008 = defaultdict(lambda: {
        "saldo": 0,
        "direccion": 0,
        "cuentas": set(),
    })

    g1009 = defaultdict(lambda: {
        "saldo": 0,
        "direccion": 0,
        "cuentas": set(),
    })

    g2276 = defaultdict(lambda: {
        "cesantias_pagadas": 0,
        "direccion": 0,
        "cuentas": set(),
    })

    revision = []

    for reg in registros:
        nit = reg.get("nit", "")
        tercero = reg.get("tercero", "")
        cuenta = reg.get("cuenta", "")

        regla = clasificar(reg)
        formato = regla.get("formato", "REVISION")
        valor = redondear(regla.get("valor", 0))

        if not nit:
            revision.append({**reg, "motivo": "NIT_O_DOCUMENTO_VACIO"})
            continue

        if formato == "REVISION":
            revision.append({**reg, "motivo": regla.get("motivo", "REVISAR")})
            continue

        if valor <= 0:
            revision.append({
                **reg,
                "motivo": "VALOR_CERO_O_NEGATIVO",
                "formato": formato,
            })
            continue

        if formato == "1001":
            key = (regla["concepto"], nit, tercero)
            meta_grupo(g1001[key], reg)
            g1001[key]["cuentas"].add(cuenta)

            campo = regla.get("campo")
            if campo == "PAGO_DEDUCIBLE":
                g1001[key]["pago_deducible"] += valor
            elif campo == "IVA_DEDUCIBLE":
                g1001[key]["iva_deducible"] += valor
            elif campo == "RETENCION_EN_LA_FUENTE":
                g1001[key]["retefuente"] += valor
            elif campo == "RETENCION_COMUN":
                g1001[key]["retencion_comun"] += valor
            else:
                revision.append({**reg, "motivo": f"CAMPO_1001_NO_RECONOCIDO_{campo}", "formato": formato})

        elif formato == "1007":
            key = (regla["concepto"], nit, tercero)
            meta_grupo(g1007[key], reg)
            g1007[key]["ingresos"] += valor
            g1007[key]["cuentas"].add(cuenta)

        elif formato == "1008":
            key = (regla["concepto"], nit, tercero)
            meta_grupo(g1008[key], reg)
            g1008[key]["saldo"] += valor
            g1008[key]["cuentas"].add(cuenta)

        elif formato == "1009":
            key = (regla["concepto"], nit, tercero)
            meta_grupo(g1009[key], reg)
            g1009[key]["saldo"] += valor
            g1009[key]["cuentas"].add(cuenta)

        elif formato == "2276":
            key = (nit, tercero)
            meta_grupo(g2276[key], reg)
            g2276[key]["cesantias_pagadas"] += valor
            g2276[key]["cuentas"].add(cuenta)

        else:
            revision.append({**reg, "motivo": f"FORMATO_NO_RECONOCIDO_{formato}"})

    return g1001, g1007, g1008, g1009, g2276, revision


def rows_1001(ws, grupos):
    headers = get_headers(ws)
    hm = header_map(headers)
    rows = []

    for (concepto, nit, tercero), g in grupos.items():
        row = base_row(headers)
        tipo_doc_texto = g.get("tipo_doc_texto", "NIT")
        tipo_doc_codigo = g.get("tipo_doc_codigo", TIPO_DOCUMENTO_NIT)

        set_col(row, hm, "CONCEPTO", concepto)
        set_col(row, hm, "TIPO DE DOCUMENTO", tipo_doc_codigo)
        set_col(row, hm, "NUMERO DE IDENTIFICACION", nit)

        set_tercero_por_tipo_doc(
            row, hm, tipo_doc_texto, tercero,
            "PRIMER APELLIDO",
            "SEGUNDO APELLIDO",
            "PRIMER NOMBRE",
            ["SEGUNDO NOMBRE", "OTROS NOMBRES"],
            "RAZON SOCIAL",
        )

        set_col(row, hm, "DIRECCION", g.get("direccion", 0))
        set_col(row, hm, "CODIGO DPTO", 0)
        set_col(row, hm, "CODIGO MCP", 0)
        set_col(row, hm, "PAIS DE RECIDENCIA O DOMICILIO", PAIS_COLOMBIA)
        set_col(row, hm, "PAGO O ABONO EN CUENTA DEDUCIBLE", g["pago_deducible"])
        set_col(row, hm, "PAGO O ABONO EN CUENTA NO DEDUCIBLE", g["pago_no_deducible"])
        set_col(row, hm, "IVA MAYOR VALOR DEL COSTO O GASTO DEDUCIBLE", g["iva_deducible"])
        set_col(row, hm, "IVA MAYOR VALOR DEL COSTO O GASTO NO DEDUCIBLE", g["iva_no_deducible"])
        set_col(row, hm, "RETENCION EN LA FUENTE PRANTICADA RENTA", g["retefuente"])
        set_col(row, hm, "RETENCION EN LA FUENTE ASUMIDA", g["retefuente_asumida"])
        set_col(row, hm, "RETENCION COMUN", g["retencion_comun"])
        set_col(row, hm, "RETENCION DOMICILIO", g["retencion_domicilio"])
        rows.append(row)

    return rows


def rows_1007(ws, grupos):
    headers = get_headers(ws)
    hm = header_map(headers)
    rows = []

    for (concepto, nit, tercero), g in grupos.items():
        row = base_row(headers)
        tipo_doc_texto = g.get("tipo_doc_texto", "NIT")
        tipo_doc_codigo = g.get("tipo_doc_codigo", TIPO_DOCUMENTO_NIT)

        set_col(row, hm, "Concepto", concepto)
        set_col(row, hm, "Tipo de Documento", tipo_doc_codigo)
        set_col(row, hm, "Numero de Identificacion", nit)
        set_tercero_por_tipo_doc(
            row, hm, tipo_doc_texto, tercero,
            "Primer Apellido del Informado",
            "segundo apellido del informado",
            "primer nombre del informado",
            "otros nombres del informado",
            "razon social del informado",
        )
        set_col(row, hm, "pais", PAIS_COLOMBIA)
        set_col(row, hm, "ingresos brutos recibidos", g["ingresos"])
        set_col(row, hm, "devoluciones rebajas y descuentos", g["devoluciones"])
        rows.append(row)

    return rows


def rows_1008(ws, grupos):
    headers = get_headers(ws)
    hm = header_map(headers)
    rows = []

    for (concepto, nit, tercero), g in grupos.items():
        row = base_row(headers)
        tipo_doc_texto = g.get("tipo_doc_texto", "NIT")
        tipo_doc_codigo = g.get("tipo_doc_codigo", TIPO_DOCUMENTO_NIT)

        set_col(row, hm, "Concepto", concepto)
        set_col(row, hm, "Tipo de Documento", tipo_doc_codigo)
        set_col(row, hm, "Numero de Identificacion", nit)
        set_col(row, hm, "DV", 0)
        set_tercero_por_tipo_doc(
            row, hm, tipo_doc_texto, tercero,
            "Primer Apellido del deudor",
            "segundo apellido del deudor",
            "primer nombre del deudor",
            "otros nombres del deudor",
            "razon social del deudor",
        )
        set_col(row, hm, "direccion", g.get("direccion", 0))
        set_col(row, hm, "codigo dpto", 0)
        set_col(row, hm, "codigo mcp", 0)
        set_col(row, hm, "pais de residencia o domicilio", PAIS_COLOMBIA)
        set_col(row, hm, "saldo cuentas por cobrar al 31-12", g["saldo"])
        rows.append(row)

    return rows


def rows_1009(ws, grupos):
    headers = get_headers(ws)
    hm = header_map(headers)
    rows = []

    for (concepto, nit, tercero), g in grupos.items():
        row = base_row(headers)
        tipo_doc_texto = g.get("tipo_doc_texto", "NIT")
        tipo_doc_codigo = g.get("tipo_doc_codigo", TIPO_DOCUMENTO_NIT)

        set_col(row, hm, "Concepto", concepto)
        set_col(row, hm, "Tipo de Documento", tipo_doc_codigo)
        set_col(row, hm, "Numero de Identificacion acreedor", nit)
        set_col(row, hm, "DV", 0)
        set_tercero_por_tipo_doc(
            row, hm, tipo_doc_texto, tercero,
            ["Primer Apellido del acreedor", "Primer Apellido del deudor"],
            ["segundo apellido del acreedor", "segundo apellido del deudor"],
            ["primer nombre del acreedor", "primer nombre del deudor"],
            ["otros nombres del acreedor", "otros nombres del deudor"],
            ["razon social del acreedor", "razon social del deudor"],
        )
        set_col(row, hm, "direccion", g.get("direccion", 0))
        set_col(row, hm, "codigo dpto", 0)
        set_col(row, hm, "codigo mcp", 0)
        set_col(row, hm, "pais de residencia o domicilio", PAIS_COLOMBIA)
        set_col(row, hm, "saldo cuentas por pagar al 31-12", g["saldo"])
        rows.append(row)

    return rows


def rows_2276(ws, grupos):
    headers = get_headers(ws)
    hm = header_map(headers)
    rows = []

    for (nit, tercero), g in grupos.items():
        row = base_row(headers)
        tipo_doc_texto = g.get("tipo_doc_texto", "CC")
        tipo_doc_codigo = g.get("tipo_doc_codigo", TIPO_DOCUMENTO_TRABAJADOR)

        set_col(row, hm, "ENTIDAD INFORMANTE", ENTIDAD_INFORMANTE)
        set_col(row, hm, "TIPO DE DOCUMENTO DEL BENEFICIARIO", tipo_doc_codigo)
        set_col(row, hm, "NUMERO DE IDENTIFICACION DEL BENEFICIARIO", nit)

        if normalizar(tipo_doc_texto) == "CC":
            n = dividir_nombre_cc(tercero)
            set_col(row, hm, "PRIMER APELLIDO DEL BENEFICIARIO", n["primer_apellido"])
            set_col(row, hm, "SEGUNDO APELLIDO DEL BENEFICIARIO", n["segundo_apellido"])
            set_col(row, hm, "PRIMER NOMBRE DEL BENEFICIARIO", n["primer_nombre"])
            set_col(row, hm, "OTROS NOMBRES DE BENEFICIARIO", n["segundo_nombre"])
        else:
            set_col(row, hm, "PRIMER APELLIDO DEL BENEFICIARIO", 0)
            set_col(row, hm, "SEGUNDO APELLIDO DEL BENEFICIARIO", 0)
            set_col(row, hm, "PRIMER NOMBRE DEL BENEFICIARIO", 0)
            set_col(row, hm, "OTROS NOMBRES DE BENEFICIARIO", 0)

        set_col(row, hm, "DIRECCION DEL BENEFICIARIO", g.get("direccion", 0))
        set_col(row, hm, "DEPARTAMENTO DEL BENEFICIARIO", 0)
        set_col(row, hm, "MUNICIPIO DEL BENEFICIARIO", 0)
        set_col(row, hm, "PAIS DEL BENEFICIARIO", PAIS_COLOMBIA)
        set_col(row, hm, "CESANTIAS PAGADAS AL EMPLEADO", g["cesantias_pagadas"])
        rows.append(row)

    return rows


def crear_revision(wb, revision):
    if "REVISION" in wb.sheetnames:
        ws = wb["REVISION"]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet("REVISION")

    headers = [
        "COMP",
        "TIPO DOC",
        "NIT/DOCUMENTO",
        "TERCERO",
        "DIRECCION",
        "CUENTA",
        "DEBITO",
        "CREDITO",
        "MOTIVO",
    ]

    ws.append(headers)

    for r in revision:
        ws.append([
            no_vacio(r.get("comp")),
            no_vacio(r.get("tipo_doc_texto")),
            no_vacio(r.get("nit")),
            no_vacio(r.get("tercero")),
            no_vacio(r.get("direccion")),
            no_vacio(r.get("cuenta")),
            redondear(r.get("debito", 0)),
            redondear(r.get("credito", 0)),
            no_vacio(r.get("motivo")),
        ])


def main():
    if len(sys.argv) < 4:
        print("USO: python generar_exogena_plantilla.py libro.xlsx plantilla.xlsx salida.xlsx")
        sys.exit(1)

    libro_path = Path(sys.argv[1])
    plantilla_path = Path(sys.argv[2])
    salida_path = Path(sys.argv[3])

    if not libro_path.exists():
        raise Exception(f"No existe libro base: {libro_path}")

    if not plantilla_path.exists():
        raise Exception(f"No existe plantilla: {plantilla_path}")

    salida_path.parent.mkdir(parents=True, exist_ok=True)

    registros = leer_libro_base(libro_path)
    g1001, g1007, g1008, g1009, g2276, revision = generar_datos(registros)

    wb = load_workbook(plantilla_path)

    escribir_rows(wb["1001 COSTOS Y GASTOS"], rows_1001(wb["1001 COSTOS Y GASTOS"], g1001))
    escribir_rows(wb["1007 INGRESOS RECIBIDOS"], rows_1007(wb["1007 INGRESOS RECIBIDOS"], g1007))
    escribir_rows(wb["1008 POR COBRAR"], rows_1008(wb["1008 POR COBRAR"], g1008))
    escribir_rows(wb["1009 CUENTA POR PAGAR"], rows_1009(wb["1009 CUENTA POR PAGAR"], g1009))
    escribir_rows(wb["2276 TRABAJADOR"], rows_2276(wb["2276 TRABAJADOR"], g2276))

    crear_revision(wb, revision)
    wb.save(salida_path)

    print(f"OK|archivo_generado={salida_path}|registros={len(registros)}|revision={len(revision)}")


if __name__ == "__main__":
    main()
