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

# Formato 1008 versión 7 - Saldos de cuentas por cobrar
CONCEPTO_1008_CLIENTES = 1315
CONCEPTO_1008_SOCIOS_VINCULADOS = 1316
CONCEPTO_1008_OTRAS_CXC = 1317
CONCEPTO_1008_DETERIORO_CARTERA = 1318

# Formato 1009 versión 7 - Saldos de cuentas por pagar
CONCEPTO_1009_PROVEEDORES = 2201
CONCEPTO_1009_SOCIOS_VINCULADOS = 2202
CONCEPTO_1009_OBLIGACIONES_FINANCIERAS = 2203
CONCEPTO_1009_IMPUESTOS = 2204
CONCEPTO_1009_DEMAS_PASIVOS = 2206
CONCEPTO_1009_CALCULO_ACTUARIAL = 2207
CONCEPTO_1009_INGRESOS_DIFERIDOS = 2212
CONCEPTO_1009_PARAFISCALES_SALUD_PENSION_CESANTIAS = 2214
CONCEPTO_1009_PASIVOS_LABORALES = 2215

CONCEPTO_1009_VINCULADOS_SOCIOS = 2202
CONCEPTO_1009_LABORALES = 2215

# Cuentas que se llevan a la hoja 2276 TRABAJADOR para esta empresa específica.
# Se mapean a columnas específicas del formato 2276.
# Si el nombre de una columna en la plantilla cambia levemente, los alias de
# COLUMNAS_2276_ALIASES ayudan a encontrarla.
CUENTAS_2276_EMPRESA = {
    "237005",
    "238030",
    "251505",
    "510506",
    "510515",
    "510518",
    "510521",
    "510527",
    "510530",
    "510533",
    "510536",
    "510539",
    "510548",
    "510551",
    "510559",
    "510568",
    "510569",
    "510570",
    "510571",
    "510572",
    "510573",
    "510575",
    "510578",
    "23650501",
}

# Mapeo de cuenta contable -> campo interno 2276.
# Ajustado con base en el PRIMER MAPEO confirmado por el usuario.
CUENTA_A_CAMPO_2276 = {
    # 510506, 510515 -> Pago por salarios
    "510506": "PAGO_POR_SALARIOS",
    "510515": "PAGO_POR_SALARIOS",

    # 510518 -> Pago por comisiones
    "510518": "PAGO_POR_COMISIONES",

    # 510521 -> Pago por viáticos
    "510521": "PAGO_POR_VIATICOS",

    # 510536, 510539 -> Pago por prestaciones sociales
    "510536": "PAGO_POR_PRESTACIONES_SOCIALES",
    "510539": "PAGO_POR_PRESTACIONES_SOCIALES",

    # 510530, 510533 -> Auxilio de cesantías e intereses a las cesantías
    # Corrección: 251505 NO alimenta "CESANTIAS PAGADAS AL EMPLEADO".
    # Se conserva en CUENTAS_2276_EMPRESA para que quede en Pendientes/Revisión.
    "510530": "AUXILIO_CESANTIAS_INTERESES",
    "510533": "AUXILIO_CESANTIAS_INTERESES",

    # 510559 -> Pensiones de jubilación, vejez o invalidez
    "510559": "PENSIONES_JUBILACION",

    # 510569 -> Aportes por salud
    # Corrección: 237005 NO debe ir con 510569.
    # Se conserva en CUENTAS_2276_EMPRESA para que quede en Pendientes/Revisión.
    "510569": "APORTES_SALUD",

    # 510570 -> Aportes a pensión
    # Corrección: 238030 NO debe ir con 510570.
    # Se conserva en CUENTAS_2276_EMPRESA para que quede en Pendientes/Revisión.
    "510570": "APORTES_PENSION",

    # 23650501 -> Retención en la fuente por rentas de trabajo
    "23650501": "RETENCION_FUENTE_RENTAS_TRABAJO",

    # Otros pagos
    "510527": "OTROS_PAGOS",
    "510548": "OTROS_PAGOS",
    "510551": "OTROS_PAGOS",
    "510568": "OTROS_PAGOS",
    "510571": "OTROS_PAGOS",
    "510572": "OTROS_PAGOS",
    "510573": "OTROS_PAGOS",
    "510575": "OTROS_PAGOS",
    "510578": "OTROS_PAGOS",
}

# Campos que suman para TOTAL INGRESOS BRUTOS POR RENTAS DE TRABAJO.
CAMPOS_2276_INGRESO_BRUTO = {
    "PAGO_POR_SALARIOS",
    "PAGO_POR_EMOLUMENTOS_ECLESIASTICOS",
    "PAGOS_BONOS_ELECTRONICOS",
    "EXCESO_SALARIO_BASICO_OFICIALES",
    "PAGO_POR_HONORARIOS",
    "PAGO_POR_SERVICIOS",
    "PAGO_POR_COMISIONES",
    "PAGO_POR_PRESTACIONES_SOCIALES",
    "PAGO_POR_VIATICOS",
    "PAGO_POR_GASTOS_REPRESENTACION",
    "PAGO_COMPENSACION_TRABAJO_COOPERATIVO",
    "OTROS_PAGOS",
    "AUXILIO_CESANTIAS_INTERESES",
    "PENSIONES_JUBILACION",
}

# Alias de encabezados reales del formato 2276.
# La función set_col() también hace búsqueda flexible por texto normalizado.
COLUMNAS_2276_ALIASES = {
    # Encabezados exactos de la plantilla enviada.
    # Se conservan alias adicionales por seguridad ante tildes, saltos de línea o cambios menores.
    "PAGO_POR_SALARIOS": [
        "PAGO DEL SALARIO DEL BENEFICIARIO",
        "PAGO POR SALARIOS",
        "PAGOS POR SALARIOS",
    ],
    "PAGO_POR_EMOLUMENTOS_ECLESIASTICOS": [
        "PAGO POR EMOLUMENTOS ECLESIASTICOS",
        "PAGP POR EMOLUMENTOS ECLESIASTICOS",
        "PAGO POR EMOLUMENTOS ECLESIÁSTICOS",
    ],
    "PAGOS_BONOS_ELECTRONICOS": [
        "PAGOS REALIZADOS CON BONOS CHEQUES TARJETAS",
        "PAGOS REALIZADOS CON BONOS ELECTRONICOS O DE PAPEL DE SERVICIO CANASTA Y TARJETAS",
        "PAGOS REALIZADOS CON BONOS ELECTRÓNICOS O DE PAPEL DE SERVICIO CANASTA Y TARJETAS",
    ],
    "EXCESO_SALARIO_BASICO_OFICIALES": [
        "VALOR DEL EXCESO LOS PAGOS POR ALIMENTACION MAYOR A 41",
        "VALOR DEL EXCESO DE LOS PAGOS POR ALIMENTACION MAYOR A 41",
        "VALOR DEL EXCESO DEL SALARIO BASICO DE OFICIALES Y SUBOFICIALES",
        "VALOR DEL EXCESO DEL SALARIO BÁSICO DE OFICIALES Y SUBOFICIALES",
    ],
    "PAGO_POR_HONORARIOS": [
        "PAGO POR HONORARIOS",
    ],
    "PAGO_POR_SERVICIOS": [
        "PAGO POR SERVICIOS",
    ],
    "PAGO_POR_COMISIONES": [
        "PAGO POR COMISIONES",
    ],
    "PAGO_POR_PRESTACIONES_SOCIALES": [
        "PAGO POR PRESTACIONES SOCIALES",
    ],
    "PAGO_POR_VIATICOS": [
        "PAGO POR VIATICOS",
        "PAGO POR VIÁTICOS",
    ],
    "PAGO_POR_GASTOS_REPRESENTACION": [
        "PAGOS POR GASTOS DE REPRESENTACION",
        "PAGO POR GASTOS DE REPRESENTACION",
        "PAGO POR GASTOS DE REPRESENTACIÓN",
    ],
    "PAGO_COMPENSACION_TRABAJO_COOPERATIVO": [
        "PAGO POR COMPENSACIONES",
        "PAGO POR COMPENSACIONES TRABAJO ASOCIADO COOPERATIVO",
        "PAGO POR COMPENSACION TRABAJO ASOCIADO COOPERATIVO",
        "PAGO POR COMPENSACIÓN TRABAJO ASOCIADO COOPERATIVO",
    ],
    "VALOR_APOYO_ECONOMICO": [
        "VALOR APOYO ECONOMICO",
        "VALOR APOYO ECONÓMICO",
    ],
    "OTROS_PAGOS": [
        "OTROS PAGOS",
        "OTRO PAGOS",
        "OTROS PAGOS GRAVADOS",
    ],
    "AUXILIO_CESANTIAS_INTERESES": [
        "CESANTIAS PAGADAS AL EMPLEADO",
        "CESANTÍAS PAGADAS AL EMPLEADO",
        "AUXILIO DE CESANTIAS E INTERESES A LAS CESANTIAS",
        "AUXILIO DE CESANTÍAS E INTERESES A LAS CESANTÍAS",
    ],
    "PENSIONES_JUBILACION": [
        "PENSIONES DE JUBILACION VEJEZ O INVALIDEZ",
        "PENSIONES DE JUBILACIÓN VEJEZ O INVALIDEZ",
    ],
    "TOTAL_INGRESOS_BRUTOS": [
        "TOTAL INGRESOS BRUTOS POR RENTAS DE TRABAJO",
        "TOTAL INGRESOS BRUTOS POR RENTAS DE TRABAJO Y PENSIONES",
    ],
    "APORTES_SALUD": [
        "APORTES POR SALUD A CARGO DEL TRABAJADOR",
        "APORTES OBLIGATORIOS POR SALUD",
        "APORTES POR SALUD",
    ],
    "APORTES_PENSION": [
        "APORTES OBLIGATORIOS A FONDOS DE PENSION A CARGO DEL TRABAJADOR",
        "APORTES OBLIGATORIOS A FONDOS DE PENSIÓN A CARGO DEL TRABAJADOR",
        "APORTES OBLIGATORIOS A FONDOS DE PENSIONES Y SOLIDARIDAD PENSIONAL",
        "APORTES OBLIGATORIOS A FONDOS DE PENSIONES",
        "APORTES A PENSIONES",
    ],
    "APORTES_VOLUNTARIOS_PENSION": [
        "APORTES VOLUNTARIOS A FONDOS DE PENSIONES",
        "APORTES VOLUNTARIOS A FONDOS DE PENSIONES VOLUNTARIAS",
    ],
    "APORTES_AFC": [
        "APORTES A CUENTAS AFC",
    ],
    "APORTES_AVC": [
        "APORTES A CUENTAS AVC",
    ],
    "RETENCION_FUENTE_RENTAS_TRABAJO": [
        "VALOR DE LAS RETENCIONES EN LA FUENTE POR PAGO DE RENTA DE TRABAJO O PENSION",
        "VALOR DE LAS RETENCIONES EN LA FUENTE POR PAGO DE RENTA DE TRABAJO O PENSIÓN",
        "VALOR DE LAS RETENCIONES EN LA FUENTE POR PAGOS DE RENTAS DE TRABAJO O PENSIONES",
        "VALOR DE LAS RETENCIONES EN LA FUENTE POR RENTAS DE TRABAJO",
        "RETENCION EN LA FUENTE POR RENTAS DE TRABAJO",
        "RETENCIÓN EN LA FUENTE POR RENTAS DE TRABAJO",
    ],
    "IVA_MAYOR_VALOR_COSTO_GASTO": [
        "IMPUESTOS SOBRE LAS VENTAS IVA MAYOR VALOR DEL COSTO O GASTO",
    ],
    "RETENCION_IVA": [
        "RETENCION EN LA FUENTE A TITULO DE IMPUESTOS SOBRE LAS VENTAS IVA",
        "RETENCIÓN EN LA FUENTE A TÍTULO DE IMPUESTOS SOBRE LAS VENTAS IVA",
    ],
}

# Cuenta IVA deducible por defecto para empresas normales
CUENTAS_IVA_DEDUCIBLE = {"240802"}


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


def limpiar_codigo_geografico(v, longitud=None):
    """
    Limpia códigos de departamento/municipio manteniendo el dato del libro base.

    Mapeo aplicado:
    - DEPARTAMENTAL -> CODIGO DPTO
    - MUNICIPAL     -> CODIGO MCP

    Solo normaliza valores que Excel puede leer como número:
    - 5   -> 05 cuando longitud=2
    - 1   -> 001 cuando longitud=3
    - 5.0 -> 05
    No cruza ni invierte columnas.
    """
    s = limpiar_texto(v)
    if not s:
        return 0

    # Excel puede convertir códigos con ceros a la izquierda en números tipo 5.0
    if re.match(r"^\d+\.0$", s):
        s = s[:-2]

    digitos = re.sub(r"[^\d]", "", s)
    if not digitos:
        return 0

    if int(digitos) == 0:
        return 0

    if longitud and len(digitos) < longitud:
        digitos = digitos.zfill(longitud)

    return digitos

def configurar_cuentas_empresa():
    """
    Permite cambiar cuentas de IVA deducible por empresa,
    sin afectar a las demás.

    Ejemplo desde n8n:
    "240812,240814,240815,240817"
    """
    global CUENTAS_IVA_DEDUCIBLE

    if len(sys.argv) >= 5:
        cuentas_arg = limpiar_texto(sys.argv[4])

        cuentas = {
            limpiar_cuenta(x)
            for x in re.split(r"[;,|]", cuentas_arg)
            if limpiar_cuenta(x)
        }

        if cuentas:
            CUENTAS_IVA_DEDUCIBLE = cuentas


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


def es_tipo_doc_cc(tipo_doc_texto="", tipo_doc_codigo=None):
    """
    Detecta persona natural/CC aunque el dato venga como:
    CC, Cédula, Cédula de ciudadanía, 13 o solo codigo 13.
    """
    s = normalizar(tipo_doc_texto)
    s = re.sub(r"[^A-Z0-9]", "", s)

    codigo = limpiar_texto(tipo_doc_codigo)
    if codigo.endswith(".0"):
        codigo = codigo[:-2]
    codigo = re.sub(r"[^\d]", "", codigo)

    return s in {"CC", "CEDULA", "CEDULADECIUDADANIA", "13"} or codigo == "13"


def inferir_tipo_doc_por_datos(nit="", tercero=""):
    """
    Respaldo cuando la columna TIPO DOC viene vacía en una fila nueva.

    Regla segura:
    - Si el libro dice CC/13, se respeta CC.
    - Si el libro dice NIT/31, se respeta NIT.
    - Si viene vacío, NO se hereda ciegamente el tipo del tercero anterior.
      Se asume NIT por defecto, especialmente para empresas.

    Esto evita que después de un registro CC todas las empresas siguientes
    queden como CC por arrastre.
    """
    t = normalizar(tercero)
    t_compacto = re.sub(r"[^A-Z0-9]", "", t)

    palabras_empresa = {
        "SAS", "SA", "LTDA", "LIMITADA", "EU", "ESP", "IPS", "EPS",
        "FONDO", "BANCO", "CAJA", "COMPANIA", "CORPORACION", "UNIVERSIDAD",
        "COOPERATIVA", "FUNDACION", "ASOCIACION", "EMPRESA", "SOCIEDAD",
        "MINISTERIO", "MUNICIPIO", "ALCALDIA", "GOBERNACION", "NIT",
    }

    for palabra in palabras_empresa:
        if palabra in t_compacto:
            return "NIT", TIPO_DOCUMENTO_NIT

    # Respaldo conservador: si no está explícito como CC, se reporta como NIT.
    return "NIT", TIPO_DOCUMENTO_NIT



def es_nombre_empresa(tercero):
    """
    Detecta nombres de empresas usando tokens completos, no subcadenas.

    Corrección importante:
    Antes se usaba algo como "SA" in compacto o "S A" in texto.
    Eso marcaba como empresa a personas naturales, por ejemplo:
    - CARLOS ALBERTO...
    - ... SANCHEZ ...
    - ... SALAMANCA ...
    porque contienen "SA" o "S A" dentro del nombre.

    Ahora solo se considera empresa si aparecen tokens empresariales completos
    o frases empresariales completas.
    """
    t = normalizar(tercero)
    if not t:
        return False

    tokens = [x for x in re.split(r"[^A-Z0-9]+", t) if x]
    palabras = set(tokens)

    tokens_empresa = {
        "SAS", "LTDA", "LIMITADA", "ESP", "IPS", "EPS",
        "FONDO", "BANCO", "CAJA", "COMPANIA", "COMPANY",
        "CORPORACION", "CORP", "UNIVERSIDAD", "COOPERATIVA", "FUNDACION",
        "ASOCIACION", "EMPRESA", "SOCIEDAD", "MINISTERIO", "MUNICIPIO",
        "ALCALDIA", "GOBERNACION", "DISTRIBUIDORA", "COMERCIALIZADORA",
        "INVERSIONES", "INDUSTRIAS", "SERVICIOS", "SOLUCIONES", "GRUPO",
        "CLINICA", "HOSPITAL", "LABORATORIO", "CENTRO", "CONSTRUCTORA",
        "TRANSPORTES", "ALIMENTOS", "FERRETERIA", "FERRELECTRICOS",
    }

    if palabras.intersection(tokens_empresa):
        return True

    # S.A., S A, S.A.S. y similares solo cuentan si aparecen como tokens separados,
    # no como letras pegadas dentro de nombres/apellidos.
    for patron in [
        r"\bS\s*A\s*S\b",
        r"\bS\s*A\b",
        r"\bL\s*T\s*D\s*A\b",
        r"\bE\s*S\s*P\b",
        r"\bE\s*P\s*S\b",
        r"\bI\s*P\s*S\b",
    ]:
        if re.search(patron, t):
            return True

    frases_empresa = [
        "SOCIEDAD POR ACCIONES SIMPLIFICADA",
        "SOCIEDAD ANONIMA",
        "RESPONSABILIDAD LIMITADA",
    ]
    return any(frase in t for frase in frases_empresa)

def es_nit_o_empresa(tipo_doc_texto="", tipo_doc_codigo=None, tercero=""):
    """
    Decide si debe tratarse como NIT/razón social.

    Regla corregida:
    - Si el libro base dice CC/13, se respeta como persona natural.
      En ese caso NO se llena RAZON SOCIAL.
    - Solo se trata como NIT si el tipo documento dice NIT/31.
    - Si el tipo documento viene vacío o no reconocido, se usa el nombre
      del tercero como respaldo para detectar empresas.
    """
    s = normalizar(tipo_doc_texto)
    s = re.sub(r"[^A-Z0-9]", "", s)

    codigo = limpiar_texto(tipo_doc_codigo)
    if codigo.endswith(".0"):
        codigo = codigo[:-2]
    codigo = re.sub(r"[^\d]", "", codigo)

    # PRIORIDAD MÁXIMA:
    # Si el Excel dice CC o 13, se respeta CC aunque el nombre tenga palabras
    # que parezcan empresa. Así RAZON SOCIAL queda en 0/vacío.
    if s in {"CC", "CEDULA", "CEDULADECIUDADANIA", "13"} or codigo == "13":
        return False

    if s in {"NIT", "31"} or codigo == "31":
        return True

    # Solo usar esta inferencia cuando NO viene CC/13 explícito.
    if es_nombre_empresa(tercero):
        return True

    return False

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
    tipo_doc_codigo=None,
):
    """
    Si es CC/persona natural llena nombres/apellidos y deja razon social en 0.
    Si es NIT llena razon social y deja nombres/apellidos en 0.

    Ajuste: también reconoce persona natural cuando el tipo llega como codigo 13,
    aunque tipo_doc_texto venga vacío o como NIT por arrastre del libro base.
    """
    # Protección final: si el tercero parece empresa o viene como NIT/31,
    # NUNCA se divide en nombres/apellidos.
    # Ejemplo corregido: "DYVAL S.A" debe ir a RAZON SOCIAL, no como DYVAL / S.A.
    if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
        set_col(row, hm, col_primer_apellido, 0)
        set_col(row, hm, col_segundo_apellido, 0)
        set_col(row, hm, col_primer_nombre, 0)
        set_col(row, hm, col_segundo_nombre, 0)

        razon_aliases = []
        if isinstance(col_razon_social, list):
            razon_aliases.extend(col_razon_social)
        else:
            razon_aliases.append(col_razon_social)

        razon_aliases.extend([
            "RAZON SOCIAL",
            "RAZÓN SOCIAL",
            "RAZON SOCIAL DEL INFORMADO",
            "RAZÓN SOCIAL DEL INFORMADO",
            "RAZON SOCIAL DEL DEUDOR",
            "RAZÓN SOCIAL DEL DEUDOR",
            "RAZON SOCIAL DEL ACREEDOR",
            "RAZÓN SOCIAL DEL ACREEDOR",
            "RAZON SOCIAL DEL BENEFICIARIO",
            "RAZÓN SOCIAL DEL BENEFICIARIO",
            "APELLIDOS Y NOMBRES O RAZON SOCIAL",
            "APELLIDOS Y NOMBRES O RAZÓN SOCIAL",
            "NOMBRES Y APELLIDOS O RAZON SOCIAL",
            "NOMBRES Y APELLIDOS O RAZÓN SOCIAL",
        ])

        set_col(row, hm, razon_aliases, tercero or 0)

    elif es_tipo_doc_cc(tipo_doc_texto, tipo_doc_codigo):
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

        # Para NIT/empresas, fuerza el nombre del tercero en razón social.
        # Algunas plantillas no usan exactamente "RAZON SOCIAL" sino textos como
        # "Razón social del informado", "Razón social del acreedor", etc.
        razon_aliases = []
        if isinstance(col_razon_social, list):
            razon_aliases.extend(col_razon_social)
        else:
            razon_aliases.append(col_razon_social)

        razon_aliases.extend([
            "RAZON SOCIAL",
            "RAZÓN SOCIAL",
            "RAZON SOCIAL DEL INFORMADO",
            "RAZÓN SOCIAL DEL INFORMADO",
            "RAZON SOCIAL DEL DEUDOR",
            "RAZÓN SOCIAL DEL DEUDOR",
            "RAZON SOCIAL DEL ACREEDOR",
            "RAZÓN SOCIAL DEL ACREEDOR",
            "RAZON SOCIAL DEL BENEFICIARIO",
            "RAZÓN SOCIAL DEL BENEFICIARIO",
            "APELLIDOS Y NOMBRES O RAZON SOCIAL",
            "APELLIDOS Y NOMBRES O RAZÓN SOCIAL",
            "NOMBRES Y APELLIDOS O RAZON SOCIAL",
            "NOMBRES Y APELLIDOS O RAZÓN SOCIAL",
        ])

        set_col(row, hm, razon_aliases, tercero or 0)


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


# Cuentas que claramente NO son IVA deducible/descontable para 1001
CUENTAS_IVA_NO_DEDUCIBLE = {
    "240801",  # IVA generado 19%
    "240805",  # IVA generado 16%
    "240820",  # IVA pagado
}

# Cuentas 2408 que normalmente representan IVA descontable/deducible
CUENTAS_IVA_DEDUCIBLE_CONOCIDAS = {
    "240802",  # IVA descontable / deducible general
    "240806",  # IVA descontable por devoluciones de compras y servicios
    "240809",  # IVA descontable 9%
    "240810",  # IVA descontable 16%
    "240812",  # IVA descontable 5%
    "240814",  # IVA descontable 19% compras
    "240815",  # IVA descontable 19% servicios
    "240817",  # IVA descontable 19% del exterior
}


def es_iva_deducible(cuenta):
    """
    Regla general para cualquier empresa.

    Reconoce como IVA deducible las cuentas conocidas de IVA descontable.
    Excluye IVA generado, IVA pagado y cuentas 2408 que no sean seguras.
    """
    cuenta = limpiar_cuenta(cuenta)

    if cuenta in CUENTAS_IVA_NO_DEDUCIBLE:
        return False

    if cuenta in CUENTAS_IVA_DEDUCIBLE_CONOCIDAS:
        return True

    return False

def concepto_1008_por_cuenta(cuenta):
    cuenta = limpiar_cuenta(cuenta)

    # Clientes
    if cuenta.startswith("1305"):
        return CONCEPTO_1008_CLIENTES

    # Socios, accionistas, comuneros, cooperados o vinculados
    if cuenta.startswith(("1310", "1320", "1330")):
        return CONCEPTO_1008_SOCIOS_VINCULADOS

    # Deterioro fiscal de cartera
    if cuenta.startswith("1399"):
        return CONCEPTO_1008_DETERIORO_CARTERA

    # Otras cuentas por cobrar
    return CONCEPTO_1008_OTRAS_CXC


def concepto_1009_por_cuenta(cuenta):
    cuenta = limpiar_cuenta(cuenta)

    # Obligaciones financieras
    if cuenta.startswith("21"):
        return CONCEPTO_1009_OBLIGACIONES_FINANCIERAS

    # Proveedores
    if cuenta.startswith(("2205", "2210")):
        return CONCEPTO_1009_PROVEEDORES

    # Cuentas por pagar a socios / vinculados
    if cuenta.startswith(("2310", "2355")):
        return CONCEPTO_1009_SOCIOS_VINCULADOS

    # Impuestos, gravámenes y tasas
    if cuenta.startswith("24"):
        return CONCEPTO_1009_IMPUESTOS

    # Aportes parafiscales, salud, pensión, ARL, cesantías
    if cuenta.startswith(("2370", "2380", "2510")):
        return CONCEPTO_1009_PARAFISCALES_SALUD_PENSION_CESANTIAS

    # Pasivos laborales
    if cuenta.startswith(("2505", "2520", "2525", "2530", "2540")):
        return CONCEPTO_1009_PASIVOS_LABORALES

    # Cálculo actuarial
    if cuenta.startswith("26"):
        return CONCEPTO_1009_CALCULO_ACTUARIAL

    # Ingresos diferidos / recibidos por anticipado
    if cuenta.startswith(("27", "28")):
        return CONCEPTO_1009_INGRESOS_DIFERIDOS

    # Demás pasivos
    return CONCEPTO_1009_DEMAS_PASIVOS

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


def encontrar_columna_identificacion(headers):
    """
    Encuentra la columna real del número de identificación del tercero.

    Corrección importante:
    No usa el alias "CC" en búsqueda parcial, porque "CC" aparece dentro de
    palabras como "DIRECCION". Eso hacía que el código leyera DIRECCION como
    identificación y terminara repitiendo o tomando números de direcciones.
    """
    headers_norm = [normalizar(h) for h in headers]

    exactos = [
        "DOCUMENTO",
        "NIT",
        "NIT/DOCUMENTO",
        "NIT DOCUMENTO",
        "NIT O DOCUMENTO",
        "NIT / DOCUMENTO",
        "NUMERO DE IDENTIFICACION",
        "NÚMERO DE IDENTIFICACIÓN",
        "NUMERO IDENTIFICACION",
        "IDENTIFICACION",
        "IDENTIFICACIÓN",
        "CEDULA",
        "CÉDULA",
        "CC",
    ]

    for alias in exactos:
        alias_norm = normalizar(alias)
        for i, h in enumerate(headers_norm):
            if h == alias_norm:
                return i

    # Respaldo: buscar encabezados que contengan palabras de identificación,
    # excluyendo explícitamente TIPO DE DOCUMENTO y DIRECCION.
    for i, h in enumerate(headers_norm):
        if "TIPO" in h or "DIRECCION" in h or "DIRECCIÓN" in h:
            continue

        if (
            "DOCUMENTO" in h
            or "IDENTIFICACION" in h
            or "IDENTIFICACIÓN" in h
            or "CEDULA" in h
            or "CÉDULA" in h
            or h.startswith("NIT")
        ):
            return i

    return -1


def get_cell_value(row, idx):
    if idx < 0 or idx >= len(row):
        return ""
    return row[idx]


def normalizar_compacto(v):
    return re.sub(r"[^A-Z0-9]", "", normalizar(v))


def set_col(row_dict, header_map, aliases, value):
    if isinstance(aliases, str):
        aliases = [aliases]

    # 1) Coincidencia exacta normalizada
    for alias in aliases:
        key = header_map.get(normalizar(alias))
        if key is not None:
            row_dict[key] = no_vacio(value)
            return True

    # 2) Coincidencia flexible para encabezados largos de plantillas DIAN
    aliases_compactos = [normalizar_compacto(a) for a in aliases if normalizar_compacto(a)]
    for h_norm, h_original in header_map.items():
        h_compacto = normalizar_compacto(h_norm)
        for a_compacto in aliases_compactos:
            if a_compacto and (a_compacto == h_compacto or a_compacto in h_compacto):
                row_dict[h_original] = no_vacio(value)
                return True

    return False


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

    # Columna real del número de identificación.
    # No usar encontrar_columna() con alias "CC", porque "CC" aparece dentro
    # de "DIRECCION" y puede tomar esa columna por error.
    idx_nit = encontrar_columna_identificacion(headers)

    if idx_nit == -1:
        raise Exception(
            "No se encontro la columna del numero de identificacion. "
            f"Encabezados detectados: {headers}"
        )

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

    # Nuevas columnas del libro base:
    # DEPARTAMENTAL alimenta CODIGO DPTO.
    # MUNICIPAL alimenta CODIGO MCP.
    idx_departamental = encontrar_columna(headers, [
        "DEPARTAMENTAL",
    ])

    idx_municipal = encontrar_columna(headers, [
        "MUNICIPAL",
    ])

    registros = []

    ultimo_comp = ""
    ultimo_tipo_doc_texto = "NIT"
    ultimo_tipo_doc_codigo = TIPO_DOCUMENTO_NIT
    ultimo_nit = ""
    ultimo_tercero = ""
    direcciones_por_tercero = {}
    codigos_por_tercero = {}
    tipos_doc_por_tercero = {}
    tipos_doc_por_nit = {}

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

        nit_raw = limpiar_nit(get_cell_value(row, idx_nit))
        tercero_raw = limpiar_texto(get_cell_value(row, idx_tercero))
        direccion_raw = limpiar_texto(get_cell_value(row, idx_direccion))

        # Mapeo correcto solicitado:
        # DEPARTAMENTAL -> CODIGO DPTO
        # MUNICIPAL     -> CODIGO MCP
        departamental_raw = get_cell_value(row, idx_departamental)
        municipal_raw = get_cell_value(row, idx_municipal)

        codigo_dpto_raw = (
            limpiar_codigo_geografico(departamental_raw, 2)
            if limpiar_texto(departamental_raw)
            else 0
        )

        codigo_mcp_raw = (
            limpiar_codigo_geografico(municipal_raw, 3)
            if limpiar_texto(municipal_raw)
            else 0
        )

        nit = nit_raw or ultimo_nit
        tercero = tercero_raw or ultimo_tercero

        tercero_key = (nit, normalizar(tercero))

        tipo_doc_raw = get_cell_value(row, idx_tipo_doc)
        if limpiar_texto(tipo_doc_raw):
            tipo_doc_texto, tipo_doc_codigo = interpretar_tipo_doc(tipo_doc_raw)
        elif nit_raw or tercero_raw:
            # Fila nueva de tercero: no heredar ciegamente CC/NIT del tercero anterior.
            # Primero busca el tipo ya conocido para este mismo tercero/NIT;
            # si no existe, usa respaldo NIT por defecto.
            tipo_guardado = tipos_doc_por_tercero.get(tercero_key) or tipos_doc_por_nit.get(nit)
            if tipo_guardado:
                tipo_doc_texto, tipo_doc_codigo = tipo_guardado
            else:
                tipo_doc_texto, tipo_doc_codigo = inferir_tipo_doc_por_datos(nit, tercero)
        else:
            # Línea de detalle del mismo tercero: aquí sí se hereda el último tipo.
            tipo_doc_texto = ultimo_tipo_doc_texto
            tipo_doc_codigo = ultimo_tipo_doc_codigo

        ultimo_tipo_doc_texto = tipo_doc_texto
        ultimo_tipo_doc_codigo = tipo_doc_codigo

        if nit or tercero:
            tipos_doc_por_tercero[tercero_key] = (tipo_doc_texto, tipo_doc_codigo)
        if nit:
            tipos_doc_por_nit[nit] = (tipo_doc_texto, tipo_doc_codigo)
            ultimo_nit = nit
        if tercero:
            ultimo_tercero = tercero

        if direccion_raw:
            direccion = direccion_raw
            if nit or tercero:
                direcciones_por_tercero[tercero_key] = direccion_raw
        else:
            direccion = direcciones_por_tercero.get(tercero_key, "")

        geo_guardado = codigos_por_tercero.get(tercero_key, {})

        if codigo_dpto_raw:
            codigo_dpto = codigo_dpto_raw
            if nit or tercero:
                geo_guardado["codigo_dpto"] = codigo_dpto_raw
        else:
            codigo_dpto = geo_guardado.get("codigo_dpto", 0)

        if codigo_mcp_raw:
            codigo_mcp = codigo_mcp_raw
            if nit or tercero:
                geo_guardado["codigo_mcp"] = codigo_mcp_raw
        else:
            codigo_mcp = geo_guardado.get("codigo_mcp", 0)

        if geo_guardado and (nit or tercero):
            codigos_por_tercero[tercero_key] = geo_guardado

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
            "codigo_dpto": codigo_dpto,
            "codigo_mcp": codigo_mcp,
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

    # 2276 - Trabajador / nómina para empresa específica.
    # Usa débito cuando existe; si la cuenta viene por crédito, toma crédito.
    # Se aplica el primer mapeo confirmado de cuentas a columnas 2276.
    campo_2276 = CUENTA_A_CAMPO_2276.get(cuenta)
    if campo_2276:
        return {
            "formato": "2276",
            "concepto": "TRABAJADOR_EMPRESA_ESPECIFICA",
            "campo": campo_2276,
            "valor": valor_debito,
        }

    # Nueva regla 2276:
    # Todas las cuentas que inician por 5110 se reportan en "PAGO POR HONORARIOS".
    # Esta regla va antes de la lógica de 1001 para evitar que 5110 se vaya como gasto 5xxxxx.
    if empieza(cuenta, ["5110"]):
        return {
            "formato": "2276",
            "concepto": "TRABAJADOR_EMPRESA_ESPECIFICA",
            "campo": "PAGO_POR_HONORARIOS",
            "valor": valor_debito,
        }

    if cuenta in CUENTAS_2276_EMPRESA:
        return {
            "formato": "REVISION",
            "motivo": f"CUENTA_2276_SIN_COLUMNA_ACTIVA_{cuenta}",
            "valor": 0,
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

        if es_iva_deducible(cuenta):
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

    if es_iva_deducible(cuenta):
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

    # Las cuentas 13 y 2 se procesan aparte como saldos 1008/1009.
    # No se clasifican aquí como movimientos.
    if empieza(cuenta, ["13", "2"]):
        return {
            "formato": "REVISION",
            "motivo": "CUENTA_DE_SALDO_PROCESADA_EN_1008_1009",
            "valor": 0,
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
    tipo_doc_texto_reg = reg.get("tipo_doc_texto", "")
    tipo_doc_codigo_reg = reg.get("tipo_doc_codigo", "")

    # Prioridad corregida:
    # - Si la línea actual viene como NIT/31, debe quedar como NIT y llenar RAZON SOCIAL.
    # - Si viene como CC/13, queda como CC y divide nombres/apellidos.
    # - Si no trae dato, solo conserva lo que ya tenga el grupo.
    # Esto evita que un CC anterior deje vacío RAZON SOCIAL en terceros NIT.
    if tipo_doc_texto_reg or tipo_doc_codigo_reg or es_nombre_empresa(reg.get("tercero", "")):
        if es_nit_o_empresa(tipo_doc_texto_reg, tipo_doc_codigo_reg, reg.get("tercero", "")):
            g["tipo_doc_texto"] = "NIT"
            g["tipo_doc_codigo"] = TIPO_DOCUMENTO_NIT
        elif es_tipo_doc_cc(tipo_doc_texto_reg, tipo_doc_codigo_reg):
            g["tipo_doc_texto"] = "CC"
            g["tipo_doc_codigo"] = TIPO_DOCUMENTO_CC
        else:
            g["tipo_doc_texto"] = "NIT"
            g["tipo_doc_codigo"] = TIPO_DOCUMENTO_NIT
    elif "tipo_doc_texto" not in g:
        g["tipo_doc_texto"] = "NIT"
        g["tipo_doc_codigo"] = TIPO_DOCUMENTO_NIT

    g["comp"] = reg.get("comp", g.get("comp", ""))

    direccion = limpiar_texto(reg.get("direccion", ""))
    if direccion:
        g["direccion"] = direccion
    elif "direccion" not in g:
        g["direccion"] = 0

    # Conserva los códigos geográficos del libro base.
    codigo_dpto = limpiar_codigo_geografico(reg.get("codigo_dpto", 0), 2)
    if codigo_dpto:
        g["codigo_dpto"] = codigo_dpto
    elif "codigo_dpto" not in g:
        g["codigo_dpto"] = 0

    codigo_mcp = limpiar_codigo_geografico(reg.get("codigo_mcp", 0), 3)
    if codigo_mcp:
        g["codigo_mcp"] = codigo_mcp
    elif "codigo_mcp" not in g:
        g["codigo_mcp"] = 0

def agregar_saldos_1008_1009(reg, g1008, g1009):
    """
    Genera 1008 y 1009 de manera independiente al COMP.
    1008 = saldos de cuentas por cobrar, cuentas 13.
    1009 = saldos de cuentas por pagar, cuentas 2.

    No usa clasificar(), porque estos formatos son saldos al 31-12,
    no movimientos CE/FV.
    """

    nit = reg.get("nit", "")
    tercero = reg.get("tercero", "")
    cuenta = reg.get("cuenta", "")

    if not nit or not cuenta:
        return

    debito = redondear(reg.get("debito", 0))
    credito = redondear(reg.get("credito", 0))

    # 1008 - Cuentas por cobrar
    if empieza(cuenta, ["13"]):
        concepto = concepto_1008_por_cuenta(cuenta)
        key = (concepto, nit, tercero)

        meta_grupo(g1008[key], reg)
        g1008[key]["debito"] += debito
        g1008[key]["credito"] += credito
        g1008[key]["cuentas"].add(cuenta)

    # 1009 - Cuentas por pagar
    if empieza(cuenta, ["2"]):
        concepto = concepto_1009_por_cuenta(cuenta)
        key = (concepto, nit, tercero)

        meta_grupo(g1009[key], reg)
        g1009[key]["debito"] += debito
        g1009[key]["credito"] += credito
        g1009[key]["cuentas"].add(cuenta)


def cerrar_saldos_1008_1009(g1008, g1009):
    """
    Calcula el saldo final por tercero/concepto.
    Elimina saldos en cero o negativos que no deben reportarse.
    """

    for key in list(g1008.keys()):
        saldo = redondear(g1008[key]["debito"] - g1008[key]["credito"])

        if saldo > 0:
            g1008[key]["saldo"] = saldo
        else:
            del g1008[key]

    for key in list(g1009.keys()):
        saldo = redondear(g1009[key]["credito"] - g1009[key]["debito"])

        if saldo > 0:
            g1009[key]["saldo"] = saldo
        else:
            del g1009[key]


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
        "codigo_dpto": 0,
        "codigo_mcp": 0,
        "cuentas": set(),
    })

    g1007 = defaultdict(lambda: {
        "ingresos": 0,
        "devoluciones": 0,
        "direccion": 0,
        "codigo_dpto": 0,
        "codigo_mcp": 0,
        "cuentas": set(),
    })

    g1008 = defaultdict(lambda: {
        "debito": 0,
        "credito": 0,
        "saldo": 0,
        "direccion": 0,
        "codigo_dpto": 0,
        "codigo_mcp": 0,
        "cuentas": set(),
    })

    g1009 = defaultdict(lambda: {
        "debito": 0,
        "credito": 0,
        "saldo": 0,
        "direccion": 0,
        "codigo_dpto": 0,
        "codigo_mcp": 0,
        "cuentas": set(),
    })

    g2276 = defaultdict(lambda: {
        "valores": defaultdict(int),
        "direccion": 0,
        "codigo_dpto": 0,
        "codigo_mcp": 0,
        "cuentas": set(),
    })

    revision = []

    for reg in registros:
        nit = reg.get("nit", "")
        tercero = reg.get("tercero", "")
        cuenta = reg.get("cuenta", "")

        if not nit:
            revision.append({**reg, "motivo": "NIT_O_DOCUMENTO_VACIO"})
            continue

        # 1008 y 1009 se generan primero, independientes del COMP.
        agregar_saldos_1008_1009(reg, g1008, g1009)

        # Luego se procesa la lógica de movimientos:
        # 1001, 1007 y 2276.
        regla = clasificar(reg)
        formato = regla.get("formato", "REVISION")
        valor = redondear(regla.get("valor", 0))

        if formato == "REVISION":
            # Las cuentas 13 y 2 ya fueron evaluadas para 1008 y 1009.
            # No deben ir a REVISION solo porque no aplican a 1001 o 1007.
            if empieza(cuenta, ["13", "2"]):
                continue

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
            campo_2276 = regla.get("campo", "OTROS_PAGOS")
            g2276[key]["valores"][campo_2276] += valor
            g2276[key]["cuentas"].add(cuenta)

        else:
            revision.append({**reg, "motivo": f"FORMATO_NO_RECONOCIDO_{formato}"})


    cerrar_saldos_1008_1009(g1008, g1009)

    return g1001, g1007, g1008, g1009, g2276, revision


def rows_1001(ws, grupos):
    headers = get_headers(ws)
    hm = header_map(headers)
    rows = []

    for (concepto, nit, tercero), g in grupos.items():
        row = base_row(headers)
        tipo_doc_texto = g.get("tipo_doc_texto", "NIT")
        tipo_doc_codigo = g.get("tipo_doc_codigo", TIPO_DOCUMENTO_NIT)

        if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
            tipo_doc_texto = "NIT"
            tipo_doc_codigo = TIPO_DOCUMENTO_NIT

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
            tipo_doc_codigo,
        )

        set_col(row, hm, "DIRECCION", g.get("direccion", 0))
        set_col(row, hm, "CODIGO DPTO", g.get("codigo_dpto", 0))
        set_col(row, hm, "CODIGO MCP", g.get("codigo_mcp", 0))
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

        if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
            tipo_doc_texto = "NIT"
            tipo_doc_codigo = TIPO_DOCUMENTO_NIT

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
            tipo_doc_codigo,
        )
        set_col(row, hm, ["CODIGO DPTO", "codigo dpto"], g.get("codigo_dpto", 0))
        set_col(row, hm, ["CODIGO MCP", "codigo mcp"], g.get("codigo_mcp", 0))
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

        if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
            tipo_doc_texto = "NIT"
            tipo_doc_codigo = TIPO_DOCUMENTO_NIT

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
            tipo_doc_codigo,
        )
        set_col(row, hm, "direccion", g.get("direccion", 0))
        set_col(row, hm, "codigo dpto", g.get("codigo_dpto", 0))
        set_col(row, hm, "codigo mcp", g.get("codigo_mcp", 0))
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

        if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
            tipo_doc_texto = "NIT"
            tipo_doc_codigo = TIPO_DOCUMENTO_NIT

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
            tipo_doc_codigo,
        )
        set_col(row, hm, "direccion", g.get("direccion", 0))
        set_col(row, hm, "codigo dpto", g.get("codigo_dpto", 0))
        set_col(row, hm, "codigo mcp", g.get("codigo_mcp", 0))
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
        valores = g.get("valores", {})

        if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
            tipo_doc_texto = "NIT"
            tipo_doc_codigo = TIPO_DOCUMENTO_NIT

        set_col(row, hm, "ENTIDAD INFORMANTE", ENTIDAD_INFORMANTE)
        set_col(row, hm, "TIPO DE DOCUMENTO DEL BENEFICIARIO", tipo_doc_codigo)
        set_col(row, hm, "NUMERO DE IDENTIFICACION DEL BENEFICIARIO", nit)

        if es_nit_o_empresa(tipo_doc_texto, tipo_doc_codigo, tercero):
            # Empresa/NIT: no dividir razón social en nombres/apellidos.
            set_col(row, hm, "PRIMER APELLIDO DEL BENEFICIARIO", 0)
            set_col(row, hm, "SEGUNDO APELLIDO DEL BENEFICIARIO", 0)
            set_col(row, hm, "PRIMER NOMBRE DEL BENEFICIARIO", tercero or 0)
            set_col(row, hm, "OTROS NOMBRES DEL BENEFICIARIO", 0)
            set_col(row, hm, "OTROS NOMBRES DE BENEFICIARIO", 0)
        elif es_tipo_doc_cc(tipo_doc_texto, tipo_doc_codigo):
            n = dividir_nombre_cc(tercero)
            set_col(row, hm, "PRIMER APELLIDO DEL BENEFICIARIO", n["primer_apellido"])
            set_col(row, hm, "SEGUNDO APELLIDO DEL BENEFICIARIO", n["segundo_apellido"])
            set_col(row, hm, "PRIMER NOMBRE DEL BENEFICIARIO", n["primer_nombre"])
            set_col(row, hm, "OTROS NOMBRES DEL BENEFICIARIO", n["segundo_nombre"])
            set_col(row, hm, "OTROS NOMBRES DE BENEFICIARIO", n["segundo_nombre"])
        else:
            # Cuando el beneficiario viene como NIT/empresa,
            # la razón social se reporta en PRIMER NOMBRE DEL BENEFICIARIO.
            set_col(row, hm, "PRIMER APELLIDO DEL BENEFICIARIO", 0)
            set_col(row, hm, "SEGUNDO APELLIDO DEL BENEFICIARIO", 0)
            set_col(row, hm, "PRIMER NOMBRE DEL BENEFICIARIO", tercero or 0)
            set_col(row, hm, "OTROS NOMBRES DEL BENEFICIARIO", 0)
            set_col(row, hm, "OTROS NOMBRES DE BENEFICIARIO", 0)

        set_col(row, hm, "DIRECCION DEL BENEFICIARIO", g.get("direccion", 0))
        set_col(row, hm, "DEPARTAMENTO DEL BENEFICIARIO", g.get("codigo_dpto", 0))
        set_col(row, hm, "MUNICIPIO DEL BENEFICIARIO", g.get("codigo_mcp", 0))
        set_col(row, hm, "PAIS DEL BENEFICIARIO", PAIS_COLOMBIA)

        # Tipo de cotizante: se deja en 0 por defecto porque no viene del libro contable.
        set_col(row, hm, "TIPO DE COTIZANTE", 0)

        # Escribe los valores por columna específica del formato 2276.
        for campo, valor in valores.items():
            aliases = COLUMNAS_2276_ALIASES.get(campo, [])
            if aliases:
                set_col(row, hm, aliases, valor)

        total_ingresos = sum(
            redondear(valores.get(campo, 0))
            for campo in CAMPOS_2276_INGRESO_BRUTO
        )
        set_col(row, hm, COLUMNAS_2276_ALIASES["TOTAL_INGRESOS_BRUTOS"], total_ingresos)

        rows.append(row)

    return rows


def detectar_pendiente(reg):
    """
    Detecta si un registro NO debe quedar en 1001 ni 1007.
    Importante:
    - No modifica la logica de 1001 ni 1007.
    - Solo replica la validacion final para saber que queda pendiente.
    """
    nit = reg.get("nit", "")
    cuenta = reg.get("cuenta", "")

    if not nit:
        return {
            "formato_detectado": "PENDIENTE",
            "motivo": "NIT_O_DOCUMENTO_VACIO",
        }

    regla = clasificar(reg)
    formato = regla.get("formato", "REVISION")
    valor = redondear(regla.get("valor", 0))

    if valor <= 0 and formato in {"1001", "1007"}:
        return {
            "formato_detectado": formato,
            "motivo": "VALOR_CERO_O_NEGATIVO",
        }

    if formato == "1001":
        campo = regla.get("campo")
        if campo in {
            "PAGO_DEDUCIBLE",
            "IVA_DEDUCIBLE",
            "RETENCION_EN_LA_FUENTE",
            "RETENCION_COMUN",
        }:
            return None

        return {
            "formato_detectado": "1001",
            "motivo": f"CAMPO_1001_NO_RECONOCIDO_{campo}",
        }

    if formato == "1007":
        return None

    # 2276 sí se genera para la empresa específica con las cuentas configuradas.
    if formato == "2276":
        return None

    if cuenta in CUENTAS_2276_EMPRESA and not CUENTA_A_CAMPO_2276.get(cuenta):
        return {
            "formato_detectado": "2276",
            "motivo": regla.get("motivo", f"CUENTA_2276_SIN_COLUMNA_ACTIVA_{cuenta}"),
        }

    if formato in {"1008", "1009", "1010"}:
        return {
            "formato_detectado": formato,
            "motivo": f"FORMATO_{formato}_OMITIDO_TEMPORALMENTE",
        }

    if empieza(cuenta, ["13"]):
        return {
            "formato_detectado": "1008",
            "motivo": "FORMATO_1008_OMITIDO_TEMPORALMENTE_CUENTA_POR_COBRAR",
        }

    if empieza(cuenta, ["2"]):
        return {
            "formato_detectado": "1009",
            "motivo": "FORMATO_1009_OMITIDO_TEMPORALMENTE_CUENTA_POR_PAGAR",
        }

    return {
        "formato_detectado": formato,
        "motivo": regla.get("motivo", "NO_APLICA_1001_1007"),
    }


def generar_pendientes(registros):
    """
    Devuelve todos los registros que no quedaron en 1001 o 1007.
    No altera los grupos de 1001 ni 1007.
    """
    pendientes = []

    for reg in registros:
        pendiente = detectar_pendiente(reg)
        if pendiente is None:
            continue

        pendientes.append({
            **reg,
            "formato_detectado": pendiente.get("formato_detectado", "PENDIENTE"),
            "motivo": pendiente.get("motivo", "NO_APLICA_1001_1007"),
        })

    return pendientes


def ubicar_hoja_despues(wb, hoja_nombre, despues_de):
    """
    Ubica una hoja inmediatamente despues de otra.
    """
    if hoja_nombre not in wb.sheetnames or despues_de not in wb.sheetnames:
        return

    ws = wb[hoja_nombre]
    wb._sheets.remove(ws)

    idx_destino = wb.sheetnames.index(despues_de) + 1
    wb._sheets.insert(idx_destino, ws)



def obtener_hoja(wb, nombre_esperado, requerida=True):
    """
    Busca una hoja de Excel tolerando diferencias menores:
    - mayúsculas/minúsculas
    - tildes
    - espacios
    - caracteres especiales

    Esto evita errores tipo:
    KeyError: 'Worksheet 1001 COSTOS Y GASTOS does not exist.'
    """
    if nombre_esperado in wb.sheetnames:
        return wb[nombre_esperado]

    objetivo = normalizar_compacto(nombre_esperado)

    # Coincidencia compacta exacta
    for nombre in wb.sheetnames:
        if normalizar_compacto(nombre) == objetivo:
            return wb[nombre]

    # Coincidencia por inclusión
    for nombre in wb.sheetnames:
        n = normalizar_compacto(nombre)
        if objetivo in n or n in objetivo:
            return wb[nombre]

    if requerida:
        disponibles = ", ".join(wb.sheetnames)
        raise Exception(
            f"No existe la hoja requerida '{nombre_esperado}' en la plantilla. "
            f"Hojas disponibles: {disponibles}"
        )

    return None

def crear_pendientes(wb, pendientes):
    if "Pendientes" in wb.sheetnames:
        ws = wb["Pendientes"]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet("Pendientes")

    headers = [
        "COMP",
        "TIPO DOC",
        "NIT/DOCUMENTO",
        "TERCERO",
        "DIRECCION",
        "CODIGO DPTO",
        "CODIGO MCP",
        "CUENTA",
        "DEBITO",
        "CREDITO",
        "FORMATO DETECTADO",
        "MOTIVO",
    ]

    ws.append(headers)

    for r in pendientes:
        ws.append([
            no_vacio(r.get("comp")),
            no_vacio(r.get("tipo_doc_texto")),
            no_vacio(r.get("nit")),
            no_vacio(r.get("tercero")),
            no_vacio(r.get("direccion")),
            no_vacio(r.get("codigo_dpto")),
            no_vacio(r.get("codigo_mcp")),
            no_vacio(r.get("cuenta")),
            redondear(r.get("debito", 0)),
            redondear(r.get("credito", 0)),
            no_vacio(r.get("formato_detectado")),
            no_vacio(r.get("motivo")),
        ])

    ubicar_hoja_despues(wb, "Pendientes", "REVISION")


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
        "CODIGO DPTO",
        "CODIGO MCP",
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
            no_vacio(r.get("codigo_dpto")),
            no_vacio(r.get("codigo_mcp")),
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

    configurar_cuentas_empresa()

    registros = leer_libro_base(libro_path)

    # IMPORTANTE:
    # Se conserva la generacion original de 1001 y 1007.
    # No se toca la logica de clasificar(), generar_datos(), rows_1001() ni rows_1007().
    g1001, g1007, g1008, g1009, g2276, revision = generar_datos(registros)

    # Todos los registros que no quedaron en 1001 o 1007 se guardan aparte.
    pendientes = generar_pendientes(registros)

    wb = load_workbook(plantilla_path)

    # Hojas que SI se generan por ahora.
    # Se buscan de forma flexible para evitar errores por espacios, tildes o nombres levemente distintos.
    ws_1001 = obtener_hoja(wb, "1001 COSTOS Y GASTOS", requerida=True)
    ws_1007 = obtener_hoja(wb, "1007 INGRESOS RECIBIDOS", requerida=True)

    escribir_rows(ws_1001, rows_1001(ws_1001, g1001))
    escribir_rows(ws_1007, rows_1007(ws_1007, g1007))

    # Hojas que por ahora se omiten.
    # Se limpian para que no queden datos antiguos de la plantilla o ejecuciones previas.
    ws_1008 = obtener_hoja(wb, "1008 POR COBRAR", requerida=False)
    if ws_1008 is not None:
        escribir_rows(ws_1008, [])

    ws_1009 = obtener_hoja(wb, "1009 CUENTA POR PAGAR", requerida=False)
    if ws_1009 is not None:
        escribir_rows(ws_1009, [])

    ws_1010 = obtener_hoja(wb, "1010 SOCIOS", requerida=False)
    if ws_1010 is not None:
        escribir_rows(ws_1010, [])

    # 2276 sí se genera para esta empresa específica.
    ws_2276 = obtener_hoja(wb, "2276 TRABAJADOR", requerida=False)
    if ws_2276 is not None:
        escribir_rows(ws_2276, rows_2276(ws_2276, g2276))

    crear_revision(wb, revision)
    crear_pendientes(wb, pendientes)

    wb.save(salida_path)

    print(
        f"OK|archivo_generado={salida_path}"
        f"|registros={len(registros)}"
        f"|1001={len(g1001)}"
        f"|1007={len(g1007)}"
        f"|2276={len(g2276)}"
        f"|revision={len(revision)}"
        f"|pendientes={len(pendientes)}"
    )


if __name__ == "__main__":
    main()
