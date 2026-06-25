import sys
import json
import re
from pathlib import Path
from openpyxl import load_workbook


def limpiar_texto(v):
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def normalizar_clave(v):
    s = limpiar_texto(v).upper()
    reemplazos = {
        "Á": "A", "É": "E", "Í": "I", "Ó": "O", "Ú": "U", "Ñ": "N",
    }
    for a, b in reemplazos.items():
        s = s.replace(a, b)
    return s


def limpiar_nit(v):
    s = limpiar_texto(v)
    if not s:
        return ""
    s = re.sub(r"^NIT[:\s]*", "", s, flags=re.I)
    return re.sub(r"[^\d]", "", s)


def limpiar_cuenta(v):
    s = limpiar_texto(v)
    if not s:
        return ""
    return re.sub(r"[^\d]", "", s)


def interpretar_tipo_doc(v):
    s = normalizar_clave(v)
    s = re.sub(r"[^A-Z0-9]", "", s)
    if s in {"CC", "CEDULA", "CEDULADECIUDADANIA", "13"}:
        return "CC", 13
    if s in {"NIT", "31"}:
        return "NIT", 31
    return "NIT", 31


def to_number(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = limpiar_texto(v)
    if not s:
        return 0.0
    s = s.replace("$", "").replace(" ", "")
    if re.match(r"^\d{1,3}(\.\d{3})+,\d+$", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except Exception:
        return 0.0


def buscar_header(rows):
    for idx, row in enumerate(rows):
        texto = "|".join(normalizar_clave(x) for x in row)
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
    headers_norm = [normalizar_clave(h) for h in headers]
    for op in opciones:
        op_norm = normalizar_clave(op)
        for i, h in enumerate(headers_norm):
            if h == op_norm:
                return i
    for op in opciones:
        op_norm = normalizar_clave(op)
        for i, h in enumerate(headers_norm):
            if op_norm in h:
                return i
    return -1


def main():
    if len(sys.argv) < 2:
        print(json.dumps({"ok": False, "error": "Debe enviar la ruta del Excel como argumento."}, ensure_ascii=False))
        return

    excel_path = Path(sys.argv[1])
    if not excel_path.exists():
        print(json.dumps({"ok": False, "error": f"No existe el archivo: {excel_path}"}, ensure_ascii=False))
        return

    wb = load_workbook(excel_path, data_only=True)
    sheet_name = "Hoja1" if "Hoja1" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    rows = [list(row) for row in ws.iter_rows(values_only=True)]
    header_idx = buscar_header(rows)
    if header_idx == -1:
        print(json.dumps({
            "ok": False,
            "error": "No se encontró encabezado con DOCUMENTO/NIT, TERCERO y CUENTA.",
            "hoja": sheet_name,
        }, ensure_ascii=False))
        return

    headers = rows[header_idx]
    data_rows = rows[header_idx + 1:]

    idx_comp = encontrar_columna(headers, ["COMP", "COMPROBANTE", "TIPO COMPROBANTE", "TIPO DE COMPROBANTE"])
    idx_tipo_doc = encontrar_columna(headers, ["TIPO DOC", "TIPO_DOC", "TIPO DOCUMENTO", "TIPO DE DOCUMENTO"])
    idx_nit = encontrar_columna(headers, ["NIT", "DOCUMENTO", "NUMERO DE IDENTIFICACION", "IDENTIFICACION", "CEDULA", "CC"])
    idx_tercero = encontrar_columna(headers, ["TERCERO", "RAZON SOCIAL", "NOMBRE TERCERO", "NOMBRE"])
    idx_cuenta = encontrar_columna(headers, ["CUENTA", "CUENTA NO", "CUENTA CONTABLE"])
    idx_debito = encontrar_columna(headers, ["SUMA DE DEBITO", "DEBITO", "DÉBITO"])
    idx_credito = encontrar_columna(headers, ["SUMA DE CREDITO", "CREDITO", "CRÉDITO"])
    idx_direccion = encontrar_columna(headers, [
        "DIRECCION", "DIRECCIÓN", "DIRECCION TERCERO", "DIRECCIÓN TERCERO",
        "DIRECCION DEL TERCERO", "DIRECCIÓN DEL TERCERO",
    ])

    def val(row, idx):
        if idx < 0 or idx >= len(row):
            return ""
        return row[idx]

    registros = []
    ultimo_comp = ""
    ultimo_tipo_doc_texto = "NIT"
    ultimo_tipo_doc_codigo = 31
    ultimo_nit = ""
    ultimo_tercero = ""
    direcciones_por_tercero = {}

    for row in data_rows:
        texto_fila = " ".join(limpiar_texto(x).upper() for x in row if x is not None)
        if not texto_fila:
            continue
        if "TOTAL GENERAL" in texto_fila or texto_fila.startswith("TOTAL "):
            continue

        comp_raw = normalizar_clave(val(row, idx_comp))
        comp = comp_raw or ultimo_comp
        if comp_raw:
            ultimo_comp = comp_raw

        tipo_doc_raw = val(row, idx_tipo_doc)
        if limpiar_texto(tipo_doc_raw):
            tipo_doc_texto, tipo_doc_codigo = interpretar_tipo_doc(tipo_doc_raw)
            ultimo_tipo_doc_texto = tipo_doc_texto
            ultimo_tipo_doc_codigo = tipo_doc_codigo
        else:
            tipo_doc_texto = ultimo_tipo_doc_texto
            tipo_doc_codigo = ultimo_tipo_doc_codigo

        nit_raw = limpiar_nit(val(row, idx_nit))
        tercero_raw = limpiar_texto(val(row, idx_tercero))
        direccion_raw = limpiar_texto(val(row, idx_direccion))

        nit = nit_raw or ultimo_nit
        tercero = tercero_raw or ultimo_tercero
        if nit:
            ultimo_nit = nit
        if tercero:
            ultimo_tercero = tercero

        tercero_key = (nit, normalizar_clave(tercero))
        if direccion_raw:
            direccion = direccion_raw
            if nit or tercero:
                direcciones_por_tercero[tercero_key] = direccion_raw
        else:
            direccion = direcciones_por_tercero.get(tercero_key, "")

        cuenta = limpiar_cuenta(val(row, idx_cuenta))
        debito = to_number(val(row, idx_debito))
        credito = to_number(val(row, idx_credito))
        if not cuenta:
            continue

        estado = "OK"
        motivos = []
        if not nit:
            estado = "REVISAR"
            motivos.append("NIT_DOCUMENTO_VACIO")
        if not tercero:
            estado = "REVISAR"
            motivos.append("TERCERO_VACIO")
        if not re.match(r"^\d{4,10}$", cuenta):
            estado = "REVISAR"
            motivos.append("CUENTA_INVALIDA")
        if debito == 0 and credito == 0:
            estado = "REVISAR"
            motivos.append("DEBITO_Y_CREDITO_CERO")

        registros.append({
            "archivo_origen": excel_path.name,
            "hoja_origen": sheet_name,
            "comp": comp,
            "tipo_doc_texto": tipo_doc_texto,
            "tipo_doc_codigo": tipo_doc_codigo,
            "nit": nit,
            "nit_tercero": nit,
            "tercero": tercero,
            "direccion": direccion,
            "cuenta": cuenta,
            "debito": debito,
            "credito": credito,
            "saldo_debito": max(debito - credito, 0),
            "saldo_credito": max(credito - debito, 0),
            "estado_normalizacion": estado,
            "motivo_normalizacion": "; ".join(motivos),
        })

    print(json.dumps({
        "ok": True,
        "archivo": excel_path.name,
        "hoja": sheet_name,
        "cantidad": len(registros),
        "registros": registros,
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
