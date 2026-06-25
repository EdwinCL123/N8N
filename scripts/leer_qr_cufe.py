# import sys
# import json
# import re
# import cv2
# import os
# from urllib.parse import urlparse, parse_qs

# img_path = sys.argv[1] if len(sys.argv) > 1 else ""

# def extraer_cufe(texto):
#     if not texto:
#         return ""

#     m = re.search(r'([A-Fa-f0-9]{96})', texto)
#     if m:
#         return m.group(1).upper()

#     m = re.search(r'(?:cufe|CUFE|uuid|UUID|documentkey|documentKey)=([A-Fa-f0-9]{96})', texto)
#     if m:
#         return m.group(1).upper()

#     return ""

# def simplificar_params(params):
#     limpio = {}
#     for k, v in params.items():
#         if isinstance(v, list) and len(v) == 1:
#             limpio[k] = v[0]
#         else:
#             limpio[k] = v
#     return limpio

# try:
#     if not img_path:
#         print(json.dumps({
#             "qr_text": "",
#             "qr_tipo": "VACIO",
#             "qr_host": "",
#             "qr_path": "",
#             "qr_query": "",
#             "qr_params_json": {},
#             "cufe_qr": "",
#             "exacto_qr": "NO",
#             "error": "No se recibió ruta de imagen"
#         }, ensure_ascii=False))
#         sys.exit(0)

#     if not os.path.exists(img_path):
#         print(json.dumps({
#             "qr_text": "",
#             "qr_tipo": "VACIO",
#             "qr_host": "",
#             "qr_path": "",
#             "qr_query": "",
#             "qr_params_json": {},
#             "cufe_qr": "",
#             "exacto_qr": "NO",
#             "error": f"No existe el archivo: {img_path}"
#         }, ensure_ascii=False))
#         sys.exit(0)

#     img = cv2.imread(img_path)

#     if img is None:
#         print(json.dumps({
#             "qr_text": "",
#             "qr_tipo": "VACIO",
#             "qr_host": "",
#             "qr_path": "",
#             "qr_query": "",
#             "qr_params_json": {},
#             "cufe_qr": "",
#             "exacto_qr": "NO",
#             "error": f"OpenCV no pudo leer la imagen: {img_path}"
#         }, ensure_ascii=False))
#         sys.exit(0)

#     detector = cv2.QRCodeDetector()
#     qr_text, points, _ = detector.detectAndDecode(img)

#     qr_text = qr_text or ""
#     cufe_qr = extraer_cufe(qr_text)

#     qr_tipo = "VACIO"
#     qr_host = ""
#     qr_path = ""
#     qr_query = ""
#     qr_params_json = {}

#     if qr_text:
#         if qr_text.lower().startswith(("http://", "https://")):
#             qr_tipo = "URL"
#             parsed = urlparse(qr_text)
#             qr_host = parsed.netloc
#             qr_path = parsed.path
#             qr_query = parsed.query
#             qr_params_json = simplificar_params(parse_qs(parsed.query))
#         else:
#             qr_tipo = "TEXTO"

#     print(json.dumps({
#         "qr_text": qr_text,
#         "qr_tipo": qr_tipo,
#         "qr_host": qr_host,
#         "qr_path": qr_path,
#         "qr_query": qr_query,
#         "qr_params_json": qr_params_json,
#         "cufe_qr": cufe_qr,
#         "exacto_qr": "SI" if re.fullmatch(r"[A-F0-9]{96}", cufe_qr or "") else "NO",
#         "error": ""
#     }, ensure_ascii=False))

# except Exception as e:
#     print(json.dumps({
#         "qr_text": "",
#         "qr_tipo": "VACIO",
#         "qr_host": "",
#         "qr_path": "",
#         "qr_query": "",
#         "qr_params_json": {},
#         "cufe_qr": "",
#         "exacto_qr": "NO",
#         "error": str(e)
#     }, ensure_ascii=False))

import sys
import json
import re
import cv2
import os
from urllib.parse import urlparse, parse_qs

img_path = sys.argv[1] if len(sys.argv) > 1 else ""


def extraer_cufe(texto):
    if not texto:
        return ""

    # Primero: cualquier hash hexadecimal exacto de 96
    m = re.search(r'([A-Fa-f0-9]{96})', texto)
    if m:
        return m.group(1).upper()

    # Luego: cufe=..., uuid=..., documentkey=...
    m = re.search(
        r'(?:cufe|CUFE|uuid|UUID|documentkey|documentKey)\s*[:=]\s*([A-Fa-f0-9]{96})',
        texto
    )
    if m:
        return m.group(1).upper()

    return ""


def simplificar_params(params):
    limpio = {}
    for k, v in params.items():
        if isinstance(v, list) and len(v) == 1:
            limpio[k] = v[0]
        else:
            limpio[k] = v
    return limpio


def limpiar_texto_qr(texto):
    return (texto or "").replace("\x00", "").strip()


def intentar_decode(detector, imagen):
    """
    Intenta leer QR con detectAndDecode y detectAndDecodeMulti.
    Devuelve string si encuentra algo, o "" si no.
    """
    try:
        qr_text, points, _ = detector.detectAndDecode(imagen)
        qr_text = limpiar_texto_qr(qr_text)
        if qr_text:
            return qr_text
    except Exception:
        pass

    try:
        ok, decoded_info, points, _ = detector.detectAndDecodeMulti(imagen)
        if ok and decoded_info:
            for txt in decoded_info:
                txt = limpiar_texto_qr(txt)
                if txt:
                    return txt
    except Exception:
        pass

    return ""


def generar_variantes(img):
    """
    Genera variantes de la imagen para aumentar la robustez:
    - original
    - gris
    - gris escalado x2 y x3
    - binarizada (Otsu)
    - recortes probables del QR en parte inferior izquierda
    """
    variantes = []

    h, w = img.shape[:2]

    # Original
    variantes.append(img)

    # Gris
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    variantes.append(gray)

    # Reescalados globales
    for scale in (2, 3):
        up = cv2.resize(gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
        variantes.append(up)

        # Otsu después de escalar
        _, th = cv2.threshold(up, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        variantes.append(th)

    # Recortes típicos del área del QR (abajo izquierda)
    recortes = [
        (0.00, 0.70, 0.35, 1.00),
        (0.00, 0.74, 0.30, 0.98),
        (0.00, 0.78, 0.25, 0.96),
        (0.02, 0.80, 0.22, 0.95),
    ]

    for x1r, y1r, x2r, y2r in recortes:
        x1 = int(w * x1r)
        y1 = int(h * y1r)
        x2 = int(w * x2r)
        y2 = int(h * y2r)

        if x2 > x1 and y2 > y1:
            crop = img[y1:y2, x1:x2]
            if crop.size == 0:
                continue

            variantes.append(crop)

            crop_gray = cv2.cvtColor(crop, cv2.COLOR_BGR2GRAY)
            variantes.append(crop_gray)

            for scale in (2, 3, 4):
                up = cv2.resize(crop_gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_CUBIC)
                variantes.append(up)

                _, th = cv2.threshold(up, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
                variantes.append(th)

    return variantes


try:
    if not img_path:
        print(json.dumps({
            "qr_text": "",
            "qr_tipo": "VACIO",
            "qr_host": "",
            "qr_path": "",
            "qr_query": "",
            "qr_params_json": {},
            "cufe_qr": "",
            "exacto_qr": "NO",
            "error": "No se recibió ruta de imagen"
        }, ensure_ascii=False))
        sys.exit(0)

    if not os.path.exists(img_path):
        print(json.dumps({
            "qr_text": "",
            "qr_tipo": "VACIO",
            "qr_host": "",
            "qr_path": "",
            "qr_query": "",
            "qr_params_json": {},
            "cufe_qr": "",
            "exacto_qr": "NO",
            "error": f"No existe el archivo: {img_path}"
        }, ensure_ascii=False))
        sys.exit(0)

    img = cv2.imread(img_path)

    if img is None:
        print(json.dumps({
            "qr_text": "",
            "qr_tipo": "VACIO",
            "qr_host": "",
            "qr_path": "",
            "qr_query": "",
            "qr_params_json": {},
            "cufe_qr": "",
            "exacto_qr": "NO",
            "error": f"OpenCV no pudo leer la imagen: {img_path}"
        }, ensure_ascii=False))
        sys.exit(0)

    detector = cv2.QRCodeDetector()

    qr_text = ""
    for variante in generar_variantes(img):
        qr_text = intentar_decode(detector, variante)
        if qr_text:
            break

    cufe_qr = extraer_cufe(qr_text)

    qr_tipo = "VACIO"
    qr_host = ""
    qr_path = ""
    qr_query = ""
    qr_params_json = {}

    if qr_text:
        if qr_text.lower().startswith(("http://", "https://")):
            qr_tipo = "URL"
            parsed = urlparse(qr_text)
            qr_host = parsed.netloc
            qr_path = parsed.path
            qr_query = parsed.query
            qr_params_json = simplificar_params(parse_qs(parsed.query))
        else:
            qr_tipo = "TEXTO"

    print(json.dumps({
        "qr_text": qr_text,
        "qr_tipo": qr_tipo,
        "qr_host": qr_host,
        "qr_path": qr_path,
        "qr_query": qr_query,
        "qr_params_json": qr_params_json,
        "cufe_qr": cufe_qr,
        "exacto_qr": "SI" if re.fullmatch(r"[A-F0-9]{96}", cufe_qr or "") else "NO",
        "error": ""
    }, ensure_ascii=False))

except Exception as e:
    print(json.dumps({
        "qr_text": "",
        "qr_tipo": "VACIO",
        "qr_host": "",
        "qr_path": "",
        "qr_query": "",
        "qr_params_json": {},
        "cufe_qr": "",
        "exacto_qr": "NO",
        "error": str(e)
    }, ensure_ascii=False))