# -*- coding: utf-8 -*-
"""
Lógica de "Rellenar fichas web" — Kbas Office

Recibe la exportación de artículos del ERP (la misma plantilla que luego se importa)
y rellena SOLO las celdas vacías de las columnas web:

  Por regla (sin IA):  PVP tienda online, PVP recomendado, Web medidas, Web imagen 1–3 (opcional)
  Con IA (Claude):     Web tipo, Web asa, Web cierre, Web estampado, Descripción larga

Nunca toca ninguna otra columna (Codigo, Ref., Coste, Stok, Foto…), ni las celdas que ya
tienen valor. Las celdas que rellena se pintan en amarillo para revisarlas.
"""

import io
import json
import math
import re
import unicodedata
from decimal import Decimal, ROUND_FLOOR

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ---------------- Configuración ----------------
MODELO_CLAUDE = "claude-sonnet-5-5"
AMARILLO = PatternFill("solid", fgColor="FFF2A8")
NOMBRE_COL_DESC_LARGA = "Descripción larga"
MAX_FOTOS_POR_MODELO = 6
LADO_MAX_FOTO = 1200  # px, para no mandar fotos enormes a la IA

# Cabeceras del Excel del ERP (se buscan por nombre, sin importar mayúsculas ni acentos)
CABECERAS = {
    "codigo": "codigo",
    "ref": "ref.",
    "descripcion": "descripcion",
    "medidas": "medidas",
    "composicion": "composicion",
    "precio": "precio venta",
    "pvp_online": "pvp tienda online",
    "pvp_rec": "pvp recomendado",
    "color": "colores",
    "web_medidas": "web medidas",
    "tipo": "web tipo",
    "asa": "web asa",
    "cierre": "web cierre",
    "estampado": "web estampado",
    "img1": "web imagen 1",
    "img2": "web imagen 2",
    "img3": "web imagen 3",
    "desc_larga": "descripcion larga",
}
OBLIGATORIAS = ["ref", "descripcion", "precio", "pvp_online", "pvp_rec", "web_medidas",
                "tipo", "asa", "cierre", "estampado"]

# ÚNICAS columnas en las que la herramienta puede escribir
EDITABLES = {"pvp_online", "pvp_rec", "web_medidas", "tipo", "asa", "cierre", "estampado",
             "img1", "img2", "img3", "desc_larga"}

NOMBRE_CAMPO = {
    "pvp_online": "PVP tienda online", "pvp_rec": "PVP recomendado", "web_medidas": "Web medidas",
    "tipo": "Web tipo", "asa": "Web asa", "cierre": "Web cierre", "estampado": "Web estampado",
    "img1": "Web imagen 1", "img2": "Web imagen 2", "img3": "Web imagen 3",
    "desc_larga": "Descripción larga",
}

# Valores permitidos de partida (se suman los que ya haya en el Excel). Editables en la app.
LISTAS_BASE = {
    "tipo": ["Tote", "Hobo", "Bandolera", "Shopper", "Capazo", "Bolso cubo"],
    "asa": ["Mano", "Hombro", "Bandolera", "Mano y bandolera", "Hombro y bandolera"],
    "cierre": ["Cremallera", "Cierre saco", "Imán", "Botón", "Sin cierre"],
    "estampado": ["Liso", "Rayas", "Animal print"],
}
CAMPOS_IA = ["tipo", "asa", "cierre", "estampado"]

PROMPT_DESCRIPCION = (
    "Escribe la descripción larga de la ficha de producto para la web de Kbas (también se usa en "
    "Faire y Ankorstore). Tono cercano y con estilo, buen SEO, en español, un solo párrafo de "
    "60 a 110 palabras. Habla del tipo de bolso, el material, el cierre, cómo se lleva (asa) y para "
    "qué ocasiones es ideal. Menciona el color de ESE artículo, para que cada color tenga un texto "
    "distinto. No pongas las medidas en cm, ni el precio, ni la referencia, ni emojis. "
    "No inventes nada que no esté en los datos o en las fotos."
)


# ---------------- Utilidades ----------------
def normalizar(texto):
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().lower()


def vacia(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def modelo_de(ref):
    """KB1472611_01 -> KB1472611 (mismo modelo, distinto color)."""
    return ref.rsplit("_", 1)[0] if "_" in ref else ref


def pvp_recomendado(precio_venta):
    """Regla Kbas: precio venta x 2,5, redondeado hacia abajo a ,90  (15,90 -> 39,90)."""
    x = (Decimal(str(precio_venta)) * Decimal("2.5")).to_integral_value(rounding=ROUND_FLOOR)
    return float(x + Decimal("0.90"))


def medidas_web(medidas):
    """'46x14x32' -> '46 (largo) x 14 (ancho) x 32 (alto) cm'. Si no son 3 números, None."""
    if vacia(medidas):
        return None
    nums = re.findall(r"\d+(?:[.,]\d+)?", str(medidas))
    partes = re.split(r"\s*[xX×*]\s*", str(medidas).strip())
    if len(nums) != 3 or len(partes) != 3:
        return None
    nums = [n.replace(".", ",") for n in nums]
    return f"{nums[0]} (largo) x {nums[1]} (ancho) x {nums[2]} (alto) cm"


def color_de(fila):
    if fila.get("color"):
        return str(fila["color"]).strip()
    m = re.search(r"COLOR\s+(.+)$", str(fila.get("descripcion") or ""), re.I)
    return m.group(1).strip() if m else ""


def unir_listas(base, encontrados):
    out, vistos = [], set()
    for v in list(base) + list(encontrados):
        v = str(v).strip()
        if v and normalizar(v) not in vistos:
            vistos.add(normalizar(v))
            out.append(v)
    return out


# ---------------- Lectura del Excel ----------------
class FicheroERP:
    def __init__(self, contenido_bytes):
        self.wb = load_workbook(io.BytesIO(contenido_bytes))
        self.ws = self.wb.worksheets[0]
        self.col = {}
        self.avisos = []
        cab = {normalizar(c.value): c.column for c in self.ws[1] if not vacia(c.value)}
        for clave, nombre in CABECERAS.items():
            if clave == "desc_larga":
                encontrada = next((col for n, col in cab.items() if "descripcion larga" in n), None)
            else:
                encontrada = cab.get(nombre)
            if encontrada:
                self.col[clave] = encontrada
        faltan = [CABECERAS[k] for k in OBLIGATORIAS if k not in self.col]
        if faltan:
            raise ValueError("Al Excel le faltan estas columnas: " + ", ".join(faltan))
        if "desc_larga" not in self.col:
            nueva = self.ws.max_column + 1
            self.ws.cell(1, nueva, NOMBRE_COL_DESC_LARGA)
            self.col["desc_larga"] = nueva
            self.avisos.append(
                "El Excel no tiene la columna «Descripción larga» (la tiene que añadir Pepe en la "
                "exportación). La he añadido al final para la prueba, pero el ERP todavía no la importará.")

        self.filas = []      # filas válidas
        self.saltadas = []   # (fila, ref, motivo)
        for r in range(2, self.ws.max_row + 1):
            ref = self.ws.cell(r, self.col["ref"]).value
            if vacia(ref):
                continue
            ref = str(ref).strip()
            precio = self.ws.cell(r, self.col["precio"]).value
            if not isinstance(precio, (int, float)):
                # p. ej. composición con FORRO que descuadra las columnas: no tocamos la fila
                self.saltadas.append((r, ref, f"columnas descuadradas (Precio venta = «{precio}»)"))
                continue
            d = {k: self.ws.cell(r, c).value for k, c in self.col.items()}
            d["_fila"], d["ref"] = r, ref
            self.filas.append(d)

    def valores_en_uso(self, campo):
        return [f[campo] for f in self.filas if not vacia(f.get(campo))]

    def escribir(self, fila, campo, valor):
        """Escribe SOLO en columnas editables y SOLO si la celda está vacía."""
        if campo not in EDITABLES:
            raise ValueError(f"Columna protegida: {campo}")
        celda = self.ws.cell(fila["_fila"], self.col[campo])
        if not vacia(celda.value) or vacia(valor):
            return False
        celda.value = valor
        celda.fill = AMARILLO
        fila[campo] = valor
        return True

    def guardar(self):
        buf = io.BytesIO()
        self.wb.save(buf)
        buf.seek(0)
        return buf.getvalue()


# ---------------- Relleno por reglas ----------------
def rellenar_reglas(fe, url_base_fotos=""):
    cambios = []
    url_base = (url_base_fotos or "").strip().rstrip("/")
    for f in fe.filas:
        pvp = pvp_recomendado(f["precio"])
        for campo in ("pvp_rec", "pvp_online"):
            if fe.escribir(f, campo, pvp):
                cambios.append((f["ref"], campo, pvp, "regla ×2,5"))
        if vacia(f.get("web_medidas")):
            mw = medidas_web(f.get("medidas"))
            if mw and fe.escribir(f, "web_medidas", mw):
                cambios.append((f["ref"], "web_medidas", mw, "regla"))
            elif not mw:
                cambios.append((f["ref"], "web_medidas", "", f"sin rellenar: medidas «{f.get('medidas')}» no son 3 números"))
        if url_base:
            for campo, suf in (("img1", ""), ("img2", "_D"), ("img3", "_LT")):
                if campo in fe.col:
                    url = f"{url_base}/{f['ref']}{suf}.jpg"
                    if fe.escribir(f, campo, url):
                        cambios.append((f["ref"], campo, url, "regla"))
    return cambios


# ---------------- Relleno con IA ----------------
def preparar_foto(nombre, datos):
    """Reduce la foto y la pasa a JPEG base64 para la API."""
    import base64
    from PIL import Image
    try:
        im = Image.open(io.BytesIO(datos))
        im = im.convert("RGB")
        im.thumbnail((LADO_MAX_FOTO, LADO_MAX_FOTO))
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=85)
        datos = buf.getvalue()
    except Exception:
        pass
    return {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg",
                                         "data": base64.standard_b64encode(datos).decode()}}


def fotos_del_modelo(refs, fotos):
    """fotos: {ref_color: [(nombre, bytes), ...] ordenadas}. Principal de cada color + detalle/lateral del primero."""
    out = []
    for i, ref in enumerate(refs):
        lista = fotos.get(ref.upper(), [])
        out.extend(lista[:3] if i == 0 else lista[:1])
    return out[:MAX_FOTOS_POR_MODELO]


def ejemplos_clasificacion(fe, max_ej=10):
    vistos, lineas = set(), []
    for f in fe.filas:
        if all(not vacia(f.get(c)) for c in CAMPOS_IA):
            m = modelo_de(f["ref"])
            if m in vistos:
                continue
            vistos.add(m)
            lineas.append(f"- «{f['descripcion']}» ({f.get('composicion') or ''}) → tipo: {f['tipo']} · "
                          f"asa: {f['asa']} · cierre: {f['cierre']} · estampado: {f['estampado']}")
            if len(lineas) >= max_ej:
                break
    return lineas


def ejemplos_descripcion(fe, max_ej=3):
    return [f"- {f['desc_larga']}" for f in fe.filas if not vacia(f.get("desc_larga"))][:max_ej]


def herramienta(listas, refs):
    props = {c: {"type": "string", "enum": listas[c] + ["?"],
                 "description": f"Valor de «{NOMBRE_CAMPO[c]}». Usa '?' solo si no se puede saber."}
             for c in CAMPOS_IA}
    props["descripciones"] = {
        "type": "array",
        "description": "Una descripción larga por cada referencia-color, en el mismo orden.",
        "items": {"type": "object",
                  "properties": {"ref": {"type": "string", "enum": refs},
                                 "descripcion_larga": {"type": "string"}},
                  "required": ["ref", "descripcion_larga"],
                  "additionalProperties": False},
    }
    return {"name": "guardar_ficha_web",
            "description": "Guarda los campos web de un modelo de bolso y sus colores.",
            "strict": True,
            "input_schema": {"type": "object", "properties": props,
                             "required": CAMPOS_IA + ["descripciones"],
                             "additionalProperties": False}}


def pedir_a_claude(client, filas_modelo, listas, prompt_desc, ej_clasif, ej_desc, fotos_modelo):
    refs = [f["ref"] for f in filas_modelo]
    base = filas_modelo[0]
    datos = [
        "Eres el responsable de catálogo de Kbas, mayorista de bolsos. Rellena los campos web de este "
        "modelo. Tipo, asa, cierre y estampado son iguales para todos sus colores y tienen que ser "
        "EXACTAMENTE uno de los valores permitidos.",
        "",
        "Datos del modelo (son la verdad; no inventes nada que no esté aquí o en las fotos):",
        f"- Descripción ERP: {base['descripcion']}",
        f"- Composición: {base.get('composicion') or '—'}",
        f"- Medidas (largo x ancho x alto, solo para saber el tamaño): {base.get('medidas') or '—'}",
        "- Colores (referencia → color): " + ", ".join(f"{f['ref']} → {color_de(f)}" for f in filas_modelo),
    ]
    if ej_clasif:
        datos += ["", "Así hemos clasificado otros modelos (sigue el mismo criterio):"] + ej_clasif
    datos += ["", "Instrucciones para la descripción larga:", prompt_desc]
    datos_final = ["", "Responde SOLO llamando a la herramienta guardar_ficha_web, sin texto aparte."]
    if ej_desc:
        datos += ["", "Ejemplos de descripciones nuestras (copia el estilo, no el contenido):"] + ej_desc
    if not fotos_modelo:
        datos += ["", "No hay fotos: básate solo en los datos."]

    contenido = [preparar_foto(n, b) for n, b in fotos_modelo]
    contenido.append({"type": "text", "text": "\n".join(datos + datos_final)})
    # Sonnet/Opus 5.5 no aceptan forzar la herramienta (tool_choice "tool"/"any" -> error 400):
    # se usa "auto" + herramienta estricta + instrucción en el prompt, con un reintento.
    for _ in range(2):
        resp = client.messages.create(
            model=MODELO_CLAUDE, max_tokens=6000,
            tools=[herramienta(listas, refs)],
            tool_choice={"type": "auto"},
            messages=[{"role": "user", "content": contenido}],
        )
        for b in resp.content:
            if getattr(b, "type", "") == "tool_use":
                return b.input
    raise RuntimeError("La IA no devolvió la ficha")


def rellenar_ia(fe, client, listas, prompt_desc=PROMPT_DESCRIPCION, fotos=None, progreso=None):
    """Una llamada por modelo (todos sus colores juntos). Solo escribe valores de la lista cerrada."""
    fotos = fotos or {}
    cambios = []
    modelos = {}
    for f in fe.filas:
        modelos.setdefault(modelo_de(f["ref"]), []).append(f)
    pendientes = {m: fs for m, fs in modelos.items()
                  if any(vacia(f.get(c)) for f in fs for c in CAMPOS_IA + ["desc_larga"])}
    ej_clasif, ej_desc = ejemplos_clasificacion(fe), ejemplos_descripcion(fe)
    permitidos = {c: {normalizar(v): v for v in listas[c]} for c in CAMPOS_IA}

    for i, (m, fs) in enumerate(pendientes.items()):
        try:
            res = pedir_a_claude(client, fs, listas, prompt_desc, ej_clasif, ej_desc,
                                 fotos_del_modelo([f["ref"] for f in fs], fotos))
        except Exception as e:
            cambios.append((m, "—", "", f"ERROR IA: {e}"))
            if progreso:
                progreso((i + 1) / len(pendientes))
            continue
        descs = {d.get("ref"): (d.get("descripcion_larga") or "").strip()
                 for d in res.get("descripciones", []) if isinstance(d, dict)}
        for f in fs:
            for c in CAMPOS_IA:
                if not vacia(f.get(c)):
                    continue
                valor = permitidos[c].get(normalizar(res.get(c, "")))
                if valor is None:
                    cambios.append((f["ref"], c, "", "sin rellenar: la IA no lo tiene claro"))
                elif fe.escribir(f, c, valor):
                    cambios.append((f["ref"], c, valor, "IA"))
            if vacia(f.get("desc_larga")):
                texto = descs.get(f["ref"], "")
                if texto and fe.escribir(f, "desc_larga", texto):
                    cambios.append((f["ref"], "desc_larga", texto, "IA"))
                elif not texto:
                    cambios.append((f["ref"], "desc_larga", "", "sin rellenar: la IA no la devolvió"))
        if progreso:
            progreso((i + 1) / len(pendientes))
    return cambios


# ---------------- Fotos subidas ----------------
SUFIJOS_VISTA = ("_LT", "_D", "_H")


def agrupar_fotos(archivos):
    """[(nombre, bytes)] -> {ref_color: [(nombre, bytes)]} con la principal primero."""
    import os
    grupos = {}
    for nombre, datos in archivos:
        stem = os.path.splitext(os.path.basename(nombre))[0].strip()
        base, orden = stem, 0
        for i, suf in enumerate(SUFIJOS_VISTA, 1):
            if stem.upper().endswith(suf):
                base, orden = stem[: -len(suf)], {"_D": 1, "_LT": 2, "_H": 3}[suf]
                break
        grupos.setdefault(base.upper(), []).append((orden, nombre, datos))
    return {k: [(n, d) for _, n, d in sorted(v, key=lambda t: t[0])] for k, v in grupos.items()}
