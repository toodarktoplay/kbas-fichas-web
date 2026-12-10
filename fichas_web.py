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

import csv
import datetime
import io
import os
import json
import math
import re
import unicodedata
from decimal import Decimal, ROUND_FLOOR

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ---------------- Configuración ----------------
VERSION = "2026-12-10 · papel → fibra en las descripciones"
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
    "img4": "web imagen 4",
    "desc_larga": "descripcion larga",
}
OBLIGATORIAS = ["ref", "descripcion", "precio", "pvp_online", "pvp_rec", "web_medidas",
                "tipo", "asa", "cierre", "estampado"]

# ÚNICAS columnas en las que la herramienta puede escribir
EDITABLES = {"pvp_online", "pvp_rec", "web_medidas", "tipo", "asa", "cierre", "estampado",
             "img1", "img2", "img3", "img4", "desc_larga"}  # Web imagen 4 (AB) solo si está vacía

NOMBRE_CAMPO = {
    "pvp_online": "PVP tienda online", "pvp_rec": "PVP recomendado", "web_medidas": "Web medidas",
    "tipo": "Web tipo", "asa": "Web asa", "cierre": "Web cierre", "estampado": "Web estampado",
    "img1": "Web imagen 1", "img2": "Web imagen 2", "img3": "Web imagen 3", "img4": "Web imagen 4",
    "desc_larga": "Descripción larga",
}

# Valores permitidos de partida (se suman los que ya haya en el Excel). Editables en la app.
LISTAS_BASE = {
    "tipo": ["Tote", "Hobo", "Bandolera", "Shopper", "Capazo", "Bolso cubo", "Cartera", "Monedero",
             "Bolso fiesta", "Bolso playa", "Neceser", "Mochila"],
    "asa": ["Mano", "Hombro", "Bandolera", "Mano y hombro", "Mano y bandolera", "Hombro y bandolera", "Mochila"],
    "cierre": ["Cremallera", "Saco", "Magnético", "Botón", "Boquilla", "Abierto"],
    "estampado": ["Liso", "Rayas", "Animal print", "Flores", "Acolchado", "Étnico", "Franjas", "Marino",
                  "Tie dye", "Jaspeado", "Zig zag", "Crochet", "Ondas"],
}
PREFIJO_FIESTA = "VF"   # Volum: las referencias VF son siempre "Bolso fiesta" (y casi siempre cierre boquilla)
CAMPOS_IA = ["tipo", "asa", "cierre", "estampado"]

PROMPT_DESCRIPCION = (
    "Escribe la descripción larga de la ficha de producto para la web de Kbas (también se usa en "
    "Faire y Ankorstore). Tono cercano y con estilo, buen SEO, en español, un solo párrafo de "
    "60 a 110 palabras. Habla del tipo de bolso, el material, el cierre, cómo se lleva (asa) y para "
    "qué ocasiones es ideal. Menciona el color de ESE artículo, para que cada color tenga un texto "
    "distinto. No pongas las medidas en cm, ni el precio, ni la referencia, ni emojis. "
    "No inventes nada que no esté en los datos o en las fotos. "
    "Material: si el bolso es de papel o celulosa, di siempre que es de «fibra» (p. ej. «hecho de fibra», "
    "«bolso de fibra»); NUNCA escribas «papel», «celulosa» ni «fibra natural»."
)
PALABRAS_PROHIBIDAS = ["papel", "celulosa", "fibra natural"]


def material_web(texto):
    """En lo que se manda a la IA: papel/celulosa -> fibra (la composición real ya va en la etiqueta)."""
    t = re.sub(r"\bpapel(es)?\b", "fibra", str(texto or ""), flags=re.I)
    return re.sub(r"\bcelulosa\b", "fibra", t, flags=re.I)


def palabras_prohibidas(texto):
    n = normalizar(texto)
    return [p for p in PALABRAS_PROHIBIDAS if re.search(rf"\b{p}\b", n)]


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


def valor_csv(v, decimal="."):
    """Pasa una celda a texto como lo guardaría Excel en español, sin ; ni saltos de línea ni comillas
    (así ninguna celda va entre comillas y el importador del ERP no se descuadra)."""
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        s = f"{v:.2f}" if round(v, 2) == v else repr(v)
        return s.replace(".", decimal)      # 39.9 -> 39.90 (o 39,90 con decimal=",")
    if isinstance(v, int):
        return str(v)
    t = str(v).replace(";", ",").replace('"', "”")
    return re.sub(r"\s*[\r\n]+\s*", " ", t)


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

    def csv(self, codificacion="cp1252", decimal="."):
        """CSV para el menú de importar del ERP: mismas columnas que el Excel, separadas por ;
        Las filas descuadradas (self.saltadas) NO se incluyen, para no importar datos movidos de columna."""
        saltar = {r for r, _, _ in self.saltadas}
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";", lineterminator="\r\n")
        for r, fila in enumerate(self.ws.iter_rows(min_row=1, max_col=self.ws.max_column, values_only=True), 1):
            if r in saltar:
                continue
            valores = [valor_csv(v, decimal) for v in fila]
            if r > 1 and not any(v.strip() for v in valores):
                continue  # filas vacías
            w.writerow(valores)
        return buf.getvalue().encode(codificacion, errors="replace")


def excel_a_csv(contenido_bytes, codificacion="cp1252", decimal="."):
    """Convierte un Excel del ERP (p. ej. ya revisado a mano) al CSV que importa el ERP.
    El ERP de Kbas lee los decimales con punto (54.90). Devuelve (bytes_csv, filas_saltadas)."""
    fe = FicheroERP(contenido_bytes)
    return fe.csv(codificacion, decimal), fe.saltadas


# ---------------- Relleno por reglas ----------------
def rellenar_reglas(fe, url_base_fotos="", fotos_disponibles=None):
    """fotos_disponibles: lista de nombres de archivo que EXISTEN en el alojamiento (None = no tocar imágenes)."""
    cambios = []
    url_base = (url_base_fotos or "").strip().rstrip("/")
    for f in fe.filas:
        if f["ref"].upper().startswith(PREFIJO_FIESTA) and fe.escribir(f, "tipo", "Bolso fiesta"):
            cambios.append((f["ref"], "tipo", "Bolso fiesta", "regla VF"))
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
    if url_base and fotos_disponibles is not None:
        por_ref = fotos_por_ref(fotos_disponibles)
        campos_img = [c for c in ("img1", "img2", "img3", "img4") if c in fe.col]
        campos_ya = [c for c in ("img1", "img2", "img3") if c in fe.col]  # si estas tienen algo, la fila no se toca
        if not campos_img:
            cambios.append(("—", "img1", "", "sin rellenar: el Excel no tiene columnas «Web imagen 1–4»"))
        for f in fe.filas:
            if any(not vacia(f.get(c)) for c in campos_ya):
                # ya tiene imágenes (p. ej. enlaces de ImageShack del año pasado): no se toca
                ya = next(str(f.get(c)) for c in campos_ya if not vacia(f.get(c)))
                cambios.append((f["ref"], "img1", "", f"sin rellenar: ya tenía imagen («{ya[:60]}»)"))
                continue
            nombres = por_ref.get(f["ref"].upper(), [])
            if not nombres:
                cambios.append((f["ref"], "img1", "", "sin rellenar: no hay fotos de esta referencia en fotos.kbas.es"))
                continue
            for campo, nombre in zip(campos_img, nombres):
                url = f"{url_base}/{nombre}"
                if fe.escribir(f, campo, url):
                    cambios.append((f["ref"], campo, url, "foto encontrada"))
                elif campo == "img4" and not vacia(f.get("img4")):
                    cambios.append((f["ref"], "img4", "", f"sin rellenar: Web imagen 4 ya tenía valor (sin usar: {nombre})"))
            if len(nombres) > len(campos_img):
                cambios.append((f["ref"], campos_img[-1], "", f"aviso: hay {len(nombres)} fotos, solo caben {len(campos_img)} "
                                f"(sin usar: {', '.join(nombres[len(campos_img):])})"))
    return cambios


# ---------------- Fotos en el alojamiento (fotos.kbas.es / Bunny) ----------------
EXT_FOTO = (".jpg", ".jpeg", ".png", ".webp")
ORDEN_VISTAS = ["", "D", "LT", "H"]   # principal, detalle, lateral-trasera, con asa; luego el resto (A-Z)


def separar_nombre(nombre):
    """'KB1472701_01_LT.jpg' -> ('KB1472701_01', 'LT'). La vista son solo letras; el color son números."""
    stem, ext = os.path.splitext(os.path.basename(nombre))
    if ext.lower() not in EXT_FOTO:
        return None, None
    m = re.match(r"^(.+?_\d+)(?:_([A-Za-z]+))?$", stem)
    if not m:
        return stem.upper(), ""
    return m.group(1).upper(), (m.group(2) or "").upper()


def fotos_por_ref(nombres):
    """{REF: [nombres ordenados: principal, _D, _LT, _H, otras letras A-Z]}"""
    grupos = {}
    for n in nombres:
        ref, vista = separar_nombre(n)
        if ref:
            grupos.setdefault(ref, []).append((vista, n))
    def clave(t):
        v = t[0]
        return (ORDEN_VISTAS.index(v), "") if v in ORDEN_VISTAS else (len(ORDEN_VISTAS), v)
    return {r: [n for _, n in sorted(v, key=clave)] for r, v in grupos.items()}


def listar_bunny(zona, clave, host="storage.bunnycdn.com"):
    """Lista los archivos de la raíz del almacén de Bunny (necesita la contraseña del Storage)."""
    import urllib.request
    req = urllib.request.Request(f"https://{host}/{zona}/", headers={"AccessKey": clave, "accept": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        datos = json.loads(r.read().decode())
    return [d["ObjectName"] for d in datos if not d.get("IsDirectory")]


def existe_url(url):
    import urllib.request
    try:
        req = urllib.request.Request(url, method="HEAD")
        with urllib.request.urlopen(req, timeout=15) as r:
            return 200 <= r.status < 300
    except Exception:
        return False


def comprobar_en_web(url_base, nombres):
    """Sin clave de Bunny: de las fotos subidas a la herramienta, devuelve las que existen en url_base."""
    from concurrent.futures import ThreadPoolExecutor
    url_base = url_base.strip().rstrip("/")
    nombres = list(dict.fromkeys(os.path.basename(n) for n in nombres))
    with ThreadPoolExecutor(max_workers=16) as ex:
        ok = list(ex.map(lambda n: existe_url(f"{url_base}/{n}"), nombres))
    return [n for n, e in zip(nombres, ok) if e]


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
            lineas.append(f"- «{material_web(f['descripcion'])}» ({material_web(f.get('composicion'))}) → tipo: {f['tipo']} · "
                          f"asa: {f['asa']} · cierre: {f['cierre']} · estampado: {f['estampado']}")
            if len(lineas) >= max_ej:
                break
    return lineas


def ejemplos_descripcion(fe, max_ej=3):
    return [f"- {f['desc_larga']}" for f in fe.filas
            if not vacia(f.get("desc_larga")) and not palabras_prohibidas(f["desc_larga"])][:max_ej]


def extraer_json(texto):
    """Saca el primer objeto JSON del texto (tolera ```json ... ``` y texto alrededor)."""
    t = re.sub(r"```(?:json)?", "", texto)
    ini, fin = t.find("{"), t.rfind("}")
    if ini < 0 or fin <= ini:
        raise ValueError("la respuesta no trae JSON: " + texto[:200])
    return json.loads(t[ini:fin + 1])


def pedir_a_claude(client, filas_modelo, listas, prompt_desc, ej_clasif, ej_desc, fotos_modelo):
    refs = [f["ref"] for f in filas_modelo]
    base = filas_modelo[0]
    datos = [
        "Eres el responsable de catálogo de Kbas, mayorista de bolsos. Rellena los campos web de este "
        "modelo. Tipo, asa, cierre y estampado son iguales para todos sus colores.",
        "",
        "Datos del modelo (son la verdad; no inventes nada que no esté aquí o en las fotos):",
        f"- Descripción ERP: {material_web(base['descripcion'])}",
        f"- Composición: {material_web(base.get('composicion')) or '—'}",
        f"- Medidas (largo x ancho x alto, solo para saber el tamaño): {base.get('medidas') or '—'}",
        "- Colores (referencia → color): " + ", ".join(f"{f['ref']} → {color_de(f)}" for f in filas_modelo),
    ]
    if refs[0].upper().startswith(PREFIJO_FIESTA):
        datos += ["- Es un bolso de fiesta de Volum: el tipo es «Bolso fiesta» y casi siempre cierra con "
                  "«Boquilla»; pon Boquilla salvo que en las fotos se vea claramente otro cierre."]
    datos += [
        "",
        "Valores permitidos (usa EXACTAMENTE uno de cada lista; si no se puede saber, pon \"?\"):",
    ] + [f"- {c}: " + " | ".join(listas[c]) for c in CAMPOS_IA]
    if ej_clasif:
        datos += ["", "Así hemos clasificado otros modelos (sigue el mismo criterio):"] + ej_clasif
    datos += ["", "Instrucciones para la descripción larga:", prompt_desc]
    if ej_desc:
        datos += ["", "Ejemplos de descripciones nuestras (copia el estilo, no el contenido):"] + ej_desc
    if not fotos_modelo:
        datos += ["", "No hay fotos: básate solo en los datos."]
    plantilla = {c: "..." for c in CAMPOS_IA}
    plantilla["descripciones"] = {r: "..." for r in refs}
    datos += ["", "Responde SOLO con un JSON válido, sin texto antes ni después, con esta forma exacta "
              "(una descripción por cada referencia):", json.dumps(plantilla, ensure_ascii=False)]

    contenido = [preparar_foto(n, b) for n, b in fotos_modelo]
    contenido.append({"type": "text", "text": "\n".join(datos)})
    ultimo_error = None
    for _ in range(2):  # un reintento si el JSON sale mal
        resp = client.messages.create(
            model=MODELO_CLAUDE, max_tokens=6000,
            messages=[{"role": "user", "content": contenido}],
        )
        texto = "".join(getattr(b, "text", "") for b in resp.content if getattr(b, "type", "") == "text")
        try:
            res = extraer_json(texto)
        except Exception as e:
            ultimo_error = e
            continue
        descs = res.get("descripciones") or {}
        if isinstance(descs, list):  # por si lo devuelve como lista
            descs = {d.get("ref"): d.get("descripcion_larga") or d.get("descripcion") for d in descs if isinstance(d, dict)}
        res["descripciones"] = [{"ref": r, "descripcion_larga": v} for r, v in descs.items()]
        return res
    raise RuntimeError(f"La IA no devolvió un JSON válido ({ultimo_error})")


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
                    malas = palabras_prohibidas(texto)
                    cambios.append((f["ref"], "desc_larga", texto,
                                    "IA — REVISAR: dice " + ", ".join(f"«{m}»" for m in malas) if malas else "IA"))
                elif not texto:
                    cambios.append((f["ref"], "desc_larga", "", "sin rellenar: la IA no la devolvió"))
        if progreso:
            progreso((i + 1) / len(pendientes))
    return cambios


# ---------------- Fotos subidas ----------------
def agrupar_fotos(archivos):
    """[(nombre, bytes)] -> {REF: [(nombre, bytes)]} en orden principal, _D, _LT, _H, resto A-Z."""
    orden = fotos_por_ref([n for n, _ in archivos])
    datos = {n: d for n, d in archivos}
    return {ref: [(n, datos[n]) for n in nombres] for ref, nombres in orden.items()}
