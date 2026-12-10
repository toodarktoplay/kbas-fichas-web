# -*- coding: utf-8 -*-
"""
Rellenar fichas web — Kbas Office
Sube la exportación de artículos del ERP (+ fotos opcionales). La herramienta rellena
solo las celdas vacías de los campos web y te devuelve el MISMO Excel, con lo nuevo en
amarillo, listo para revisar e importar en el ERP.
"""

import os
import pandas as pd
import streamlit as st

import fichas_web as fw

st.set_page_config(page_title="Rellenar fichas web · Kbas", page_icon="🧾", layout="wide")
st.title("🧾 Rellenar fichas web")
st.caption(f"Versión de la lógica: {getattr(fw, 'VERSION', 'ANTIGUA (no se ha cargado el fichas_web.py nuevo)')} · archivo: {fw.__file__}")
st.caption("Sube el Excel que sacas del ERP. Se rellenan solo las celdas vacías de los campos web "
           "(PVP, medidas, tipo, asa, cierre, estampado y descripción larga). Lo nuevo sale en "
           "amarillo. Ninguna otra columna se toca.")


def secreto(nombre):
    try:
        return st.secrets.get(nombre, "")
    except Exception:
        return ""


# --- Contraseña (solo si hay 'app_password' en Secrets) ---
_pw = secreto("app_password")
if _pw and not st.session_state.get("_auth_ok"):
    _in = st.text_input("Contraseña", type="password")
    if _in == _pw:
        st.session_state["_auth_ok"] = True
    else:
        if _in:
            st.error("Contraseña incorrecta.")
        st.stop()

# --- Clave de Claude: solo en servidor ---
api_key = secreto("anthropic_api_key")
with st.sidebar:
    st.subheader("Motor de IA")
    if api_key:
        st.success("Clave de Claude cargada ✓")
    else:
        api_key = st.text_input("Clave de API de Claude", type="password")
        st.caption("Sin clave solo se rellenan los campos por regla (PVP y medidas).")
    usar_ia = st.checkbox("Rellenar tipo, asa, cierre, estampado y descripción con IA", value=True)

    st.subheader("Imágenes")
    usar_fotos = st.checkbox("Rellenar Web imagen 1–4 con las fotos de fotos.kbas.es", value=True)
    url_base = st.text_input("Dirección de las fotos", "https://fotos.kbas.es", disabled=not usar_fotos)
    bunny_zona, bunny_clave = secreto("bunny_storage_zone"), secreto("bunny_storage_key")
    if usar_fotos:
        if bunny_zona and bunny_clave:
            st.caption("Se mira qué fotos hay en el almacén de Bunny.")
        else:
            st.caption("Sin clave de Bunny: se comprueban en la web solo las fotos que subas aquí abajo.")
    st.caption("Orden: principal, _D, _LT, _H y luego otras letras (A-Z). Máximo 4. Si Web imagen 4 ya tiene algo puesto a mano, se respeta.")

    st.subheader("CSV para el ERP")
    _cod = st.radio("Codificación", ["ANSI (Windows-1252)", "UTF-8"],
                    help="ANSI es lo que sale al guardar desde Excel como «CSV (delimitado por comas)». "
                         "Si en el ERP los acentos o la ñ salen raros (Ã©, Ã±…), prueba con la otra.")
    CODIFICACION = "cp1252" if _cod.startswith("ANSI") else "utf-8-sig"
    _dec = st.radio("Decimales", ["Punto (54.90)", "Coma (54,90)"],
                    help="El ERP lee los precios con punto. Con coma se queda solo con la parte entera (54).")
    DECIMAL = "." if _dec.startswith("Punto") else ","


def descargar_csv(datos_xlsx, nombre_base, clave):
    try:
        datos_csv, saltadas = fw.excel_a_csv(datos_xlsx, CODIFICACION, DECIMAL)
    except Exception as e:
        st.error(f"No he podido generar el CSV: {e}")
        return
    if saltadas:
        st.warning("Estas filas NO van en el CSV (columnas descuadradas, revísalas a mano en el ERP): " +
                   ", ".join(ref for _, ref, _ in saltadas))
    st.download_button("⬇ Descargar CSV para importar en el ERP", datos_csv, f"{nombre_base}.csv",
                       "text/csv", key=clave)


with st.expander("¿Ya has revisado el Excel? Conviértelo aquí a CSV para el ERP"):
    revisado = st.file_uploader("Excel revisado", type=["xlsx"], key="revisado")
    if revisado is not None:
        descargar_csv(revisado.getvalue(), os.path.splitext(revisado.name)[0], "csv_revisado")
        st.caption("Súbelo en el menú de importar del ERP (si no ves el menú: Ctrl + F5 o vuelve a entrar).")

excel = st.file_uploader("Excel exportado del ERP", type=["xlsx"])
fotos = st.file_uploader("Fotos de producto (opcional, mejoran mucho la IA) — nombradas por referencia",
                         type=["jpg", "jpeg", "png"], accept_multiple_files=True)

if excel is None:
    st.info("Sube el Excel del ERP para empezar.")
    st.stop()

try:
    fe = fw.FicheroERP(excel.getvalue())
except Exception as e:
    st.error(f"No he podido leer el Excel: {e}")
    st.stop()

for a in fe.avisos:
    st.warning(a)
if fe.saltadas:
    st.warning("Estas filas no se tocarán: " +
               "; ".join(f"{ref} (fila {r}: {motivo})" for r, ref, motivo in fe.saltadas))

# Resumen de lo que falta
faltan = {fw.NOMBRE_CAMPO[c]: sum(1 for f in fe.filas if fw.vacia(f.get(c)))
          for c in ["pvp_online", "pvp_rec", "web_medidas", "tipo", "asa", "cierre", "estampado", "desc_larga"]}
st.success(f"**{len(fe.filas)} artículos** leídos.")
st.dataframe(pd.DataFrame([faltan], index=["Vacíos"]), use_container_width=True)

# Listas cerradas (editables)
with st.expander("Valores permitidos (la IA solo puede elegir de aquí)"):
    st.caption("Uno por línea. Ya incluyen los que hay en el Excel. Lo que cambies aquí vale solo para esta vez; "
               "para cambiarlo siempre, se edita LISTAS_BASE en fichas_web.py.")
    cols = st.columns(4)
    listas = {}
    for col, campo in zip(cols, fw.CAMPOS_IA):
        inicial = fw.unir_listas(fw.LISTAS_BASE[campo], fe.valores_en_uso(campo))
        # la clave depende del contenido: si cambia LISTAS_BASE o el Excel, la caja se reinicia con la lista nueva
        texto = col.text_area(fw.NOMBRE_CAMPO[campo], "\n".join(inicial), height=180,
                              key=f"l_{campo}_{abs(hash(tuple(inicial)))}")
        listas[campo] = fw.unir_listas([], texto.splitlines())

with st.expander("Instrucciones para la descripción larga"):
    prompt_desc = st.text_area("Prompt", fw.PROMPT_DESCRIPCION, height=160)

grupos_fotos = fw.agrupar_fotos([(f.name, f.getvalue()) for f in (fotos or [])])
if grupos_fotos:
    refs_excel = {f["ref"].upper() for f in fe.filas}
    sin_fila = [r for r in grupos_fotos if r not in refs_excel]
    st.caption(f"{len(grupos_fotos)} referencias con fotos." +
               (f" Sin artículo en el Excel: {', '.join(sin_fila)}" if sin_fila else ""))

if st.button("Rellenar", type="primary"):
    disponibles = None
    if usar_fotos and url_base.strip():
        with st.spinner("Buscando las fotos en fotos.kbas.es…"):
            try:
                if bunny_zona and bunny_clave:
                    disponibles = fw.listar_bunny(bunny_zona, bunny_clave,
                                                  secreto("bunny_storage_host") or "storage.bunnycdn.com")
                else:
                    disponibles = fw.comprobar_en_web(url_base, [f.name for f in (fotos or [])])
                st.info(f"{len(disponibles)} fotos encontradas en {url_base}.")
            except Exception as e:
                st.error(f"No he podido leer las fotos de Bunny: {e}")
                disponibles = None
    if not usar_fotos:
        st.info("Imágenes: la casilla «Rellenar Web imagen 1–4» está desmarcada, no se ponen links.")
    cambios = fw.rellenar_reglas(fe, url_base, disponibles)
    if usar_ia and api_key:
        import anthropic
        client = anthropic.Anthropic(api_key=api_key)
        barra = st.progress(0.0, text="La IA está rellenando los modelos…")
        cambios += fw.rellenar_ia(fe, client, listas, prompt_desc, grupos_fotos,
                                  progreso=lambda p: barra.progress(p, text="La IA está rellenando los modelos…"))
        barra.empty()
    elif usar_ia:
        st.warning("Sin clave de Claude: solo se han rellenado los campos por regla.")
    st.session_state["resultado"] = (fe.guardar(), cambios, excel.name)

if "resultado" in st.session_state:
    datos, cambios, nombre = st.session_state["resultado"]
    tabla = pd.DataFrame(
        [{"Ref.": r, "Campo": fw.NOMBRE_CAMPO.get(c, c), "Valor": v, "Origen": o} for r, c, v, o in cambios])
    rellenos = tabla[tabla["Valor"].astype(str) != ""] if not tabla.empty else tabla
    pendientes = tabla[tabla["Valor"].astype(str) == ""] if not tabla.empty else tabla
    st.success(f"{len(rellenos)} celdas rellenadas (en amarillo en el Excel).")
    errores = [o for _, _, _, o in cambios if str(o).startswith("ERROR")]
    if errores:
        st.error(f"La IA ha fallado en {len(errores)} modelo(s). Primer error completo:")
        st.code(errores[0])
    revisar = rellenos[rellenos["Origen"].astype(str).str.contains("REVISAR")] if not rellenos.empty else rellenos
    if not revisar.empty:
        st.warning(f"{len(revisar)} descripción(es) dicen «papel», «celulosa» o «fibra natural»: cámbialo por «fibra» en el Excel.")
        st.dataframe(revisar, use_container_width=True, hide_index=True)
    if not pendientes.empty:
        st.warning(f"{len(pendientes)} celdas se quedan vacías para que las rellenes tú:")
        st.dataframe(pendientes, use_container_width=True, hide_index=True)
    with st.expander("Ver todo lo rellenado"):
        st.dataframe(rellenos, use_container_width=True, hide_index=True)
    base, _ = os.path.splitext(nombre)
    st.download_button("⬇ Descargar Excel para revisar", datos, f"{base}_relleno.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    descargar_csv(datos, f"{base}_relleno", "csv_directo")
    st.caption("Lo normal: descarga el Excel, revisa lo amarillo (sobre todo el PVP tienda online de los "
               "modelos de El Corte Inglés) y conviértelo a CSV arriba, en «¿Ya has revisado el Excel?». "
               "El CSV directo solo si no hace falta tocar nada.")
