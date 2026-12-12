import streamlit as st
import pandas as pd
import requests
import base64
import json

GITHUB_REPO = "rcanov/dashboard-control-documentario"
RUTA_ESTRUCTURA = "estructura_proyectos.json"


def _sincronizar_estructura_en_memoria(nueva_estructura: dict):
    """Actualiza ESTRUCTURA_PROYECTOS in-place y fuerza recarga limpia en el dashboard."""
    if isinstance(nueva_estructura, dict):
        ESTRUCTURA_PROYECTOS.clear()
        ESTRUCTURA_PROYECTOS.update(nueva_estructura)

    st.cache_data.clear()
    st.session_state["version_cache"] = st.session_state.get("version_cache", 0) + 1
    st.session_state["forzar_reescaneo_estructura"] = True
    st.session_state.pop("reporte_global_corte", None)
    st.session_state.pop("reporte_global_df", None)
    st.session_state.pop("reporte_global_docs_df", None)
    st.session_state.pop("consolidado_resultado", None)


def _obtener_github_token() -> str:
    try:
        if "GITHUB_TOKEN" in st.secrets:
            return str(st.secrets["GITHUB_TOKEN"]).strip()
    except Exception:
        pass
    try:
        return str(st.secrets.get("GITHUB_TOKEN", "")).strip()
    except Exception:
        return ""


def _get_headers():
    token = _obtener_github_token()
    headers = {"Accept": "application/vnd.github.v3+json"}
    if token:
        headers["Authorization"] = f"token {token}"
    return headers


def cargar_estructura_github(estructura_respaldo: dict):
    token = _obtener_github_token()
    if not token:
        return estructura_respaldo, None

    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{RUTA_ESTRUCTURA}"
    try:
        r = requests.get(url, headers=_get_headers(), timeout=20)
    except Exception:
        return estructura_respaldo, None

    if r.status_code == 200:
        try:
            data = r.json()
        except Exception:
            return estructura_respaldo, None
        if not isinstance(data, dict):
            return estructura_respaldo, None

        sha = data.get("sha")
        b64_content = data.get("content")
        if b64_content:
            try:
                contenido = base64.b64decode(b64_content).decode("utf-8").strip()
                if contenido:
                    parsed = json.loads(contenido)
                    if isinstance(parsed, dict) and parsed:
                        return parsed, sha
            except Exception:
                pass
        return estructura_respaldo, sha
    return estructura_respaldo, None


def guardar_estructura_github(estructura_dict: dict, sha=None):
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{RUTA_ESTRUCTURA}"
    contenido_b64 = base64.b64encode(
        json.dumps(estructura_dict, indent=4, ensure_ascii=False).encode("utf-8")
    ).decode("utf-8")
    payload = {
        "message": "Actualización de Estructura de Proyectos desde Streamlit",
        "content": contenido_b64,
    }
    if sha:
        payload["sha"] = sha
    return requests.put(url, headers=_get_headers(), json=payload, timeout=25)


def _normalizar_df_carpetas_editor(lista_raw: list, default_vacio: bool = True) -> pd.DataFrame:
    if not isinstance(lista_raw, list):
        lista_raw = []
    if lista_raw:
        df = pd.DataFrame(lista_raw)
    elif default_vacio:
        df = pd.DataFrame([{"nombre": "", "url": "", "longitud_maxima": 10, "cantidad_entregables": None}])
    else:
        df = pd.DataFrame(columns=["nombre", "url", "longitud_maxima", "cantidad_entregables"])

    for col_req, default_val in [
        ("nombre", ""),
        ("url", ""),
        ("longitud_maxima", 10),
        ("cantidad_entregables", None),
    ]:
        if col_req not in df.columns:
            df[col_req] = default_val
    return df[["nombre", "url", "longitud_maxima", "cantidad_entregables"]]


def _extraer_lista_carpetas_de_editor(df_edit: pd.DataFrame) -> list[dict]:
    salida = []
    for _, row in df_edit.iterrows():
        c_nom = str(row.get("nombre", "")).strip()
        c_url = str(row.get("url", "")).strip()
        c_len = row.get("longitud_maxima", 10)
        c_ent = row.get("cantidad_entregables", None)
        if c_nom and c_url and c_nom.lower() != "nan" and c_url.lower() != "nan":
            item_c = {
                "nombre": c_nom,
                "url": c_url,
                "longitud_maxima": int(c_len) if pd.notna(c_len) and int(c_len) > 0 else 10,
            }
            if pd.notna(c_ent) and str(c_ent).strip() != "":
                try:
                    val_ent = int(float(str(c_ent).strip()))
                    if val_ent > 0:
                        item_c["cantidad_entregables"] = val_ent
                except Exception:
                    pass
            salida.append(item_c)
    return salida


def mostrar_editor_estructura(estructura_actual: dict, sha_actual=None):
    st.header("🏗️ Administrar Estructura de Proyectos y Contratos")

    if not _obtener_github_token():
        st.error("Falta configurar `GITHUB_TOKEN` en los Secrets de Streamlit.")
        return

    if not isinstance(estructura_actual, dict):
        estructura_actual = {}

    if "modo_editar_nombres" not in st.session_state:
        st.session_state["modo_editar_nombres"] = False

    # ====================================================================
    # 1. UBICACIÓN EN LA JERARQUÍA
    # ====================================================================
    st.subheader("1. Selecciona o crea la ubicación en la jerarquía")
    c1, c2 = st.columns(2)

    with c1:
        alcances = list(estructura_actual.keys()) + ["➕ Nuevo Tipo de Alcance"]
        alc_sel = st.selectbox("1. Tipo de Alcance:", alcances)
        alcance_final = st.text_input("Nombre del nuevo Alcance:") if alc_sel == "➕ Nuevo Tipo de Alcance" else alc_sel

        subs_dict = estructura_actual.get(alcance_final, {}) if alcance_final in estructura_actual else {}
        if not isinstance(subs_dict, dict):
            subs_dict = {}
        subproyectos = [k for k in subs_dict.keys() if k != "config"] + ["➕ Nuevo Subproyecto"]
        sub_sel = st.selectbox("2. Subproyecto:", subproyectos)
        sub_final = st.text_input("Nombre del nuevo Subproyecto:") if sub_sel == "➕ Nuevo Subproyecto" else sub_sel

    with c2:
        sub_data = subs_dict.get(sub_final, {}) if sub_final in subs_dict else {}
        if not isinstance(sub_data, dict):
            sub_data = {}
        tipos_obra = [k for k in sub_data.keys() if k != "config"] + ["➕ Nuevo Tipo de Obra"]
        obra_sel = st.selectbox("3. Tipo de Obra:", tipos_obra)
        obra_final = st.text_input("Nombre del nuevo Tipo de Obra:") if obra_sel == "➕ Nuevo Tipo de Obra" else obra_sel

        contratos_dict = sub_data.get(obra_final, {}) if obra_final in sub_data else {}
        if not isinstance(contratos_dict, dict):
            contratos_dict = {}
        contratos = list(contratos_dict.keys()) + ["➕ Nuevo Contrato / Componente"]
        cont_sel = st.selectbox("4. Contrato / Componente:", contratos)
        cont_final = st.text_input("Nombre del nuevo Contrato / Componente:") if cont_sel == "➕ Nuevo Contrato / Componente" else cont_sel

    existe_alc = alc_sel != "➕ Nuevo Tipo de Alcance" and alcance_final in estructura_actual
    existe_sub = existe_alc and sub_sel != "➕ Nuevo Subproyecto" and sub_final in subs_dict
    existe_obra = existe_sub and obra_sel != "➕ Nuevo Tipo de Obra" and obra_final in sub_data
    existe_cont = existe_obra and cont_sel != "➕ Nuevo Contrato / Componente" and cont_final in contratos_dict

    if existe_alc:
        btn_e1, btn_e2, _ = st.columns([1.3, 1, 3])
        with btn_e1:
            if st.button("✏️ Editar nombres", width="stretch"):
                st.session_state["modo_editar_nombres"] = True
        with btn_e2:
            if st.session_state["modo_editar_nombres"]:
                if st.button("❌ Cancelar", key="btn_cancelar_top", width="stretch"):
                    st.session_state["modo_editar_nombres"] = False
                    st.rerun()

    if st.session_state["modo_editar_nombres"] and existe_alc:
        st.info("Modifica solo los nombres que deseas renombrar y haz clic en **💾 Guardar nombres**.")
        with st.form("form_renombrar_jerarquia"):
            r1, r2 = st.columns(2)
            with r1:
                nuevo_alc = st.text_input("Nuevo nombre de Alcance:", value=alcance_final)
                nuevo_sub = st.text_input(
                    "Nuevo nombre de Subproyecto:",
                    value=sub_final if existe_sub else "",
                    disabled=not existe_sub,
                )
            with r2:
                nueva_obra = st.text_input(
                    "Nuevo nombre de Tipo de Obra:",
                    value=obra_final if existe_obra else "",
                    disabled=not existe_obra,
                )
                nuevo_cont = st.text_input(
                    "Nuevo nombre de Contrato / Componente:",
                    value=cont_final if existe_cont else "",
                    disabled=not existe_cont,
                )

            fg1, fg2 = st.columns(2)
            with fg1:
                btn_guardar_nom = st.form_submit_button("💾 Guardar nombres", type="primary", width="stretch")
            with fg2:
                btn_cancelar_nom = st.form_submit_button("❌ Cancelar", width="stretch")

            if btn_cancelar_nom:
                st.session_state["modo_editar_nombres"] = False
                st.rerun()

            if btn_guardar_nom:
                error_renombre = None
                alc_curr, sub_curr, obra_curr, cont_curr = alcance_final, sub_final, obra_final, cont_final

                if existe_cont and nuevo_cont.strip() and nuevo_cont.strip() != cont_curr:
                    if nuevo_cont.strip() in estructura_actual[alc_curr][sub_curr][obra_curr]:
                        error_renombre = f"Ya existe un contrato llamado '{nuevo_cont.strip()}'."
                if not error_renombre and existe_obra and nueva_obra.strip() and nueva_obra.strip() != obra_curr:
                    if nueva_obra.strip() in estructura_actual[alc_curr][sub_curr]:
                        error_renombre = f"Ya existe un tipo de obra llamado '{nueva_obra.strip()}'."
                if not error_renombre and existe_sub and nuevo_sub.strip() and nuevo_sub.strip() != sub_curr:
                    if nuevo_sub.strip() in estructura_actual[alc_curr]:
                        error_renombre = f"Ya existe un subproyecto llamado '{nuevo_sub.strip()}'."
                if not error_renombre and nuevo_alc.strip() and nuevo_alc.strip() != alc_curr:
                    if nuevo_alc.strip() in estructura_actual:
                        error_renombre = f"Ya existe un alcance llamado '{nuevo_alc.strip()}'."

                if error_renombre:
                    st.error(f"❌ {error_renombre}")
                else:
                    cambios = False
                    if existe_cont and nuevo_cont.strip() and nuevo_cont.strip() != cont_curr:
                        estructura_actual[alc_curr][sub_curr][obra_curr][nuevo_cont.strip()] = (
                            estructura_actual[alc_curr][sub_curr][obra_curr].pop(cont_curr)
                        )
                        cont_curr = nuevo_cont.strip()
                        cambios = True

                    if existe_obra and nueva_obra.strip() and nueva_obra.strip() != obra_curr:
                        estructura_actual[alc_curr][sub_curr][nueva_obra.strip()] = (
                            estructura_actual[alc_curr][sub_curr].pop(obra_curr)
                        )
                        obra_curr = nueva_obra.strip()
                        cambios = True

                    if existe_sub and nuevo_sub.strip() and nuevo_sub.strip() != sub_curr:
                        estructura_actual[alc_curr][nuevo_sub.strip()] = (
                            estructura_actual[alc_curr].pop(sub_curr)
                        )
                        sub_curr = nuevo_sub.strip()
                        cambios = True

                    if nuevo_alc.strip() and nuevo_alc.strip() != alc_curr:
                        estructura_actual[nuevo_alc.strip()] = estructura_actual.pop(alc_curr)
                        alc_curr = nuevo_alc.strip()
                        cambios = True

                    if cambios:
                        res = guardar_estructura_github(estructura_actual, sha_actual)
                        if res.status_code in [200, 201]:
                            _sincronizar_estructura_en_memoria(estructura_actual)
                            st.session_state["modo_editar_nombres"] = False
                            st.success("✅ Nombres actualizados en GitHub correctamente.")
                            st.rerun()
                        else:
                            st.error(f"Error al guardar en GitHub: {res.text}")
                    else:
                        st.session_state["modo_editar_nombres"] = False
                        st.rerun()

    info_cont = contratos_dict.get(cont_final, {}) if cont_final in contratos_dict else {}
    if not isinstance(info_cont, dict):
        info_cont = {}

    cfg_sub = sub_data.get("config", {
        "campos_personalizados": {
            "6011837": "REV",
            "6011840": "PENDIENTE POR",
            "6011839": "FECHA",
            "6011838": "ESTADO",
        },
        "id_campo_fecha": "6011839",
        "id_campo_pendiente": "6011840",
    })
    if not isinstance(cfg_sub, dict):
        cfg_sub = {}

    st.markdown("---")

    # ====================================================================
    # 2. CONFIGURACIÓN DE CAMPOS PERSONALIZADOS DEL SUBPROYECTO
    # ====================================================================
    st.subheader("2. Campos Personalizados del Subproyecto (Autodesk ACC)")
    st.caption("Edita los IDs y los nombres de columna, o agrega nuevas filas al final de la tabla.")

    campos_dict = cfg_sub.get("campos_personalizados", {})
    if not isinstance(campos_dict, dict):
        campos_dict = {}

    df_campos_init = (
        pd.DataFrame([{"ID_CAMPO": str(k), "NOMBRE_COLUMNA": str(v)} for k, v in campos_dict.items()])
        if campos_dict
        else pd.DataFrame(columns=["ID_CAMPO", "NOMBRE_COLUMNA"])
    )

    df_campos_edit = st.data_editor(
        df_campos_init,
        num_rows="dynamic",
        width="stretch",
        key=f"editor_campos_{sub_final}",
    )

    col_id1, col_id2 = st.columns(2)
    with col_id1:
        id_campo_fecha = st.text_input(
            "ID del campo usado para FECHA (cálculo de días):",
            value=str(cfg_sub.get("id_campo_fecha", "6011839")),
        )
    with col_id2:
        id_campo_pendiente = st.text_input(
            "ID del campo usado para PENDIENTE POR (estados y colores):",
            value=str(cfg_sub.get("id_campo_pendiente", "6011840")),
        )

    st.markdown("---")

    # ====================================================================
    # 3. DATOS GENERALES DEL CONTRATO
    # ====================================================================
    st.subheader("3. Datos Generales del Contrato")

    f1, f2 = st.columns(2)
    with f1:
        nombre_proy = st.text_input("Nombre del Proyecto:", value=str(info_cont.get("nombre_proyecto", "")))
        tipos_c = ["Con Supervisión", "Contrato Directo", "Tripartito"]
        idx_tc = tipos_c.index(info_cont.get("tipo_contrato", "Con Supervisión")) if info_cont.get("tipo_contrato") in tipos_c else 0
        tipo_contrato = st.selectbox("Tipo de Contrato:", tipos_c, index=idx_tc)
        supervisor = st.text_input("Nombre del Supervisor:", value=str(info_cont.get("nombre_supervisor", "")))
    with f2:
        coordinador = st.text_input("Coordinador SHP:", value=str(info_cont.get("coordinador_shp", "")))
        admin_cont = st.text_input("Administrador de Contratos:", value=str(info_cont.get("administrador_contratos", "")))
        ruta_guardado_local = st.text_input(
            "Carpeta local donde se guardarán los reportes (PC):",
            value=str(info_cont.get("ruta_guardado_local", "")),
            placeholder=r"Ej: D:\Reportes_ACC\994440\C610",
        )

    empresa_1, empresa_2 = "", ""
    if tipo_contrato == "Tripartito":
        t1, t2 = st.columns(2)
        with t1:
            empresa_1 = st.text_input("Nombre Empresa 1 (Tripartito):", value=str(info_cont.get("nombre_empresa_1", "")))
        with t2:
            empresa_2 = st.text_input("Nombre Empresa 2 (Tripartito):", value=str(info_cont.get("nombre_empresa_2", "")))

    st.markdown("---")

    # ====================================================================
    # 4. LINKS DE CARPETAS OPERATIVAS (`carpetas_config`)
    # ====================================================================
    st.subheader("4. Links de Carpetas a Buscar (`carpetas_config`)")
    st.caption(
        "El campo **Cant. Entregables** es opcional: si ingresas un número, los documentos faltantes "
        "frente a los encontrados se contabilizarán como **NO RECIBIDOS** (0% de avance)."
    )

    df_carpetas_init = _normalizar_df_carpetas_editor(
        info_cont.get("carpetas_config", []),
        default_vacio=True,
    )
    if df_carpetas_init["nombre"].iloc[0] == "" and not info_cont.get("carpetas_config"):
        df_carpetas_init.at[0, "nombre"] = "Construccion"

    df_carpetas_edit = st.data_editor(
        df_carpetas_init,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "nombre": st.column_config.TextColumn("Nombre Carpeta / Pestaña", required=True),
            "url": st.column_config.TextColumn("URL de Autodesk ACC", width="large", required=True),
            "longitud_maxima": st.column_config.NumberColumn(
                "Longitud Máx.", min_value=1, max_value=250, step=1, default=10
            ),
            "cantidad_entregables": st.column_config.NumberColumn(
                "Cant. Entregables (Opcional)", min_value=1, max_value=100000, step=1, default=None
            ),
        },
        key=f"editor_carpetas_{cont_final}",
    )

    st.markdown("---")

    # ====================================================================
    # 5. CIERRE DOCUMENTAL (`carpetas_cierre`)
    # ====================================================================
    st.subheader("5. CIERRE DOCUMENTAL (`carpetas_cierre`)")
    st.caption(
        "Inserta las carpetas específicas de **Cierre Documental** con su título, URL de Autodesk ACC, "
        "longitud máxima y cantidad de entregables esperada (opcional)."
    )

    df_cierre_init = _normalizar_df_carpetas_editor(
        info_cont.get("carpetas_cierre", []),
        default_vacio=False,
    )

    df_cierre_edit = st.data_editor(
        df_cierre_init,
        num_rows="dynamic",
        width="stretch",
        column_config={
            "nombre": st.column_config.TextColumn("Título / Carpeta Cierre Documental", required=True),
            "url": st.column_config.TextColumn("URL de Autodesk ACC (Cierre)", width="large", required=True),
            "longitud_maxima": st.column_config.NumberColumn(
                "Longitud Máx.", min_value=1, max_value=250, step=1, default=30
            ),
            "cantidad_entregables": st.column_config.NumberColumn(
                "Cant. Entregables (Opcional)", min_value=1, max_value=100000, step=1, default=None
            ),
        },
        key=f"editor_cierre_{cont_final}",
    )

    st.markdown("---")

    # ====================================================================
    # 6. URLS EXCLUIDAS
    # ====================================================================
    st.subheader("6. URLs Excluidas")
    urls_excl_raw = info_cont.get("urls_excluidas", [])
    if not isinstance(urls_excl_raw, list):
        urls_excl_raw = []
    excluidas_txt = st.text_area(
        "Pega las URLs de carpetas a excluir del escaneo (una por línea):",
        value="\n".join(str(u) for u in urls_excl_raw),
        height=90,
    )

    st.markdown("---")

    # ====================================================================
    # 7. BOTONES DE GUARDADO, CANCELAR Y ELIMINACIÓN
    # ====================================================================
    b1, b2, b3 = st.columns([2, 1, 1])
    with b1:
        if st.button("💾 Guardar Configuración en GitHub", type="primary", width="stretch"):
            if not all([alcance_final.strip(), sub_final.strip(), obra_final.strip(), cont_final.strip()]):
                st.warning("Completa los 4 niveles de la jerarquía (Alcance, Subproyecto, Tipo de Obra y Contrato).")
            else:
                nuevos_campos = {}
                for _, row in df_campos_edit.iterrows():
                    k_id = str(row.get("ID_CAMPO", "")).strip()
                    v_nom = str(row.get("NOMBRE_COLUMNA", "")).strip()
                    if k_id and v_nom and k_id.lower() != "nan":
                        nuevos_campos[k_id] = v_nom

                nuevas_carpetas = _extraer_lista_carpetas_de_editor(df_carpetas_edit)
                nuevas_carpetas_cierre = _extraer_lista_carpetas_de_editor(df_cierre_edit)

                datos_contrato = {
                    "nombre_proyecto": nombre_proy.strip(),
                    "tipo_contrato": tipo_contrato,
                    "nombre_supervisor": supervisor.strip(),
                    "coordinador_shp": coordinador.strip(),
                    "administrador_contratos": admin_cont.strip(),
                    "ruta_guardado_local": ruta_guardado_local.strip(),
                    "urls_excluidas": [u.strip() for u in excluidas_txt.splitlines() if u.strip()],
                    "carpetas_config": nuevas_carpetas,
                    "carpetas_cierre": nuevas_carpetas_cierre,
                }
                if tipo_contrato == "Tripartito":
                    datos_contrato["nombre_empresa_1"] = empresa_1.strip()
                    datos_contrato["nombre_empresa_2"] = empresa_2.strip()

                estructura_actual.setdefault(alcance_final.strip(), {})
                estructura_actual[alcance_final.strip()].setdefault(sub_final.strip(), {})
                estructura_actual[alcance_final.strip()][sub_final.strip()]["config"] = {
                    "campos_personalizados": nuevos_campos,
                    "id_campo_fecha": id_campo_fecha.strip(),
                    "id_campo_pendiente": id_campo_pendiente.strip(),
                }
                estructura_actual[alcance_final.strip()][sub_final.strip()].setdefault(obra_final.strip(), {})
                estructura_actual[alcance_final.strip()][sub_final.strip()][obra_final.strip()][cont_final.strip()] = datos_contrato

                res = guardar_estructura_github(estructura_actual, sha_actual)
                if res.status_code in [200, 201]:
                    _sincronizar_estructura_en_memoria(estructura_actual)
                    st.success(
                        f"✅ Contrato '{cont_final.strip()}' guardado en GitHub. "
                        "Usa '🔄 Actualizar Datos desde ACC' si cambiaste longitudes para refrescar Supabase."
                    )
                    st.rerun()
                else:
                    st.error(f"Error al guardar en GitHub: {res.text}")

    with b2:
        if st.button("❌ Cancelar", key="btn_cancelar_bottom", width="stretch"):
            st.session_state["modo_editar_nombres"] = False
            st.rerun()

    with b3:
        if cont_sel != "➕ Nuevo Contrato / Componente" and cont_final in contratos_dict:
            if st.button("🗑️ Eliminar Contrato", width="stretch"):
                del estructura_actual[alcance_final][sub_final][obra_final][cont_final]
                res = guardar_estructura_github(estructura_actual, sha_actual)
                if res.status_code in [200, 201]:
                    _sincronizar_estructura_en_memoria(estructura_actual)
                    st.success(f"Contrato '{cont_final}' eliminado.")
                    st.rerun()
                else:
                    st.error(f"Error al eliminar: {res.text}")


ESTRUCTURA_RESPALDO = {}

try:
    ESTRUCTURA_PROYECTOS, _SHA_INICIAL = cargar_estructura_github(ESTRUCTURA_RESPALDO)
except Exception:
    ESTRUCTURA_PROYECTOS = ESTRUCTURA_RESPALDO
    _SHA_INICIAL = None

if not isinstance(ESTRUCTURA_PROYECTOS, dict):
    ESTRUCTURA_PROYECTOS = {}


_CLAVES_NO_OBRA = {
    "config",
    "nombre",
    "descripcion",
    "ruta_guardado_local",
    "urls_excluidas",
    "carpetas_config",
    "carpetas_cierre",
    "carpetas",
    "campos_personalizados",
    "id_campo_fecha",
    "id_campo_pendiente",
    "tipo_contrato",
    "nombre_proyecto",
    "nombre_supervisor",
    "coordinador_shp",
    "administrador_contratos",
    "nombre_empresa_1",
    "nombre_empresa_2",
}


def obtener_subproyectos(alcance: str):
    if not alcance or alcance not in ESTRUCTURA_PROYECTOS:
        return []
    alc_data = ESTRUCTURA_PROYECTOS.get(alcance, {})
    if not isinstance(alc_data, dict):
        return []
    return [k for k, v in alc_data.items() if k != "config" and isinstance(v, dict)]


def _obtener_tipos_obra_dict(alcance: str, subproyecto: str) -> dict:
    if not alcance or not subproyecto:
        return {}
    sub_data = ESTRUCTURA_PROYECTOS.get(alcance, {}).get(subproyecto, {})
    if not isinstance(sub_data, dict):
        return {}

    for wrapper_key in ("tipos_obra", "tipos_de_obra", "obras"):
        if isinstance(sub_data.get(wrapper_key), dict):
            return {
                k: v for k, v in sub_data[wrapper_key].items()
                if k not in _CLAVES_NO_OBRA and isinstance(v, dict)
            }

    return {
        k: v for k, v in sub_data.items()
        if k not in _CLAVES_NO_OBRA and isinstance(v, dict)
    }


def obtener_tipos_obra(alcance: str, subproyecto: str):
    return list(_obtener_tipos_obra_dict(alcance, subproyecto).keys())


def obtener_contratos(alcance: str, subproyecto: str, tipo_obra: str):
    if not tipo_obra:
        return []
    obra_data = _obtener_tipos_obra_dict(alcance, subproyecto).get(tipo_obra, {})
    if not isinstance(obra_data, dict):
        return []
    if isinstance(obra_data.get("contratos"), dict):
        return [k for k, v in obra_data["contratos"].items() if isinstance(v, dict)]
    return [k for k, v in obra_data.items() if k not in _CLAVES_NO_OBRA and isinstance(v, dict)]


def obtener_info_contrato(alcance: str, subproyecto: str, tipo_obra: str, contrato: str) -> dict:
    if not (alcance and subproyecto and tipo_obra and contrato):
        return {}
    sub_data = ESTRUCTURA_PROYECTOS.get(alcance, {}).get(subproyecto, {})
    cfg_sub = sub_data.get("config", {}) if isinstance(sub_data, dict) else {}
    if not isinstance(cfg_sub, dict):
        cfg_sub = {}

    obra_data = _obtener_tipos_obra_dict(alcance, subproyecto).get(tipo_obra, {})
    contratos_dict = (
        obra_data.get("contratos", {})
        if isinstance(obra_data, dict) and isinstance(obra_data.get("contratos"), dict)
        else obra_data
    )
    raw_info = dict(contratos_dict.get(contrato, {}) or {}) if isinstance(contratos_dict, dict) else {}

    carpetas_norm = []
    for clave_lista, grupo in (("carpetas_config", "OPERATIVA"), ("carpetas_cierre", "CIERRE DOCUMENTAL")):
        lista_raw = raw_info.get(clave_lista) or ([] if clave_lista == "carpetas_cierre" else raw_info.get("carpetas", []))
        if isinstance(lista_raw, list):
            for c in lista_raw:
                if isinstance(c, dict):
                    item_c = dict(c)
                    if "carpeta" not in item_c and "nombre" in item_c:
                        item_c["carpeta"] = item_c["nombre"]
                    if "nombre_pestana" not in item_c and "carpeta" in item_c:
                        item_c["nombre_pestana"] = item_c["carpeta"]
                    item_c["grupo_carpeta"] = grupo
                    try:
                        val_ent = int(float(str(item_c.get("cantidad_entregables", 0) or 0)))
                        item_c["cantidad_entregables"] = val_ent if val_ent > 0 else 0
                    except Exception:
                        item_c["cantidad_entregables"] = 0
                    carpetas_norm.append(item_c)

    raw_info["carpetas"] = carpetas_norm
    raw_info.setdefault("campos_personalizados", cfg_sub.get("campos_personalizados", {}))
    raw_info.setdefault("id_campo_fecha", cfg_sub.get("id_campo_fecha", "6011839"))
    raw_info.setdefault("id_campo_pendiente", cfg_sub.get("id_campo_pendiente", "6011840"))
    raw_info.setdefault("urls_excluidas", [])
    return raw_info
