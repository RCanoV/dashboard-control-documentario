import os
import re
import time
from io import BytesIO

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px

import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Font, PatternFill, Alignment

from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.platypus import Image as RLImage

from modulo_acc import (
    ORDEN_COLUMNAS_DASHBOARD,
    obtener_hora_peru,
    obtener_periodo_actual,
    asegurar_token_acc,
    extraer_project_y_folder_id,
    escanear_recursivo_acc,
    resolver_col_pendiente,
    obtener_mascara_anulados_o_rechazados,
    obtener_mascara_cerrados,
    enriquecer_df_avance_y_dias,
    construir_resumen_avance_revisiones,
)
from modulo_estructura_proyectos import (
    ESTRUCTURA_PROYECTOS,
    obtener_subproyectos,
    obtener_tipos_obra,
    obtener_contratos,
    obtener_info_contrato,
    cargar_estructura_github,
    mostrar_editor_estructura,
)
from modulo_formulario_reportes import mostrar_formulario_reportes

try:
    from modulo_bd import (
        bd_disponible,
        guardar_documentos_bd,
        cargar_documentos_bd,
        listar_cortes_disponibles_bd,
    )
except Exception:
    bd_disponible = lambda: False
    guardar_documentos_bd = lambda *args, **kwargs: 0
    cargar_documentos_bd = lambda *args, **kwargs: pd.DataFrame()
    listar_cortes_disponibles_bd = lambda *args, **kwargs: []

st.set_page_config(
    page_title="Control Documentario SHP - Autodesk ACC",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

RUTA_LOGO = "logoshp.jpeg"


def _leer_secreto_o_env(clave: str, defecto: str = "") -> str:
    try:
        if clave in st.secrets:
            val = str(st.secrets[clave]).strip()
            if val:
                return val
    except Exception:
        pass
    return str(os.environ.get(clave, defecto)).strip()


CLIENT_ID = _leer_secreto_o_env("CLIENT_ID")
CLIENT_SECRET = _leer_secreto_o_env("CLIENT_SECRET")
ADMIN_USER = _leer_secreto_o_env("ADMIN_USER", "rcano")
ADMIN_PASSWORD = _leer_secreto_o_env("ADMIN_PASSWORD", "shp2026")


def normalizar_columnas_mayusculas(df: pd.DataFrame) -> pd.DataFrame:
    if df is None:
        return df
    df_out = df.copy()
    df_out.columns = [str(c).strip().upper() for c in df_out.columns]
    return df_out


def _es_columna_porcentaje(nombre_col: str) -> bool:
    col_u = str(nombre_col).strip().upper()
    return (
        col_u.startswith("AVANCE")
        or "PORCENTAJE" in col_u
        or col_u.endswith("(%)")
    )


def obtener_config_columnas_porcentaje(df: pd.DataFrame) -> dict:
    cfg = {}
    if df is None or df.empty:
        return cfg
    for col in df.columns:
        if _es_columna_porcentaje(col) and pd.api.types.is_numeric_dtype(df[col]):
            cfg[col] = st.column_config.NumberColumn(str(col).upper(), format="%.1f%%")
    return cfg


def preparar_tabla_resumen_con_link_retraso(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Convierte MAYOR RETRASO en hipervínculo para Streamlit usando MAYOR RETRASO_URL."""
    if df is None or df.empty:
        return df, {}
    df_vis = df.copy()
    col_cfg = obtener_config_columnas_porcentaje(df_vis)

    if "MAYOR RETRASO" in df_vis.columns and "MAYOR RETRASO_URL" in df_vis.columns:
        urls = df_vis["MAYOR RETRASO_URL"].fillna("").astype(str).str.strip()
        textos = df_vis["MAYOR RETRASO"].fillna("").astype(str)
        if urls.str.startswith("http").any():
            df_vis["MAYOR RETRASO"] = [
                f"{u}#doc={t}" if u.startswith("http") else t
                for t, u in zip(textos, urls)
            ]
            col_cfg["MAYOR RETRASO"] = st.column_config.LinkColumn(
                "MAYOR RETRASO",
                display_text=r"#doc=(.+)$",
                help="Haz clic para abrir el documento con mayor retraso en Autodesk ACC",
            )
        df_vis = df_vis.drop(columns=["MAYOR RETRASO_URL"])
    elif "MAYOR RETRASO_URL" in df_vis.columns:
        df_vis = df_vis.drop(columns=["MAYOR RETRASO_URL"])

    return df_vis, col_cfg


def formatear_tabla_tabular(df: pd.DataFrame, cols_jerarquia: list[str]) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    cols_validas = [c for c in cols_jerarquia if c in df.columns]
    if not cols_validas:
        return df.copy()

    df_ord = df.sort_values(
        by=cols_validas,
        key=lambda s: s.astype(str).str.upper(),
        kind="stable",
    ).reset_index(drop=True)
    df_vis = df_ord.copy()

    for i, col in enumerate(cols_validas):
        cols_hasta_aqui = cols_validas[: i + 1]
        llave_actual = df_ord[cols_hasta_aqui].astype(str).agg("||".join, axis=1)
        es_repetido = llave_actual.eq(llave_actual.shift(1))
        df_vis.loc[es_repetido, col] = ""

    return df_vis


def construir_tabla_por_apartado_con_subtotales(df_res_carp: pd.DataFrame) -> pd.DataFrame:
    if df_res_carp is None or df_res_carp.empty or "APARTADO" not in df_res_carp.columns:
        return df_res_carp.copy() if df_res_carp is not None else pd.DataFrame()

    orden_apartados = []
    for ap in df_res_carp["APARTADO"].fillna("OPERATIVA").astype(str).str.strip():
        if ap not in orden_apartados:
            orden_apartados.append(ap)

    filas_salida = []
    tot_cer = tot_anu = tot_pen = tot_nrec = tot_total = 0
    suma_fis_global = 0.0
    denom_fis_global = 0

    for ap in orden_apartados:
        sub = df_res_carp[df_res_carp["APARTADO"].fillna("OPERATIVA").astype(str).str.strip() == ap].copy()
        if sub.empty:
            continue

        for idx_r, (_, r) in enumerate(sub.iterrows()):
            fila_dict = r.to_dict()
            if idx_r > 0:
                fila_dict["APARTADO"] = ""
            filas_salida.append(fila_dict)

        c_cer = int(pd.to_numeric(sub["CERRADOS"], errors="coerce").fillna(0).sum())
        c_anu = int(pd.to_numeric(sub["ANULADOS"], errors="coerce").fillna(0).sum())
        c_pen = int(pd.to_numeric(sub["PENDIENTES"], errors="coerce").fillna(0).sum())
        c_nrec = int(pd.to_numeric(sub["NO RECIBIDOS"], errors="coerce").fillna(0).sum()) if "NO RECIBIDOS" in sub.columns else 0
        c_tot = int(pd.to_numeric(sub["TOTAL"], errors="coerce").fillna(0).sum())

        base_doc_ap = c_tot - c_anu
        av_doc_ap = round((c_cer / base_doc_ap * 100), 1) if base_doc_ap > 0 else 0.0

        av_fis_ap = 0.0
        if "AVANCE FÍSICO (%)" in sub.columns:
            pesos_ap = 0.0
            denom_ap = 0
            for _, r_c in sub.iterrows():
                tot_c = int(pd.to_numeric(r_c.get("TOTAL", 0), errors="coerce") or 0)
                anu_c = int(pd.to_numeric(r_c.get("ANULADOS", 0), errors="coerce") or 0)
                val_c = max(0, tot_c - anu_c)
                af_c = float(pd.to_numeric(r_c.get("AVANCE FÍSICO (%)", 0.0), errors="coerce") or 0.0)
                pesos_ap += af_c * val_c
                denom_ap += val_c
            av_fis_ap = round(pesos_ap / denom_ap, 1) if denom_ap > 0 else 0.0
            suma_fis_global += pesos_ap
            denom_fis_global += denom_ap

        filas_salida.append({
            "CARPETA": f"SUBTOTAL — {ap}",
            "APARTADO": ap,
            "CERRADOS": c_cer,
            "ANULADOS": c_anu,
            "PENDIENTES": c_pen,
            "NO RECIBIDOS": c_nrec,
            "TOTAL": c_tot,
            "AVANCE DOC. (%)": av_doc_ap,
            "AVANCE FÍSICO (%)": av_fis_ap,
            "MAYOR RETRASO": f"Av. Doc: {av_doc_ap:.1f}% | Av. Fís: {av_fis_ap:.1f}%",
            "MAYOR RETRASO_URL": "",
        })

        tot_cer += c_cer
        tot_anu += c_anu
        tot_pen += c_pen
        tot_nrec += c_nrec
        tot_total += c_tot

    if len(orden_apartados) >= 1 and filas_salida:
        base_doc_tot = tot_total - tot_anu
        av_doc_tot = round((tot_cer / base_doc_tot * 100), 1) if base_doc_tot > 0 else 0.0
        av_fis_tot = round(suma_fis_global / denom_fis_global, 1) if denom_fis_global > 0 else 0.0

        filas_salida.append({
            "CARPETA": "TOTAL GENERAL",
            "APARTADO": "",
            "CERRADOS": tot_cer,
            "ANULADOS": tot_anu,
            "PENDIENTES": tot_pen,
            "NO RECIBIDOS": tot_nrec,
            "TOTAL": tot_total,
            "AVANCE DOC. (%)": av_doc_tot,
            "AVANCE FÍSICO (%)": av_fis_tot,
            "MAYOR RETRASO": f"Av. Doc: {av_doc_tot:.1f}% | Av. Fís: {av_fis_tot:.1f}%",
            "MAYOR RETRASO_URL": "",
        })

    return pd.DataFrame(filas_salida)


def _estilo_filas_subtotales_y_estado(df: pd.DataFrame, col_pendiente: str = None):
    if df is None or df.empty:
        return df
    col_pen_real = resolver_col_pendiente(df, col_pendiente)
    col_etiqueta = "CARPETA" if "CARPETA" in df.columns else ("ESTADO" if "ESTADO" in df.columns else None)

    def _aplicar_estilo_fila(row):
        etiqueta = str(row.get(col_etiqueta, "")).strip().upper() if col_etiqueta else ""
        if etiqueta == "TOTAL GENERAL":
            return ["background-color: #1A365D; color: #FFFFFF; font-weight: 700;" for _ in row]
        if etiqueta.startswith("SUBTOTAL"):
            return ["background-color: #E2E8F0; color: #1A365D; font-weight: 700;" for _ in row]

        # Estilos dinámicos para la tabla agrupada por PENDIENTE POR -> ESTADO
        if col_etiqueta == "ESTADO":
            if etiqueta.startswith("•"):
                return ["background-color: #FFFFFF; color: #334155; font-weight: 400;" for _ in row]
            bg, fg = obtener_colores_estado(etiqueta)
            return [f"background-color: {bg}; color: {fg}; font-weight: 700;" for _ in row]

        if col_pen_real and col_pen_real in row.index:
            bg, fg = obtener_colores_estado(row[col_pen_real])
            return [f"background-color: {bg}; color: {fg}; font-weight: 500;" for _ in row]
        return ["" for _ in row]

    return df.style.apply(_aplicar_estilo_fila, axis=1)


def listar_carpetas_de_estructura(estructura: dict) -> list[dict]:
    items = []
    if not isinstance(estructura, dict):
        return items

    for alcance, subs in estructura.items():
        if not isinstance(subs, dict):
            continue
        for sub_nom, info_sub in subs.items():
            if sub_nom == "config" or not isinstance(info_sub, dict):
                continue
            cfg_sub = info_sub.get("config", {}) if isinstance(info_sub.get("config"), dict) else {}
            obras_dict = (
                info_sub.get("tipos_obra")
                if isinstance(info_sub.get("tipos_obra"), dict)
                else {k: v for k, v in info_sub.items() if k != "config" and isinstance(v, dict)}
            )
            for tipo_obra, contratos_dict in obras_dict.items():
                if not isinstance(contratos_dict, dict):
                    continue
                for cont_nom, info_cont in contratos_dict.items():
                    if not isinstance(info_cont, dict):
                        continue
                    for clave_lista, grupo in (("carpetas_config", "OPERATIVA"), ("carpetas_cierre", "CIERRE DOCUMENTAL")):
                        carpetas_raw = info_cont.get(clave_lista) or ([] if clave_lista == "carpetas_cierre" else info_cont.get("carpetas", []))
                        for c in carpetas_raw:
                            if not isinstance(c, dict):
                                continue
                            carp_nom = str(c.get("carpeta") or c.get("nombre") or "Carpeta").strip()
                            url_c = str(c.get("url", "")).strip()
                            len_max = int(c.get("longitud_maxima", 10) or 10)
                            try:
                                cant_ent = int(float(str(c.get("cantidad_entregables", 0) or 0)))
                                cant_ent = cant_ent if cant_ent > 0 else 0
                            except Exception:
                                cant_ent = 0
                            items.append({
                                "etiqueta": f"{sub_nom} | {cont_nom} | {carp_nom}",
                                "alcance": alcance,
                                "subproyecto": sub_nom,
                                "tipo_obra": tipo_obra,
                                "contrato": cont_nom,
                                "carpeta": carp_nom,
                                "grupo_carpeta": grupo,
                                "url": url_c,
                                "longitud_maxima": len_max,
                                "cantidad_entregables": cant_ent,
                                "urls_excluidas": info_cont.get("urls_excluidas", []),
                                "config_sub": {
                                    "campos_personalizados": info_cont.get("campos_personalizados") or cfg_sub.get("campos_personalizados", {}),
                                    "id_campo_fecha": info_cont.get("id_campo_fecha") or cfg_sub.get("id_campo_fecha", "6011839"),
                                    "id_campo_pendiente": info_cont.get("id_campo_pendiente") or cfg_sub.get("id_campo_pendiente", "6011840"),
                                },
                            })
    return items


def obtener_opciones_cascada_consolidado(
    estructura: dict,
    alcances_sel: list[str],
    subs_sel: list[str],
    tipos_sel: list[str],
):
    subs_disp, tipos_disp, contratos_disp = [], [], []
    if not isinstance(estructura, dict):
        return subs_disp, tipos_disp, contratos_disp

    for alc in alcances_sel:
        subs_dict = estructura.get(alc, {})
        if not isinstance(subs_dict, dict):
            continue
        for s_nom, s_info in subs_dict.items():
            if s_nom == "config" or not isinstance(s_info, dict):
                continue
            if s_nom not in subs_disp:
                subs_disp.append(s_nom)
            if subs_sel and s_nom not in subs_sel:
                continue

            obras_dict = (
                s_info.get("tipos_obra")
                if isinstance(s_info.get("tipos_obra"), dict)
                else {k: v for k, v in s_info.items() if k != "config" and isinstance(v, dict)}
            )
            for t_obra, c_dict in obras_dict.items():
                if not isinstance(c_dict, dict):
                    continue
                if t_obra not in tipos_disp:
                    tipos_disp.append(t_obra)
                if tipos_sel and t_obra not in tipos_sel:
                    continue

                for c_nom, c_info in c_dict.items():
                    if isinstance(c_info, dict) and c_nom not in contratos_disp:
                        contratos_disp.append(c_nom)

    return subs_disp, tipos_disp, contratos_disp


def recolectar_contratos_multiseleccion(
    estructura: dict,
    alcances_sel: list[str],
    subs_sel: list[str],
    tipos_sel: list[str],
    contratos_sel: list[str],
) -> list[dict]:
    contratos_out = []
    if not isinstance(estructura, dict):
        return contratos_out

    for alc in alcances_sel:
        subs_dict = estructura.get(alc, {})
        if not isinstance(subs_dict, dict):
            continue
        for s_nom, s_info in subs_dict.items():
            if s_nom == "config" or not isinstance(s_info, dict):
                continue
            if s_nom not in subs_sel:
                continue

            cfg_sub = s_info.get("config", {}) if isinstance(s_info.get("config"), dict) else {}
            obras_dict = (
                s_info.get("tipos_obra")
                if isinstance(s_info.get("tipos_obra"), dict)
                else {k: v for k, v in s_info.items() if k != "config" and isinstance(v, dict)}
            )

            for t_obra, c_dict in obras_dict.items():
                if not isinstance(c_dict, dict) or t_obra not in tipos_sel:
                    continue

                for c_nom, c_info in c_dict.items():
                    if not isinstance(c_info, dict) or c_nom not in contratos_sel:
                        continue

                    c_ctx = obtener_info_contrato(alc, s_nom, t_obra, c_nom)
                    if not c_ctx.get("campos_personalizados") and cfg_sub.get("campos_personalizados"):
                        c_ctx["campos_personalizados"] = cfg_sub.get("campos_personalizados", {})
                    c_ctx["_alcance"] = alc
                    c_ctx["_subproyecto"] = s_nom
                    c_ctx["_tipo_obra"] = t_obra
                    c_ctx["_contrato"] = c_nom
                    contratos_out.append(c_ctx)

    return contratos_out


def _normalizar_df_carpeta(
    datos_carpeta: list,
    campos_personalizados: dict,
    id_campo_fecha: str,
    id_campo_pendiente: str,
    col_pendiente: str,
    orden_columnas_deseado: list,
    alcance: str,
    subproyecto: str,
    tipo_obra: str,
    contrato: str,
    carpeta: str,
    grupo_carpeta: str = "OPERATIVA",
):
    if not datos_carpeta:
        cols_vacias = [str(c).upper() for c in orden_columnas_deseado if c] or list(ORDEN_COLUMNAS_DASHBOARD)
        vacio = pd.DataFrame(columns=cols_vacias)
        return vacio, vacio

    fecha_hoy_ts = pd.Timestamp(obtener_hora_peru().date())
    df_completo = pd.DataFrame(datos_carpeta)

    if "ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION" not in df_completo.columns:
        df_completo["ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION"] = ""
    if "URL_DOC" not in df_completo.columns:
        df_completo["URL_DOC"] = ""

    for campo_id in (campos_personalizados or {}).keys():
        col_c = f"CAMPO_CUSTOM_{campo_id}"
        if col_c not in df_completo.columns:
            df_completo[col_c] = pd.NaT if str(campo_id) == str(id_campo_fecha) else ""

    col_fecha_raw = f"CAMPO_CUSTOM_{id_campo_fecha}"
    if col_fecha_raw in df_completo.columns:
        fechas_conv = pd.to_datetime(df_completo[col_fecha_raw], errors="coerce")
        if fechas_conv.dt.tz is not None:
            fechas_conv = fechas_conv.dt.tz_localize(None)
        df_completo["DIAS"] = (fecha_hoy_ts - fechas_conv).dt.days
        df_completo[col_fecha_raw] = fechas_conv.dt.strftime("%d/%m/%Y").fillna("")
    else:
        df_completo["DIAS"] = 0

    renombres = {
        "NOMBRE_DEL_ARCHIVO": "CODIGO",
        "ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION": "DESCRIPCION",
    }
    for cid, nombre_col in (campos_personalizados or {}).items():
        renombres[f"CAMPO_CUSTOM_{cid}"] = str(nombre_col).strip().upper()

    df_todo = df_completo.rename(columns=renombres)
    df_todo = normalizar_columnas_mayusculas(df_todo)
    df_todo = enriquecer_df_avance_y_dias(df_todo, col_pendiente)

    df_todo["ALCANCE"] = alcance
    df_todo["SUBPROYECTO"] = subproyecto
    df_todo["TIPO_OBRA"] = tipo_obra
    df_todo["CONTRATO"] = contrato
    df_todo["CARPETA"] = carpeta
    df_todo["GRUPO_CARPETA"] = grupo_carpeta
    df_todo["APARTADO"] = grupo_carpeta

    orden_u = [str(c).strip().upper() for c in (orden_columnas_deseado or ORDEN_COLUMNAS_DASHBOARD)]
    cols_vista = [c for c in orden_u if c in df_todo.columns]
    if not cols_vista:
        cols_vista = [c for c in ORDEN_COLUMNAS_DASHBOARD if c in df_todo.columns]

    df_vista = df_todo[cols_vista].copy()
    return df_vista, df_todo


def _procesar_carpeta_config(
    config_carpeta: dict,
    ids_excluidos: set,
    campos_personalizados: dict,
    id_campo_fecha: str,
    id_campo_pendiente: str,
    col_pendiente: str,
    orden_columnas_deseado: list,
    periodo_corte: str = "",
    forzar_api: bool = False,
):
    nombre_pestana = str(
        config_carpeta.get("nombre_pestana")
        or config_carpeta.get("carpeta")
        or config_carpeta.get("nombre")
        or "Carpeta"
    ).strip()
    alcance = str(config_carpeta.get("_alcance", "")).strip()
    subproyecto = str(config_carpeta.get("_subproyecto", "")).strip()
    tipo_obra = str(config_carpeta.get("_tipo_obra", "")).strip()
    contrato = str(config_carpeta.get("_contrato", "")).strip()
    grupo_carpeta = str(config_carpeta.get("grupo_carpeta", "OPERATIVA")).strip()
    corte = periodo_corte or obtener_periodo_actual()
    diagnostico = ""

    if not forzar_api and bd_disponible() and contrato:
        try:
            df_bd = cargar_documentos_bd(
                periodo_corte=corte,
                contrato=contrato,
                carpeta=nombre_pestana,
                incluir_extra=True,
            )
            if df_bd is not None and not df_bd.empty:
                df_todo_bd = normalizar_columnas_mayusculas(df_bd)
                df_todo_bd = enriquecer_df_avance_y_dias(df_todo_bd, col_pendiente)
                df_todo_bd["GRUPO_CARPETA"] = grupo_carpeta
                df_todo_bd["APARTADO"] = grupo_carpeta
                orden_u = [str(c).strip().upper() for c in (orden_columnas_deseado or ORDEN_COLUMNAS_DASHBOARD)]
                cols_vista = [c for c in orden_u if c in df_todo_bd.columns]
                if not cols_vista:
                    cols_vista = [c for c in ORDEN_COLUMNAS_DASHBOARD if c in df_todo_bd.columns]
                df_vista_bd = df_todo_bd[cols_vista].copy()
                return nombre_pestana, df_vista_bd, df_todo_bd, f"🟢 Cargado desde Supabase ({len(df_todo_bd)} docs)"
        except Exception as e_bd:
            diagnostico = f"⚠️ Error leyendo BD: {e_bd}"

    url_carp = str(config_carpeta.get("url", "")).strip()
    project_id, fid = extraer_project_y_folder_id(url_carp)
    token = asegurar_token_acc(CLIENT_ID, CLIENT_SECRET)

    if not token:
        diagnostico = "⚠️ Falta configurar CLIENT_ID o CLIENT_SECRET válidos."
    elif not project_id or not fid:
        diagnostico = f"⚠️ URL inválida en '{nombre_pestana}'."

    datos_carpeta = []
    if token and project_id and fid:
        escanear_recursivo_acc(
            client_id=CLIENT_ID,
            client_secret=CLIENT_SECRET,
            project_id=project_id,
            folder_id=fid,
            lista_datos=datos_carpeta,
            longitud_maxima=int(config_carpeta.get("longitud_maxima", 10)),
            ids_excluidos=ids_excluidos,
            campos_personalizados=campos_personalizados or {},
            ruta_actual=nombre_pestana,
        )
        if not datos_carpeta:
            diagnostico = (
                "ℹ️ Sin documentos en ACC (contabilizado como NO RECIBIDO = 1 en Cierre Documental)."
                if grupo_carpeta == "CIERRE DOCUMENTAL"
                else f"ℹ️ Sin archivos PDF en '{nombre_pestana}'."
            )
        else:
            diagnostico = f"☁️ Consultado en vivo desde Autodesk ACC ({len(datos_carpeta)} PDFs)"

    df_vista, df_todo = _normalizar_df_carpeta(
        datos_carpeta=datos_carpeta,
        campos_personalizados=campos_personalizados or {},
        id_campo_fecha=id_campo_fecha,
        id_campo_pendiente=id_campo_pendiente,
        col_pendiente=col_pendiente,
        orden_columnas_deseado=orden_columnas_deseado,
        alcance=alcance,
        subproyecto=subproyecto,
        tipo_obra=tipo_obra,
        contrato=contrato,
        carpeta=nombre_pestana,
        grupo_carpeta=grupo_carpeta,
    )

    if bd_disponible():
        try:
            guardar_documentos_bd(
                df_todo=df_todo,
                periodo_corte=corte,
                alcance=alcance,
                subproyecto=subproyecto,
                tipo_obra=tipo_obra,
                contrato=contrato,
                carpeta=nombre_pestana,
                reemplazar_carpeta=forzar_api,
            )
        except Exception:
            pass

    return nombre_pestana, df_vista, df_todo, diagnostico


def _congelar_estructura(obj):
    if isinstance(obj, dict):
        return tuple(sorted((k, _congelar_estructura(v)) for k, v in obj.items()))
    if isinstance(obj, list):
        return tuple(_congelar_estructura(x) for x in obj)
    return obj


def _descongelar_estructura(obj):
    if isinstance(obj, tuple):
        if all(isinstance(x, tuple) and len(x) == 2 and isinstance(x[0], str) for x in obj):
            return {k: _descongelar_estructura(v) for k, v in obj}
        return [_descongelar_estructura(x) for x in obj]
    return obj


@st.cache_data(show_spinner=False, ttl=14400, max_entries=60)
def extraer_datos_contrato_completo(
    contrato_key: str,
    info_contrato_tuple: tuple,
    periodo_corte: str,
    version_cache: int = 0,
):
    info_contrato = _descongelar_estructura(info_contrato_tuple)
    if not isinstance(info_contrato, dict):
        info_contrato = {}

    alcance_ctx = str(info_contrato.get("_alcance", "")).strip()
    subproyecto_ctx = str(info_contrato.get("_subproyecto", "")).strip()
    tipo_obra_ctx = str(info_contrato.get("_tipo_obra", "")).strip()
    contrato_ctx = str(info_contrato.get("_contrato") or contrato_key).strip()

    urls_excl = info_contrato.get("urls_excluidas", [])
    if not isinstance(urls_excl, list):
        urls_excl = []
    ids_excluidos = {extraer_project_y_folder_id(u)[1] for u in urls_excl if u}

    campos_personalizados = info_contrato.get("campos_personalizados") or {}
    if not isinstance(campos_personalizados, dict):
        campos_personalizados = {}

    id_campo_fecha = str(info_contrato.get("id_campo_fecha", ""))
    id_campo_pendiente = str(info_contrato.get("id_campo_pendiente", ""))
    col_pendiente = str(campos_personalizados.get(id_campo_pendiente, "PENDIENTE POR")).strip().upper()

    orden_cols = info_contrato.get("columnas_visibles")
    if not isinstance(orden_cols, list) or not orden_cols:
        orden_cols = ORDEN_COLUMNAS_DASHBOARD

    carpetas_cfg = info_contrato.get("carpetas") or []
    if not isinstance(carpetas_cfg, list):
        carpetas_cfg = []

    resultados_vista = {}
    resultados_todo = {}
    diagnosticos = {}
    grupos_carpetas = {}
    entregables_carpetas = {}

    for cfg_c in carpetas_cfg:
        if not isinstance(cfg_c, dict):
            continue
        cfg_c_enriquecida = dict(cfg_c)
        if "carpeta" not in cfg_c_enriquecida and "nombre" in cfg_c_enriquecida:
            cfg_c_enriquecida["carpeta"] = cfg_c_enriquecida["nombre"]
        cfg_c_enriquecida["_alcance"] = alcance_ctx
        cfg_c_enriquecida["_subproyecto"] = subproyecto_ctx
        cfg_c_enriquecida["_tipo_obra"] = tipo_obra_ctx
        cfg_c_enriquecida["_contrato"] = contrato_ctx

        pest, df_p, df_t, diag = _procesar_carpeta_config(
            config_carpeta=cfg_c_enriquecida,
            ids_excluidos=ids_excluidos,
            campos_personalizados=campos_personalizados,
            id_campo_fecha=id_campo_fecha,
            id_campo_pendiente=id_campo_pendiente,
            col_pendiente=col_pendiente,
            orden_columnas_deseado=orden_cols,
            periodo_corte=periodo_corte,
            forzar_api=(version_cache > 0),
        )
        resultados_vista[pest] = df_p
        resultados_todo[pest] = df_t
        diagnosticos[pest] = diag
        grupo_p = cfg_c_enriquecida.get("grupo_carpeta", "OPERATIVA")
        grupos_carpetas[pest] = grupo_p
        try:
            cant_e = int(float(str(cfg_c_enriquecida.get("cantidad_entregables", 0) or 0)))
            cant_e = cant_e if cant_e > 0 else 0
        except Exception:
            cant_e = 0

        if grupo_p == "CIERRE DOCUMENTAL" and cant_e == 0 and (df_t is None or df_t.empty):
            cant_e = 1

        entregables_carpetas[pest] = cant_e

    return {
        "datos": resultados_vista,
        "datos_completos": resultados_todo,
        "col_pendiente": col_pendiente,
        "diagnosticos": diagnosticos,
        "grupos_carpetas": grupos_carpetas,
        "entregables_carpetas": entregables_carpetas,
    }


def ejecutar_actualizacion_contrato_actual(info_contrato_ctx: dict, periodo_corte: str):
    carpetas = info_contrato_ctx.get("carpetas") or []
    if not carpetas:
        st.warning("Este contrato no tiene carpetas configuradas.")
        return

    total = len(carpetas)
    contrato_nom = info_contrato_ctx.get("_contrato", "")
    barra = st.progress(0, text=f"Sincronizando {contrato_nom}...")
    estado_txt = st.empty()

    campos_pers = info_contrato_ctx.get("campos_personalizados") or {}
    id_fecha = str(info_contrato_ctx.get("id_campo_fecha", "6011839"))
    id_pend = str(info_contrato_ctx.get("id_campo_pendiente", "6011840"))
    col_pen = str(campos_pers.get(id_pend, "PENDIENTE POR")).strip().upper()
    ids_excl = {extraer_project_y_folder_id(u)[1] for u in info_contrato_ctx.get("urls_excluidas", []) if u}

    for idx, c in enumerate(carpetas, start=1):
        nom_c = str(c.get("carpeta") or c.get("nombre") or "Carpeta").strip()
        estado_txt.info(f"🔄 ({idx}/{total}) Escaneando **{contrato_nom}** → `{nom_c}`...")
        cfg_c = dict(c)
        cfg_c["carpeta"] = nom_c
        cfg_c["nombre_pestana"] = nom_c
        cfg_c["_alcance"] = info_contrato_ctx.get("_alcance", "")
        cfg_c["_subproyecto"] = info_contrato_ctx.get("_subproyecto", "")
        cfg_c["_tipo_obra"] = info_contrato_ctx.get("_tipo_obra", "")
        cfg_c["_contrato"] = contrato_nom

        _, _, df_t, _ = _procesar_carpeta_config(
            config_carpeta=cfg_c,
            ids_excluidos=ids_excl,
            campos_personalizados=campos_pers,
            id_campo_fecha=id_fecha,
            id_campo_pendiente=id_pend,
            col_pendiente=col_pen,
            orden_columnas_deseado=ORDEN_COLUMNAS_DASHBOARD,
            periodo_corte=periodo_corte,
            forzar_api=True,
        )
        barra.progress(idx / total, text=f"{idx}/{total} carpetas actualizadas ({len(df_t)} docs en {nom_c})")

    st.cache_data.clear()
    st.session_state.ultima_actualizacion = obtener_hora_peru().strftime("%d/%m/%Y %H:%M")
    estado_txt.success(f"✅ Contrato **{contrato_nom}** actualizado en Supabase.")
    time.sleep(1.0)
    st.rerun()


def construir_resumen_carpeta(
    df_full: pd.DataFrame,
    col_pendiente: str,
    cantidad_entregables: int = 0,
    es_cierre_documental: bool = False,
) -> dict:
    cant_esp = max(0, int(cantidad_entregables or 0))
    encontrados = len(df_full) if df_full is not None else 0

    if encontrados == 0 and cant_esp == 0 and es_cierre_documental:
        cant_esp = 1

    if encontrados == 0 and cant_esp == 0:
        return {
            "CERRADOS": 0,
            "ANULADOS": 0,
            "PENDIENTES": 0,
            "NO RECIBIDOS": 0,
            "TOTAL": 0,
            "AVANCE DOC. (%)": 0.0,
            "AVANCE FÍSICO (%)": 0.0,
            "MAYOR RETRASO": "Sin datos",
            "MAYOR RETRASO_URL": "",
        }

    if encontrados > 0:
        df_calc = enriquecer_df_avance_y_dias(df_full, col_pendiente)
        mask_anulados = obtener_mascara_anulados_o_rechazados(df_calc, col_pendiente)
        anulados = int(mask_anulados.sum())

        mask_cerrados_puros = obtener_mascara_cerrados(df_calc, col_pendiente) & (~mask_anulados)
        cerrados = int(mask_cerrados_puros.sum())
        pendientes = max(0, encontrados - cerrados - anulados)
        av_validos = pd.to_numeric(df_calc["AVANCE_FISICO"], errors="coerce").dropna()
    else:
        df_calc = pd.DataFrame()
        mask_anulados = pd.Series(dtype=bool)
        mask_cerrados_puros = pd.Series(dtype=bool)
        anulados = 0
        cerrados = 0
        pendientes = 0
        av_validos = pd.Series(dtype=float)

    validos_recibidos = cerrados + pendientes
    no_recibidos = max(0, cant_esp - validos_recibidos) if cant_esp > 0 else 0
    total = cerrados + anulados + pendientes + no_recibidos

    base_valida_doc = total - anulados
    avance_doc = round((cerrados / base_valida_doc * 100), 1) if base_valida_doc > 0 else 0.0

    denom_fisico = len(av_validos) + no_recibidos
    avance_fisico = round(float(av_validos.sum()) / denom_fisico, 1) if denom_fisico > 0 else 0.0

    col_pen_real = resolver_col_pendiente(df_calc, col_pendiente) if not df_calc.empty else None
    mayor_retraso = "Sin recibidos" if (encontrados == 0 and no_recibidos > 0) else "Sin pendientes"
    mayor_retraso_url = ""

    if not df_calc.empty:
        df_abiertos = df_calc[~(mask_cerrados_puros | mask_anulados)].copy()
        if not df_abiertos.empty and "DIAS" in df_abiertos.columns:
            df_abiertos["DIAS_NUM"] = pd.to_numeric(df_abiertos["DIAS"], errors="coerce").fillna(0)
            if df_abiertos["DIAS_NUM"].max() > 0:
                idx_max = df_abiertos["DIAS_NUM"].idxmax()
                cod = str(df_abiertos.loc[idx_max, "CODIGO"]) if "CODIGO" in df_abiertos.columns else "Doc"
                d_max = int(df_abiertos.loc[idx_max, "DIAS_NUM"])
                resp = str(df_abiertos.loc[idx_max, col_pen_real]).strip() if col_pen_real else "Sin Asignar"
                mayor_retraso = f"{cod} ({d_max} d) [{resp}]"
                if "URL_DOC" in df_abiertos.columns:
                    raw_url = str(df_abiertos.loc[idx_max, "URL_DOC"] or "").strip()
                    if raw_url.startswith("http"):
                        mayor_retraso_url = raw_url
            else:
                mayor_retraso = "Sin retrasos"

    return {
        "CERRADOS": cerrados,
        "ANULADOS": anulados,
        "PENDIENTES": pendientes,
        "NO RECIBIDOS": no_recibidos,
        "TOTAL": total,
        "AVANCE DOC. (%)": avance_doc,
        "AVANCE FÍSICO (%)": avance_fisico,
        "MAYOR RETRASO": mayor_retraso,
        "MAYOR RETRASO_URL": mayor_retraso_url,
    }


def construir_tabla_resumen_por_estado(
    df_full: pd.DataFrame,
    incluir_total: bool = True,
    no_recibidos_extra: int = 0,
    apartados_por_carpeta: dict | None = None,
    col_pendiente: str = "PENDIENTE POR",
) -> pd.DataFrame:
    n_norec = max(0, int(no_recibidos_extra or 0))
    ap_map = apartados_por_carpeta or {}

    if (df_full is None or df_full.empty or "ESTADO" not in df_full.columns) and n_norec == 0:
        return pd.DataFrame(columns=["APARTADO", "ESTADO", "CANTIDAD", "PORCENTAJE (%)"])

    df_src = df_full.copy() if (df_full is not None and not df_full.empty) else pd.DataFrame(columns=["ESTADO"])
    if "ESTADO" not in df_src.columns:
        df_src["ESTADO"] = "Sin Estado"
    df_src["ESTADO"] = (
        df_src["ESTADO"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.upper()
        .replace({"": "SIN ESTADO", "NAN": "SIN ESTADO", "NONE": "SIN ESTADO"})
    )

    col_pen_real = resolver_col_pendiente(df_src, col_pendiente)
    if col_pen_real:
        s_pen = (
            df_src[col_pen_real]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.upper()
            .replace({"": "SIN ASIGNAR", "NAN": "SIN ASIGNAR", "NONE": "SIN ASIGNAR"})
        )
        mask_anu = obtener_mascara_anulados_o_rechazados(df_src, col_pendiente)
        df_src["_RESP_NORM"] = s_pen.mask(mask_anu, "ANULADO")
    else:
        df_src["_RESP_NORM"] = "SIN ASIGNAR"

    if "APARTADO" not in df_src.columns:
        if "CARPETA" in df_src.columns:
            df_src["APARTADO"] = df_src["CARPETA"].map(lambda c: ap_map.get(c, "OPERATIVA"))
        else:
            df_src["APARTADO"] = "OPERATIVA"
    df_src["APARTADO"] = (
        df_src["APARTADO"]
        .fillna("OPERATIVA")
        .astype(str)
        .str.strip()
        .replace({"": "OPERATIVA", "nan": "OPERATIVA", "None": "OPERATIVA"})
    )

    apartados_lista = list(df_src["APARTADO"].unique())
    if n_norec > 0 and "CIERRE DOCUMENTAL" not in apartados_lista:
        apartados_lista.append("CIERRE DOCUMENTAL")

    total_global_real = int(len(df_src)) + n_norec
    roles_fin = ["CERRADO", "ANULADO", "NO RECIBIDOS"]
    filas_salida = []

    for ap in apartados_lista:
        sub_ap = df_src[df_src["APARTADO"] == ap].copy()
        nr_ap = n_norec if (ap == "CIERRE DOCUMENTAL" or len(apartados_lista) == 1) else 0

        if nr_ap > 0:
            df_nr = pd.DataFrame([
                {"APARTADO": ap, "ESTADO": "NO RECIBIDOS", "_RESP_NORM": "NO RECIBIDOS"}
            ] * nr_ap)
            sub_ap = pd.concat([sub_ap, df_nr], ignore_index=True)

        tot_ap = int(len(sub_ap))
        if tot_ap == 0:
            continue

        resp_unicos = list(sub_ap["_RESP_NORM"].unique())
        resp_abiertos = sorted([r for r in resp_unicos if r not in roles_fin])
        resp_cierre = [r for r in roles_fin if r in resp_unicos]
        orden_resps = resp_abiertos + resp_cierre

        filas_ap = []
        for resp in orden_resps:
            sub_resp = sub_ap[sub_ap["_RESP_NORM"] == resp]
            cnt_resp = int(len(sub_resp))
            filas_ap.append((resp, cnt_resp))

            vc_est = sub_resp["ESTADO"].value_counts().to_dict()
            # Evita repetir sub-fila cuando el único estado se llama igual que el grupo
            if not (len(vc_est) == 1 and next(iter(vc_est.keys())) == resp):
                for est_nom, cnt_e in sorted(vc_est.items(), key=lambda x: -x[1]):
                    filas_ap.append((f"• {est_nom}", int(cnt_e)))

        for idx_e, (etiqueta_e, cnt_int) in enumerate(filas_ap):
            filas_salida.append({
                "APARTADO": ap if idx_e == 0 else "",
                "ESTADO": etiqueta_e,
                "CANTIDAD": cnt_int,
                "PORCENTAJE (%)": round(cnt_int / max(1, total_global_real) * 100, 1),
            })

        filas_salida.append({
            "APARTADO": ap,
            "ESTADO": f"SUBTOTAL — {ap}",
            "CANTIDAD": tot_ap,
            "PORCENTAJE (%)": round(tot_ap / max(1, total_global_real) * 100, 1),
        })

    if incluir_total and filas_salida:
        filas_salida.append({
            "APARTADO": "",
            "ESTADO": "TOTAL GENERAL",
            "CANTIDAD": total_global_real,
            "PORCENTAJE (%)": 100.0,
        })

    return pd.DataFrame(filas_salida)


def construir_tabla_resumen_pendiente_por_carpeta(
    df_full: pd.DataFrame,
    col_pendiente: str = "PENDIENTE POR",
    no_recibidos_extra: int = 0,
    entregables_por_carpeta: dict | None = None,
    apartados_por_carpeta: dict | None = None,
) -> pd.DataFrame:
    ent_map = entregables_por_carpeta or {}
    ap_map = apartados_por_carpeta or {}
    n_norec = max(0, int(no_recibidos_extra or 0))

    if (df_full is None or df_full.empty) and not ent_map and n_norec == 0:
        return pd.DataFrame(columns=["APARTADO", "CARPETA", "TOTAL"])

    df_src = pd.DataFrame()
    col_pen_real = None
    if df_full is not None and not df_full.empty:
        df_src = df_full.copy()
        col_pen_real = resolver_col_pendiente(df_src, col_pendiente)
        if "CARPETA" not in df_src.columns:
            df_src["CARPETA"] = "General"
        df_src["CARPETA"] = (
            df_src["CARPETA"]
            .fillna("General")
            .astype(str)
            .str.strip()
            .replace({"": "General", "nan": "General", "None": "General"})
        )
        if "APARTADO" not in df_src.columns:
            df_src["APARTADO"] = df_src["CARPETA"].map(lambda c: ap_map.get(c, "OPERATIVA"))
        df_src["APARTADO"] = (
            df_src["APARTADO"]
            .fillna("OPERATIVA")
            .astype(str)
            .str.strip()
            .replace({"": "OPERATIVA", "nan": "OPERATIVA", "None": "OPERATIVA"})
        )

        if col_pen_real:
            s_pen = (
                df_src[col_pen_real]
                .fillna("")
                .astype(str)
                .str.strip()
                .replace({"": "Sin Asignar", "nan": "Sin Asignar", "None": "Sin Asignar"})
            )
            mask_anu = obtener_mascara_anulados_o_rechazados(df_src, col_pendiente)
            s_pen = s_pen.mask(mask_anu, "ANULADO")
            df_src["_RESP_NORM"] = s_pen
        else:
            df_src["_RESP_NORM"] = "Sin Asignar"

    pares_ordenados = []
    if not df_src.empty:
        for _, r_d in df_src[["APARTADO", "CARPETA"]].drop_duplicates().iterrows():
            par = (str(r_d["APARTADO"]).strip() or "OPERATIVA", str(r_d["CARPETA"]).strip() or "General")
            if par not in pares_ordenados:
                pares_ordenados.append(par)

    for c_key, c_ent in ent_map.items():
        if int(c_ent or 0) > 0:
            ap_k = str(ap_map.get(c_key, "CIERRE DOCUMENTAL")).strip() or "CIERRE DOCUMENTAL"
            par = (ap_k, str(c_key).strip())
            if par not in pares_ordenados:
                pares_ordenados.append(par)

    if not pares_ordenados:
        pares_ordenados = [("CIERRE DOCUMENTAL" if n_norec > 0 else "OPERATIVA", "General")]

    roles_todos = []
    if not df_src.empty:
        for r_val in df_src["_RESP_NORM"].unique():
            if r_val not in roles_todos:
                roles_todos.append(r_val)

    roles_especiales_fin = ["CERRADO", "ANULADO", "NO RECIBIDOS"]
    roles_abiertos = sorted([r for r in roles_todos if r.upper() not in roles_especiales_fin], key=lambda x: x.upper())
    roles_cierre = [r for r in roles_especiales_fin if any(x.upper() == r for x in roles_todos)]
    if (n_norec > 0 or any(int(v or 0) > 0 for v in ent_map.values())) and "NO RECIBIDOS" not in roles_cierre:
        roles_cierre.append("NO RECIBIDOS")

    cols_roles = roles_abiertos + roles_cierre

    apartados_unicos = []
    for ap_k, _ in pares_ordenados:
        if ap_k not in apartados_unicos:
            apartados_unicos.append(ap_k)

    filas_salida = []
    tot_global_roles = {col: 0 for col in cols_roles}
    tot_global_sum = 0

    for ap_k in apartados_unicos:
        carpetas_ap = [c_k for a_k, c_k in pares_ordenados if a_k == ap_k]
        sub_roles = {col: 0 for col in cols_roles}
        sub_sum = 0
        filas_ap = []

        for idx_c, carp in enumerate(carpetas_ap):
            sub_c = df_src[(df_src["APARTADO"] == ap_k) & (df_src["CARPETA"] == carp)] if not df_src.empty else pd.DataFrame()
            conteos = sub_c["_RESP_NORM"].value_counts().to_dict() if not sub_c.empty else {}

            cant_esp = int(ent_map.get(carp, 0) or 0)
            if cant_esp > 0:
                mask_a_c = obtener_mascara_anulados_o_rechazados(sub_c, col_pendiente) if not sub_c.empty else pd.Series(dtype=bool)
                validos_rec = len(sub_c) - int(mask_a_c.sum())
                c_nrec = max(0, cant_esp - validos_rec)
            elif len(pares_ordenados) == 1 and n_norec > 0:
                c_nrec = n_norec
            else:
                c_nrec = 0

            if c_nrec > 0:
                conteos["NO RECIBIDOS"] = int(conteos.get("NO RECIBIDOS", 0)) + c_nrec

            fila = {
                "APARTADO": ap_k if idx_c == 0 else "",
                "CARPETA": carp,
            }
            tot_fila = 0
            for col_r in cols_roles:
                val_r = int(conteos.get(col_r, 0))
                fila[col_r] = val_r
                sub_roles[col_r] += val_r
                tot_fila += val_r
            fila["TOTAL"] = tot_fila
            sub_sum += tot_fila
            filas_ap.append(fila)

        filas_salida.extend(filas_ap)
        filas_salida.append({
            "APARTADO": ap_k,
            "CARPETA": f"SUBTOTAL — {ap_k}",
            **sub_roles,
            "TOTAL": sub_sum,
        })

        for col_r in cols_roles:
            tot_global_roles[col_r] += sub_roles[col_r]
        tot_global_sum += sub_sum

    if len(apartados_unicos) > 1 or len(filas_salida) > 2:
        filas_salida.append({
            "APARTADO": "",
            "CARPETA": "TOTAL GENERAL",
            **tot_global_roles,
            "TOTAL": tot_global_sum,
        })

    return pd.DataFrame(filas_salida)


def obtener_colores_estado(estado):
    estado = str(estado).strip().upper()
    if estado == "CERRADO":
        return "#d4edda", "#155724"
    elif "ANULAD" in estado or "RECHAZAD" in estado:
        return "#e2e3e5", "#383d41"
    elif "NO RECIBID" in estado:
        return "#f1f5f9", "#475569"
    elif "CONTRATISTA" in estado or "EMPRESA" in estado:
        return "#fff3cd", "#856404"
    elif estado == "SUPERVISION":
        return "#f8d7da", "#721c24"
    else:
        return "#cce5ff", "#004085"


def color_barra_responsable(valor: str) -> str:
    v = str(valor).strip().upper()
    if v == "CERRADO":
        return "#28a745"
    if "ANULAD" in v or "RECHAZAD" in v:
        return "#6c757d"
    if "NO RECIBID" in v:
        return "#94a3b8"
    if "CONTRATISTA" in v or "EMPRESA" in v:
        return "#ffc107"
    if "SUPERVISION" in v:
        return "#dc3545"
    if "SHP" in v:
        return "#007bff"
    return "#6c757d"


def renderizar_grafico_avance_revisiones(
    df_rev_res: pd.DataFrame,
    clave_unica: str,
    titulo: str = "📐 Avance Físico por Revisiones y Carpeta",
):
    if df_rev_res is None or df_rev_res.empty:
        return

    df_graf = df_rev_res[
        (~df_rev_res["CARPETA"].astype(str).str.startswith("SUBTOTAL", na=False))
        & (df_rev_res["CARPETA"] != "TOTAL GENERAL")
    ].copy()
    if df_graf.empty:
        return

    if len(df_graf) > 1:
        cols_stack = ["LITERAL (65%)", "NUM. ABIERTA (95%)", "NUM. CERRADA (100%)", "NO RECIBIDOS (0%)", "EXCLUIDOS (N/A)"]
        cols_presentes = [c for c in cols_stack if c in df_graf.columns and df_graf[c].sum() > 0]
        if not cols_presentes:
            cols_presentes = ["LITERAL (65%)", "NUM. ABIERTA (95%)", "NUM. CERRADA (100%)"]

        fig_rev = px.bar(
            df_graf,
            x="CARPETA",
            y=cols_presentes,
            barmode="stack",
            color_discrete_map={
                "LITERAL (65%)": "#f59e0b",
                "NUM. ABIERTA (95%)": "#3b82f6",
                "NUM. CERRADA (100%)": "#10b981",
                "NO RECIBIDOS (0%)": "#94a3b8",
                "EXCLUIDOS (N/A)": "#6b7280",
            },
            title=titulo,
        )
        totales_barra = df_graf[cols_presentes].sum(axis=1)
        for idx_r, (_, r) in enumerate(df_graf.iterrows()):
            fig_rev.add_annotation(
                x=r["CARPETA"],
                y=totales_barra.iloc[idx_r],
                text=f"<b>{float(r['AVANCE FÍSICO (%)']):.1f}%</b>",
                showarrow=False,
                yshift=10,
                font=dict(size=10, color="#1A365D"),
            )
        fig_rev.update_layout(
            height=340,
            margin=dict(l=10, r=10, t=45, b=10),
            xaxis_title="",
            yaxis_title="Documentos",
            legend_title_text="",
        )
        st.plotly_chart(fig_rev, width="stretch", key=f"graf_rev_{clave_unica}")
    else:
        fila = df_graf.iloc[0]
        datos_unicos = [
            {"TIPO": "Literal (65%)", "DOCS": int(fila["LITERAL (65%)"]), "COLOR": "#f59e0b"},
            {"TIPO": "Num. Abierta (95%)", "DOCS": int(fila["NUM. ABIERTA (95%)"]), "COLOR": "#3b82f6"},
            {"TIPO": "Num. Cerrada (100%)", "DOCS": int(fila["NUM. CERRADA (100%)"]), "COLOR": "#10b981"},
        ]
        if int(fila.get("NO RECIBIDOS (0%)", 0)) > 0:
            datos_unicos.append({"TIPO": "No Recibidos (0%)", "DOCS": int(fila["NO RECIBIDOS (0%)"]), "COLOR": "#94a3b8"})
        if int(fila.get("EXCLUIDOS (N/A)", 0)) > 0:
            datos_unicos.append({"TIPO": "Excluidos (N/A)", "DOCS": int(fila["EXCLUIDOS (N/A)"]), "COLOR": "#6b7280"})

        df_u = pd.DataFrame(datos_unicos)
        fig_u = px.bar(
            df_u,
            x="TIPO",
            y="DOCS",
            color="TIPO",
            color_discrete_map={d["TIPO"]: d["COLOR"] for d in datos_unicos},
            text="DOCS",
            title=f"{titulo} ({float(fila['AVANCE FÍSICO (%)']):.1f}%)",
        )
        fig_u.update_traces(textposition="outside")
        fig_u.update_layout(
            showlegend=False,
            height=340,
            margin=dict(l=10, r=10, t=45, b=10),
            xaxis_title="",
            yaxis_title="Documentos",
        )
        st.plotly_chart(fig_u, width="stretch", key=f"graf_rev_{clave_unica}")


def renderizar_graficos_carpeta(
    df_t: pd.DataFrame,
    col_pendiente: str,
    nombre_carpeta: str,
    no_recibidos_extra: int = 0,
    df_rev_precalc: pd.DataFrame | None = None,
):
    n_norec = max(0, int(no_recibidos_extra or 0))
    if (df_t is None or df_t.empty) and n_norec == 0:
        return

    g1, g2, g3 = st.columns(3)
    with g1:
        col_pen_real = resolver_col_pendiente(df_t, col_pendiente) if (df_t is not None and not df_t.empty) else None
        if col_pen_real or n_norec > 0:
            if col_pen_real:
                serie_p = df_t[col_pen_real].fillna("").astype(str).str.strip()
                serie_p = serie_p.replace({"": "Sin Asignar", "nan": "Sin Asignar", "None": "Sin Asignar"})
                mask_anu = obtener_mascara_anulados_o_rechazados(df_t, col_pendiente)
                serie_p = serie_p.mask(mask_anu, "ANULADO")
                conteos_p = serie_p.value_counts().to_dict()
            else:
                conteos_p = {}
            if n_norec > 0:
                conteos_p["NO RECIBIDOS"] = int(conteos_p.get("NO RECIBIDOS", 0)) + n_norec

            df_p = pd.DataFrame(list(conteos_p.items()), columns=["RESPONSABLE", "CANTIDAD"])
            mapa_colores = {r: color_barra_responsable(r) for r in df_p["RESPONSABLE"]}

            fig_p = px.bar(
                df_p,
                x="RESPONSABLE",
                y="CANTIDAD",
                color="RESPONSABLE",
                color_discrete_map=mapa_colores,
                text="CANTIDAD",
                title=f"📊 Por Responsable — {nombre_carpeta}",
            )
            fig_p.update_traces(textposition="outside")
            fig_p.update_layout(
                showlegend=False,
                height=340,
                margin=dict(l=10, r=10, t=45, b=10),
                xaxis_title="",
                yaxis_title="Documentos",
            )
            st.plotly_chart(fig_p, width="stretch", key=f"graf_pen_{nombre_carpeta}")

    with g2:
        df_est = construir_tabla_resumen_por_estado(
            df_t,
            incluir_total=False,
            no_recibidos_extra=n_norec,
            col_pendiente=col_pendiente,
        )
        if not df_est.empty:
            df_est_base = df_est[
                (~df_est["ESTADO"].astype(str).str.startswith("SUBTOTAL", na=False))
                & (df_est["ESTADO"] != "TOTAL GENERAL")
            ].copy()
            # Evitar doble conteo excluyendo filas padre cuando tienen sub-filas "• "
            estados_str = df_est_base["ESTADO"].astype(str).tolist()
            mantener = []
            for i, e_txt in enumerate(estados_str):
                siguiente_es_hijo = (i + 1 < len(estados_str)) and estados_str[i + 1].startswith("• ")
                mantener.append(e_txt.startswith("• ") or not siguiente_es_hijo)
            df_est_g = df_est_base[mantener].copy()
            df_est_g["ESTADO"] = df_est_g["ESTADO"].astype(str).str.replace(r"^•\s*", "", regex=True)
            df_est_g = df_est_g.groupby("ESTADO", as_index=False)["CANTIDAD"].sum()

            fig_e = px.bar(
                df_est_g,
                x="ESTADO",
                y="CANTIDAD",
                color="ESTADO",
                text="CANTIDAD",
                title=f"📊 Por Estado — {nombre_carpeta}",
            )
            fig_e.update_traces(textposition="outside")
            fig_e.update_layout(
                showlegend=False,
                height=340,
                margin=dict(l=10, r=10, t=45, b=10),
                xaxis_title="",
                yaxis_title="Documentos",
            )
            st.plotly_chart(fig_e, width="stretch", key=f"graf_est_{nombre_carpeta}")

    with g3:
        df_rev_res = (
            df_rev_precalc
            if df_rev_precalc is not None
            else construir_resumen_avance_revisiones(df_t, col_pendiente, no_recibidos_extra=n_norec)
        )
        renderizar_grafico_avance_revisiones(
            df_rev_res,
            clave_unica=f"carp_{nombre_carpeta}",
            titulo=f"📐 Avance por Revisión — {nombre_carpeta}",
        )


def preparar_df_con_links(df_vista: pd.DataFrame, df_full: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    df_out = normalizar_columnas_mayusculas(df_vista)
    df_full_u = normalizar_columnas_mayusculas(df_full) if df_full is not None else None
    col_cfg = obtener_config_columnas_porcentaje(df_out)

    if "DIAS" in df_out.columns:
        df_out["DIAS"] = pd.to_numeric(df_out["DIAS"], errors="coerce").fillna(0).round(0).astype(int)
        col_cfg["DIAS"] = st.column_config.NumberColumn("DIAS", format="%d")

    if "AVANCE_FISICO" in df_out.columns:
        df_out["AVANCE_FISICO"] = df_out["AVANCE_FISICO"].apply(
            lambda v: "N/A" if pd.isna(v) else f"{float(v):.0f}%"
        )

    if "CODIGO" in df_out.columns and df_full_u is not None and "URL_DOC" in df_full_u.columns:
        urls_serie = df_full_u["URL_DOC"].reindex(df_out.index).fillna("").astype(str).str.strip()
        tiene_links = urls_serie.str.startswith("http").any()
        if tiene_links:
            codigos_link = []
            for cod, url in zip(df_out["CODIGO"].astype(str), urls_serie):
                if url.startswith("http"):
                    codigos_link.append(f"{url}#doc={cod}")
                else:
                    codigos_link.append(cod)
            df_out["CODIGO"] = codigos_link
            col_cfg["CODIGO"] = st.column_config.LinkColumn(
                "CODIGO",
                display_text=r"#doc=(.+)$",
                help="Haz clic en el código para abrir el documento en Autodesk ACC",
            )

    return df_out, col_cfg


def estilizar_tabla_streamlit(df: pd.DataFrame, col_pendiente: str = None):
    if df is None or df.empty:
        return df
    col_pen_real = resolver_col_pendiente(df, col_pendiente)
    if not col_pen_real:
        return df.style

    def _aplicar_estilo_fila(row):
        bg, fg = obtener_colores_estado(row[col_pen_real])
        return [f"background-color: {bg}; color: {fg}; font-weight: 500;" for _ in row]

    return df.style.apply(_aplicar_estilo_fila, axis=1)


def exportar_df_a_excel(
    df: pd.DataFrame,
    titulo: str,
    metadata: dict,
    ruta_logo: str,
    col_pendiente: str = None,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte"

    if os.path.exists(ruta_logo):
        img = ExcelImage(ruta_logo)
        img.height = 40
        img.width = 120
        ws.add_image(img, "G1")

    ws["A1"] = titulo
    ws["A1"].font = Font(size=14, bold=True, color="1A365D")
    ws["A3"], ws["B3"] = "Fecha de Exportación:", metadata.get("fecha", "")
    ws["A4"], ws["B4"] = "Alcance:", metadata.get("alcance", "")
    ws["A5"], ws["B5"] = "Subproyecto:", metadata.get("subproyecto", "")
    ws["A6"], ws["B6"] = "Tipo de Obra:", metadata.get("tipo_obra", "")
    ws["A7"], ws["B7"] = "Contrato:", metadata.get("contrato", "")
    for r_i in range(3, 8):
        ws[f"A{r_i}"].font = Font(bold=True)

    fila_ini = 9
    df_exp = normalizar_columnas_mayusculas(df) if df is not None else pd.DataFrame()
    if "MAYOR RETRASO_URL" in df_exp.columns:
        df_exp = df_exp.drop(columns=["MAYOR RETRASO_URL"])

    if not df_exp.empty:
        cols_exp = list(df_exp.columns)
        for col_num, col_name in enumerate(cols_exp, 1):
            col_u = str(col_name).upper()
            c = ws.cell(row=fila_ini, column=col_num, value=col_u)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
            c.alignment = Alignment(horizontal="center")
            ancho = 42 if col_u in ("DESCRIPCION", "MAYOR RETRASO") else (28 if col_u == "CODIGO" else 18)
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_num)].width = ancho

        col_pen_real = resolver_col_pendiente(df_exp, col_pendiente)
        idx_pen = cols_exp.index(col_pen_real) if col_pen_real else None

        for r_idx, row_data in enumerate(df_exp.values, fila_ini + 1):
            bg_hex, fg_hex = "FFFFFF", "000000"
            if idx_pen is not None:
                bg, fg = obtener_colores_estado(row_data[idx_pen])
                bg_hex, fg_hex = bg.replace("#", ""), fg.replace("#", "")
            for c_idx, val in enumerate(row_data, 1):
                col_n = cols_exp[c_idx - 1]
                if pd.isna(val):
                    valor_celda = "N/A" if str(col_n).upper() == "AVANCE_FISICO" else ""
                    es_pct_num = False
                elif _es_columna_porcentaje(col_n) and isinstance(val, (int, float, np.number)):
                    valor_celda = float(val) / 100.0
                    es_pct_num = True
                else:
                    valor_celda = val
                    es_pct_num = False

                cell = ws.cell(row=r_idx, column=c_idx, value=valor_celda)
                if es_pct_num:
                    cell.number_format = "0.0%"
                cell.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
                cell.font = Font(color=fg_hex)

        fila_pie = fila_ini + len(df_exp) + 2
    else:
        fila_pie = fila_ini + 2

    pie = ws.cell(row=fila_pie, column=1, value="Desarrollado por Roberto Cano - Shougang Hierro Perú")
    pie.font = Font(italic=True, color="4A5568")

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def exportar_df_a_pdf(
    df: pd.DataFrame,
    titulo: str,
    metadata: dict,
    ruta_logo: str,
    col_pendiente: str = None,
) -> bytes:
    def _pie_pagina(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 9)
        canvas.setFillColor(colors.HexColor("#4A5568"))
        canvas.drawString(doc.leftMargin, 15, "Desarrollado por Roberto Cano - Shougang Hierro Perú")
        canvas.restoreState()

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(letter),
        leftMargin=25,
        rightMargin=25,
        topMargin=25,
        bottomMargin=35,
    )
    ancho_util = 742
    elements = []
    styles = getSampleStyleSheet()
    cell_style = ParagraphStyle(name="CellPdf", parent=styles["Normal"], fontSize=7, leading=9)
    header_style = ParagraphStyle(
        name="HdrPdf",
        parent=styles["Normal"],
        fontSize=7,
        leading=9,
        textColor=colors.whitesmoke,
        fontName="Helvetica-Bold",
    )

    logo = (
        RLImage(ruta_logo, width=100, height=30, kind="proportional")
        if os.path.exists(ruta_logo)
        else Paragraph("", styles["Normal"])
    )
    meta_txt = (
        f"<b><font size=12>{titulo}</font></b><br/><br/>"
        f"<b>Fecha de Exportación:</b> {metadata.get('fecha', '')}<br/>"
        f"<b>Alcance:</b> {metadata.get('alcance', '')}<br/>"
        f"<b>Subproyecto:</b> {metadata.get('subproyecto', '')}<br/>"
        f"<b>Tipo de Obra:</b> {metadata.get('tipo_obra', '')}<br/>"
        f"<b>Contrato:</b> {metadata.get('contrato', '')}"
    )
    cab = Table([[logo, Paragraph(meta_txt, styles["Normal"])]], colWidths=[120, 620])
    cab.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    elements.append(cab)
    elements.append(Spacer(1, 12))

    df_exp = normalizar_columnas_mayusculas(df) if df is not None else pd.DataFrame()
    if "MAYOR RETRASO_URL" in df_exp.columns:
        df_exp = df_exp.drop(columns=["MAYOR RETRASO_URL"])

    if not df_exp.empty:
        enc = [Paragraph(str(c).upper(), header_style) for c in df_exp.columns]
        mat = [enc]
        estilos = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1A365D")),
            ("ALIGN", (0, 0), (-1, -1), "LEFT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
        ]
        col_pen_real = resolver_col_pendiente(df_exp, col_pendiente)

        for r_idx, (_, row) in enumerate(df_exp.iterrows(), start=1):
            if col_pen_real:
                bg_c, fg_c = obtener_colores_estado(row[col_pen_real])
            else:
                bg_c = "#ffffff" if r_idx % 2 != 0 else "#f9fafb"
                fg_c = "#000000"
            estilos.append(("BACKGROUND", (0, r_idx), (-1, r_idx), colors.HexColor(bg_c)))
            fila_p = []
            for col_n in df_exp.columns:
                val = row[col_n]
                if pd.isna(val):
                    val_str = "N/A" if str(col_n).upper() == "AVANCE_FISICO" else ""
                elif _es_columna_porcentaje(col_n) and isinstance(val, (int, float, np.number)):
                    val_str = f"{float(val):.1f}%"
                else:
                    val_str = str(val)

                val_s = (
                    val_str
                    .replace("&", "&amp;")
                    .replace("<", "&lt;")
                    .replace(">", "&gt;")
                )
                if col_pen_real:
                    val_s = f'<font color="{fg_c}">{val_s}</font>'
                fila_p.append(Paragraph(val_s, cell_style))
            mat.append(fila_p)

        anchos = [ancho_util / max(1, len(df_exp.columns))] * len(df_exp.columns)
        t = Table(mat, repeatRows=1, colWidths=anchos)
        t.setStyle(TableStyle(estilos))
        elements.append(t)
    else:
        elements.append(Paragraph("Sin registros para mostrar.", styles["Normal"]))

    doc.build(elements, onFirstPage=_pie_pagina, onLaterPages=_pie_pagina)
    buf.seek(0)
    return buf.getvalue()


def exportar_reporte_ejecutivo_pdf(
    df_glob: pd.DataFrame,
    df_docs: pd.DataFrame,
    metadata: dict,
    ruta_logo: str,
) -> bytes:
    """Genera el Reporte Ejecutivo Gerencial en PDF con carátula global, avance por revisiones, pendiente por carpeta y estado."""
    def _pie_pagina(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 8.5)
        canvas.setFillColor(colors.HexColor("#4A5568"))
        canvas.drawString(doc.leftMargin, 15, "Desarrollado por Roberto Cano - Shougang Hierro Perú")
        canvas.drawRightString(doc.pagesize[0] - doc.rightMargin, 15, f"Página {doc.page}")
        canvas.restoreState()

    def _esc(val) -> str:
        return (
            ("" if pd.isna(val) else str(val))
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )

    PALETA_GLOBAL = {
        "primario": "#1A365D",
        "acento": "#2B6CB0",
        "suave": "#EDF2F7",
        "alterno": "#F8FAFC",
    }
    PALETAS_ALCANCE = [
        {"primario": "#1E3A8A", "acento": "#2563EB", "suave": "#DBEAFE", "alterno": "#EFF6FF"},
        {"primario": "#14532D", "acento": "#16A34A", "suave": "#DCFCE7", "alterno": "#F0FDF4"},
        {"primario": "#134E4A", "acento": "#0D9488", "suave": "#CCFBF1", "alterno": "#F0FDFA"},
        {"primario": "#7F1D1D", "acento": "#DC2626", "suave": "#FEE2E2", "alterno": "#FEF2F2"},
        {"primario": "#4C1D95", "acento": "#7C3AED", "suave": "#EDE9FE", "alterno": "#F5F3FF"},
        {"primario": "#78350F", "acento": "#D97706", "suave": "#FEF3C7", "alterno": "#FFFBEB"},
    ]

    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=landscape(letter),
        leftMargin=26,
        rightMargin=26,
        topMargin=22,
        bottomMargin=32,
    )
    ancho_util = 740
    styles = getSampleStyleSheet()

    st_sub_portada = ParagraphStyle(
        "SubPortada", parent=styles["Normal"], fontName="Helvetica",
        fontSize=9, leading=12.5, textColor=colors.HexColor("#4A5568"),
    )
    st_hdr = ParagraphStyle(
        "HdrEj", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=6.6, leading=8.3, textColor=colors.whitesmoke,
    )
    st_cell = ParagraphStyle(
        "CellEj", parent=styles["Normal"], fontName="Helvetica",
        fontSize=6.6, leading=8.3, textColor=colors.HexColor("#1A202C"),
    )
    st_cell_sm = ParagraphStyle(
        "CellEjSm", parent=styles["Normal"], fontName="Helvetica",
        fontSize=6.2, leading=7.8, textColor=colors.HexColor("#1A202C"),
    )
    st_kpi_lbl = ParagraphStyle(
        "KpiLbl", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=6.5, leading=8.2, alignment=1, textColor=colors.HexColor("#4A5568"),
    )

    def _st_seccion(paleta: dict):
        return ParagraphStyle(
            f"Sec_{paleta['primario']}", parent=styles["Normal"], fontName="Helvetica-Bold",
            fontSize=8.8, leading=11, textColor=colors.HexColor(paleta["primario"]),
            spaceBefore=4, spaceAfter=2.5,
        )

    def _st_cell_bold(paleta: dict, size: float = 6.6):
        return ParagraphStyle(
            f"CBold_{paleta['primario']}_{size}", parent=styles["Normal"], fontName="Helvetica-Bold",
            fontSize=size, leading=size + 2, textColor=colors.HexColor(paleta["primario"]),
        )

    def _st_kpi_val(paleta: dict):
        return ParagraphStyle(
            f"KpiVal_{paleta['primario']}", parent=styles["Normal"], fontName="Helvetica-Bold",
            fontSize=11.5, leading=14.5, alignment=1, textColor=colors.HexColor(paleta["primario"]),
        )

    def _bloque_encabezado(etiqueta_nivel: str, titulo: str, subtitulo: str, paleta: dict):
        logo = (
            RLImage(ruta_logo, width=100, height=32, kind="proportional")
            if os.path.exists(ruta_logo)
            else Paragraph("", styles["Normal"])
        )
        txt = (
            f"<font size=8 color='{paleta['acento']}'><b>{_esc(etiqueta_nivel.upper())}</b></font><br/>"
            f"<b><font size=13.5 color='{paleta['primario']}'>{_esc(titulo)}</font></b><br/>"
            f"<font size=8.2 color='#4A5568'>{_esc(subtitulo)}</font>"
        )
        t_cab = Table([[logo, Paragraph(txt, st_sub_portada)]], colWidths=[118, ancho_util - 118])
        t_cab.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 0), (-1, 0), 2.0, colors.HexColor(paleta["primario"])),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 5),
        ]))
        return t_cab

    def _bloque_kpis(df_sub: pd.DataFrame, df_docs_sub: pd.DataFrame, paleta: dict):
        tot = int(df_sub["TOTAL"].sum()) if not df_sub.empty else 0
        cer = int(df_sub["CERRADOS"].sum()) if not df_sub.empty else 0
        anu = int(df_sub["ANULADOS"].sum()) if not df_sub.empty else 0
        pen = int(df_sub["PENDIENTES"].sum()) if not df_sub.empty else 0
        nrec = int(df_sub["NO RECIBIDOS"].sum()) if ("NO RECIBIDOS" in df_sub.columns and not df_sub.empty) else 0
        base_doc = tot - anu
        av_doc = round(cer / base_doc * 100, 1) if base_doc > 0 else 0.0

        av_fis = 0.0
        if df_docs_sub is not None and not df_docs_sub.empty and "AVANCE_FISICO" in df_docs_sub.columns:
            s_av = pd.to_numeric(df_docs_sub["AVANCE_FISICO"], errors="coerce").dropna()
            denom = len(s_av) + nrec
            av_fis = round(float(s_av.sum()) / denom, 1) if denom > 0 else 0.0

        st_kv = _st_kpi_val(paleta)
        datos_kpi = [
            [
                Paragraph("TOTAL", st_kpi_lbl),
                Paragraph("CERRADOS", st_kpi_lbl),
                Paragraph("ANULADOS", st_kpi_lbl),
                Paragraph("PENDIENTES", st_kpi_lbl),
                Paragraph("NO RECIB.", st_kpi_lbl),
                Paragraph("AVANCE DOC.", st_kpi_lbl),
                Paragraph("AVANCE FÍSICO", st_kpi_lbl),
            ],
            [
                Paragraph(f"{tot:,}", st_kv),
                Paragraph(f"<font color='#155724'>{cer:,}</font>", st_kv),
                Paragraph(f"<font color='#4A5568'>{anu:,}</font>", st_kv),
                Paragraph(f"<font color='#B7791F'>{pen:,}</font>", st_kv),
                Paragraph(f"<font color='#475569'>{nrec:,}</font>", st_kv),
                Paragraph(f"<font color='#2B6CB0'>{av_doc:.1f}%</font>", st_kv),
                Paragraph(f"<font color='{paleta['primario']}'>{av_fis:.1f}%</font>", st_kv),
            ],
        ]
        t_kpi = Table(datos_kpi, colWidths=[ancho_util / 7] * 7)
        t_kpi.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(paleta["alterno"])),
            ("BOX", (0, 0), (-1, -1), 0.75, colors.HexColor(paleta["primario"])),
            ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E0")),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        return t_kpi

    def _tabla_agrupada(
        df_sub: pd.DataFrame,
        df_docs_sub: pd.DataFrame,
        col_grupo: str,
        paleta: dict,
        col_hijo: str = None,
        etiqueta_hijo: str = None,
    ):
        if df_sub is None or df_sub.empty:
            return Paragraph("Sin registros.", st_cell)

        df_tmp = df_sub.copy()
        if "NO RECIBIDOS" not in df_tmp.columns:
            df_tmp["NO RECIBIDOS"] = 0

        grp = df_tmp.groupby(col_grupo, as_index=False)[["CERRADOS", "ANULADOS", "PENDIENTES", "NO RECIBIDOS", "TOTAL"]].sum()
        if col_hijo and col_hijo in df_tmp.columns:
            conteos = df_tmp.groupby(col_grupo)[col_hijo].nunique().reset_index(name="_HIJOS")
            grp = grp.merge(conteos, on=col_grupo, how="left")

        base_v = (grp["TOTAL"] - grp["ANULADOS"]).replace(0, 1)
        grp["AVANCE DOC. (%)"] = np.where(
            (grp["TOTAL"] - grp["ANULADOS"]) > 0,
            (grp["CERRADOS"] / base_v * 100).round(1),
            0.0,
        )

        mapa_av_fis = {}
        if df_docs_sub is not None and not df_docs_sub.empty and col_grupo in df_docs_sub.columns:
            for k, g_d in df_docs_sub.groupby(col_grupo):
                nrec_k = int(grp.loc[grp[col_grupo] == k, "NO RECIBIDOS"].sum())
                s_av = pd.to_numeric(g_d["AVANCE_FISICO"], errors="coerce").dropna()
                denom_k = len(s_av) + nrec_k
                mapa_av_fis[k] = round(float(s_av.sum()) / denom_k, 1) if denom_k > 0 else 0.0

        grp["AVANCE FÍSICO (%)"] = grp[col_grupo].map(lambda x: mapa_av_fis.get(x, 0.0))
        grp = grp.sort_values(by=col_grupo, key=lambda s: s.astype(str).str.upper(), kind="stable")

        tot_c = int(grp["CERRADOS"].sum())
        tot_a = int(grp["ANULADOS"].sum())
        tot_p = int(grp["PENDIENTES"].sum())
        tot_nr = int(grp["NO RECIBIDOS"].sum())
        tot_t = int(grp["TOTAL"].sum())
        tot_av_doc = round(tot_c / (tot_t - tot_a) * 100, 1) if (tot_t - tot_a) > 0 else 0.0
        s_av_tot = pd.to_numeric(df_docs_sub["AVANCE_FISICO"], errors="coerce").dropna() if (df_docs_sub is not None and not df_docs_sub.empty) else pd.Series(dtype=float)
        denom_tot = len(s_av_tot) + tot_nr
        tot_av_fis = round(float(s_av_tot.sum()) / denom_tot, 1) if denom_tot > 0 else 0.0
        st_cb = _st_cell_bold(paleta)

        tiene_hijo = bool(col_hijo and "_HIJOS" in grp.columns)
        if tiene_hijo:
            headers = [col_grupo, etiqueta_hijo or col_hijo, "CERR.", "ANUL.", "PEND.", "NO REC.", "TOTAL", "AV. DOC.", "AV. FÍS."]
            anchos = [
                ancho_util * 0.28, ancho_util * 0.09,
                ancho_util * 0.08, ancho_util * 0.08, ancho_util * 0.08, ancho_util * 0.08, ancho_util * 0.09, ancho_util * 0.11, ancho_util * 0.11,
            ]
        else:
            headers = [col_grupo, "CERR.", "ANUL.", "PEND.", "NO REC.", "TOTAL", "AV. DOC.", "AV. FÍS."]
            anchos = [
                ancho_util * 0.34,
                ancho_util * 0.085, ancho_util * 0.085, ancho_util * 0.09, ancho_util * 0.085, ancho_util * 0.095, ancho_util * 0.11, ancho_util * 0.11,
            ]

        mat = [[Paragraph(h, st_hdr) for h in headers]]
        for _, r in grp.iterrows():
            fila = [Paragraph(_esc(r[col_grupo]), st_cell)]
            if tiene_hijo:
                fila.append(Paragraph(f"{int(r['_HIJOS']):,}", st_cell))
            fila.extend([
                Paragraph(f"{int(r['CERRADOS']):,}", st_cell),
                Paragraph(f"{int(r['ANULADOS']):,}", st_cell),
                Paragraph(f"{int(r['PENDIENTES']):,}", st_cell),
                Paragraph(f"{int(r['NO RECIBIDOS']):,}", st_cell),
                Paragraph(f"{int(r['TOTAL']):,}", st_cell),
                Paragraph(f"{float(r['AVANCE DOC. (%)']):.1f}%", st_cell),
                Paragraph(f"{float(r['AVANCE FÍSICO (%)']):.1f}%", st_cell),
            ])
            mat.append(fila)

        fila_tot = [Paragraph("TOTAL GENERAL", st_cb)]
        if tiene_hijo:
            fila_tot.append(Paragraph(f"{int(grp['_HIJOS'].sum()):,}", st_cb))
        fila_tot.extend([
            Paragraph(f"{tot_c:,}", st_cb),
            Paragraph(f"{tot_a:,}", st_cb),
            Paragraph(f"{tot_p:,}", st_cb),
            Paragraph(f"{tot_nr:,}", st_cb),
            Paragraph(f"{tot_t:,}", st_cb),
            Paragraph(f"{tot_av_doc:.1f}%", st_cb),
            Paragraph(f"{tot_av_fis:.1f}%", st_cb),
        ])
        mat.append(fila_tot)

        t = Table(mat, repeatRows=1, colWidths=anchos)
        estilos = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(paleta["primario"])),
            ("BACKGROUND", (0, len(mat) - 1), (-1, len(mat) - 1), colors.HexColor(paleta["suave"])),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E0")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]
        for i in range(1, len(mat) - 1):
            if i % 2 == 0:
                estilos.append(("BACKGROUND", (0, i), (-1, i), colors.HexColor(paleta["alterno"])))
        t.setStyle(TableStyle(estilos))
        return t

    def _tabla_desglose_portada(df_sub: pd.DataFrame, df_docs_sub: pd.DataFrame, mapa_paletas_alc: dict):
        if df_sub is None or df_sub.empty:
            return Paragraph("Sin registros.", st_cell)

        df_tmp = df_sub.copy()
        if "NO RECIBIDOS" not in df_tmp.columns:
            df_tmp["NO RECIBIDOS"] = 0

        grp = (
            df_tmp.groupby(["ALCANCE", "SUBPROYECTO", "TIPO DE OBRA", "CONTRATO"], as_index=False)[
                ["CERRADOS", "ANULADOS", "PENDIENTES", "NO RECIBIDOS", "TOTAL"]
            ]
            .sum()
            .sort_values(
                by=["ALCANCE", "SUBPROYECTO", "TIPO DE OBRA", "CONTRATO"],
                key=lambda s: s.astype(str).str.upper(),
                kind="stable",
            )
            .reset_index(drop=True)
        )
        base_v = (grp["TOTAL"] - grp["ANULADOS"]).replace(0, 1)
        grp["AVANCE DOC. (%)"] = np.where((grp["TOTAL"] - grp["ANULADOS"]) > 0, (grp["CERRADOS"] / base_v * 100).round(1), 0.0)

        mapa_fis = {}
        if df_docs_sub is not None and not df_docs_sub.empty:
            for keys, g_d in df_docs_sub.groupby(["ALCANCE", "SUBPROYECTO", "TIPO_OBRA", "CONTRATO"]):
                nrec_k = int(grp.loc[
                    (grp["ALCANCE"] == keys[0])
                    & (grp["SUBPROYECTO"] == keys[1])
                    & (grp["TIPO DE OBRA"] == keys[2])
                    & (grp["CONTRATO"] == keys[3]),
                    "NO RECIBIDOS",
                ].sum())
                s_av = pd.to_numeric(g_d["AVANCE_FISICO"], errors="coerce").dropna()
                denom_k = len(s_av) + nrec_k
                mapa_fis[keys] = round(float(s_av.sum()) / denom_k, 1) if denom_k > 0 else 0.0

        headers = ["ALCANCE", "SUBPROYECTO", "TIPO DE OBRA", "CONTRATO", "CERR.", "ANUL.", "PEND.", "N.REC", "TOTAL", "AV.DOC", "AV.FÍS"]
        anchos = [
            ancho_util * 0.12,
            ancho_util * 0.15,
            ancho_util * 0.12,
            ancho_util * 0.21,
            ancho_util * 0.052,
            ancho_util * 0.052,
            ancho_util * 0.052,
            ancho_util * 0.052,
            ancho_util * 0.056,
            ancho_util * 0.068,
            ancho_util * 0.068,
        ]

        mat = [[Paragraph(h, st_hdr) for h in headers]]
        estilos = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(PALETA_GLOBAL["primario"])),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E0")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 2.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
        ]

        prev_alc = prev_proy = prev_tipo = None
        for idx_r, r in grp.iterrows():
            alc_v = str(r["ALCANCE"])
            proy_v = str(r["SUBPROYECTO"])
            tipo_v = str(r["TIPO DE OBRA"])
            cont_v = str(r["CONTRATO"])
            pal_alc = mapa_paletas_alc.get(alc_v, PALETA_GLOBAL)

            mostrar_alc = alc_v if alc_v != prev_alc else ""
            mostrar_proy = proy_v if (alc_v, proy_v) != (prev_alc, prev_proy) else ""
            mostrar_tipo = tipo_v if (alc_v, proy_v, tipo_v) != (prev_alc, prev_proy, prev_tipo) else ""
            prev_alc, prev_proy, prev_tipo = alc_v, proy_v, tipo_v

            av_fis_v = mapa_fis.get((alc_v, proy_v, tipo_v, cont_v), 0.0)
            st_alc_bold = _st_cell_bold(pal_alc, size=6.6)
            mat.append([
                Paragraph(_esc(mostrar_alc), st_alc_bold),
                Paragraph(_esc(mostrar_proy), st_cell_sm),
                Paragraph(_esc(mostrar_tipo), st_cell_sm),
                Paragraph(_esc(cont_v), st_cell_sm),
                Paragraph(f"{int(r['CERRADOS']):,}", st_cell_sm),
                Paragraph(f"{int(r['ANULADOS']):,}", st_cell_sm),
                Paragraph(f"{int(r['PENDIENTES']):,}", st_cell_sm),
                Paragraph(f"{int(r['NO RECIBIDOS']):,}", st_cell_sm),
                Paragraph(f"{int(r['TOTAL']):,}", st_cell_sm),
                Paragraph(f"{float(r['AVANCE DOC. (%)']):.1f}%", st_cell_sm),
                Paragraph(f"{av_fis_v:.1f}%", st_cell_sm),
            ])
            row_num = idx_r + 1
            estilos.append(("BACKGROUND", (0, row_num), (-1, row_num), colors.HexColor(pal_alc["alterno"])))
            if mostrar_alc and idx_r > 0:
                estilos.append(("LINEABOVE", (0, row_num), (-1, row_num), 1.0, colors.HexColor(pal_alc["primario"])))

        t = Table(mat, repeatRows=1, colWidths=anchos)
        t.setStyle(TableStyle(estilos))
        return t

    def _bloque_revisiones_estado_y_pendiente(df_sub: pd.DataFrame, df_docs_sub: pd.DataFrame, paleta: dict):
        ancho_lado = (ancho_util - 16) / 2
        st_sec = _st_seccion(paleta)
        st_cb = _st_cell_bold(paleta)
        nrec_sub = int(df_sub["NO RECIBIDOS"].sum()) if ("NO RECIBIDOS" in df_sub.columns and not df_sub.empty) else 0
        ent_map_sub = {}
        ap_map_sub = {}
        if not df_sub.empty and "CARPETA" in df_sub.columns:
            for _, g_r in df_sub.iterrows():
                c_n = str(g_r["CARPETA"])
                ap_map_sub[c_n] = str(g_r.get("APARTADO", "OPERATIVA"))
            for c_n, g_c in df_sub.groupby("CARPETA"):
                if int(g_c["NO RECIBIDOS"].sum()) > 0:
                    ent_map_sub[c_n] = int(g_c["TOTAL"].sum() - g_c["ANULADOS"].sum())

        # 1. Avance físico por revisiones (por Apartado y Carpeta)
        df_rev = construir_resumen_avance_revisiones(
            df_docs_sub,
            no_recibidos_extra=nrec_sub,
            entregables_por_carpeta=ent_map_sub,
            apartados_por_carpeta=ap_map_sub,
        )
        if df_rev is None or df_rev.empty:
            t_rev = Paragraph("Sin datos de revisiones.", st_cell)
        else:
            mat_r = [[Paragraph(h, st_hdr) for h in ["CARPETA", "LIT.", "N.AB", "N.CE", "N.REC", "AV.FÍS", "EXCL."]]]
            for _, r in df_rev.iterrows():
                carp_lbl = str(r["CARPETA"])
                es_tot = carp_lbl == "TOTAL GENERAL" or carp_lbl.startswith("SUBTOTAL")
                st_usar = st_cb if es_tot else st_cell_sm
                mat_r.append([
                    Paragraph(_esc(carp_lbl), st_usar),
                    Paragraph(f"{int(r['LITERAL (65%)']):,}", st_usar),
                    Paragraph(f"{int(r['NUM. ABIERTA (95%)']):,}", st_usar),
                    Paragraph(f"{int(r['NUM. CERRADA (100%)']):,}", st_usar),
                    Paragraph(f"{int(r['NO RECIBIDOS (0%)']):,}", st_usar),
                    Paragraph(f"{float(r['AVANCE FÍSICO (%)']):.1f}%", st_usar),
                    Paragraph(f"{int(r['EXCLUIDOS (N/A)']):,}", st_usar),
                ])
            t_rev = Table(
                mat_r,
                repeatRows=1,
                colWidths=[ancho_lado * 0.30, ancho_lado * 0.11, ancho_lado * 0.11, ancho_lado * 0.11, ancho_lado * 0.11, ancho_lado * 0.15, ancho_lado * 0.11],
            )
            t_rev.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(paleta["acento"])),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E0")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 2.2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
            ]))

        # 2. Resumen por Estado agrupado por PENDIENTE POR
        df_est = construir_tabla_resumen_por_estado(
            df_docs_sub,
            incluir_total=True,
            no_recibidos_extra=nrec_sub,
            apartados_por_carpeta=ap_map_sub,
        )
        if df_est is None or df_est.empty:
            t_est = Paragraph("Sin datos de estado.", st_cell)
        else:
            mat_e = [[Paragraph(h, st_hdr) for h in ["ESTADO", "CANTIDAD", "PORCENTAJE (%)"]]]
            for _, r in df_est.iterrows():
                est_lbl = str(r["ESTADO"])
                es_tot = not est_lbl.startswith("•")
                st_usar = st_cb if es_tot else st_cell_sm
                mat_e.append([
                    Paragraph(_esc(est_lbl), st_usar),
                    Paragraph(f"{int(r['CANTIDAD']):,}", st_usar),
                    Paragraph(f"{float(r['PORCENTAJE (%)']):.1f}%", st_usar),
                ])
            t_est = Table(mat_e, repeatRows=1, colWidths=[ancho_lado * 0.54, ancho_lado * 0.23, ancho_lado * 0.23])
            t_est.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(paleta["acento"])),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E0")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 2.2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
            ]))

        cont_sup = Table(
            [
                [Paragraph("AVANCE FÍSICO POR REVISIONES (CARPETA)", st_sec), Paragraph("RESUMEN POR ESTADO DOCUMENTARIO", st_sec)],
                [t_rev, t_est],
            ],
            colWidths=[ancho_lado + 8, ancho_lado + 8],
        )
        cont_sup.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (0, -1), 0),
            ("RIGHTPADDING", (0, 0), (0, -1), 8),
            ("LEFTPADDING", (1, 0), (1, -1), 8),
            ("RIGHTPADDING", (1, 0), (1, -1), 0),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))

        # 3. Tabla Resumen por Pendiente Por (por Apartado y Carpeta) a ancho completo
        df_pen = construir_tabla_resumen_pendiente_por_carpeta(
            df_docs_sub,
            no_recibidos_extra=nrec_sub,
            entregables_por_carpeta=ent_map_sub,
            apartados_por_carpeta=ap_map_sub,
        )
        if df_pen is None or df_pen.empty:
            return [cont_sup]

        cols_pen = list(df_pen.columns)
        mat_p = [[Paragraph(str(h), st_hdr) for h in cols_pen]]
        estilos_p = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(paleta["primario"])),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E0")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 2.2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2),
        ]
        for r_idx_p, (_, r_p) in enumerate(df_pen.iterrows(), start=1):
            carp_p_lbl = str(r_p.get("CARPETA", ""))
            es_tot_p = carp_p_lbl == "TOTAL GENERAL" or carp_p_lbl.startswith("SUBTOTAL")
            st_usar_p = st_cb if es_tot_p else st_cell_sm
            if carp_p_lbl == "TOTAL GENERAL":
                estilos_p.append(("BACKGROUND", (0, r_idx_p), (-1, r_idx_p), colors.HexColor(paleta["suave"])))
            elif carp_p_lbl.startswith("SUBTOTAL"):
                estilos_p.append(("BACKGROUND", (0, r_idx_p), (-1, r_idx_p), colors.HexColor(paleta["alterno"])))

            fila_p = []
            for idx_cp, col_p in enumerate(cols_pen):
                val_p = r_p[col_p]
                txt_p = _esc(val_p) if idx_cp < 2 else f"{int(val_p):,}"
                fila_p.append(Paragraph(txt_p, st_usar_p))
            mat_p.append(fila_p)

        n_c_pen = len(cols_pen)
        anchos_p = [ancho_util * 0.15, ancho_util * 0.21] + [(ancho_util * 0.64) / max(1, n_c_pen - 2)] * max(0, n_c_pen - 2)
        t_pen = Table(mat_p, repeatRows=1, colWidths=anchos_p)
        t_pen.setStyle(TableStyle(estilos_p))

        return [
            cont_sup,
            Spacer(1, 5),
            Paragraph("RESUMEN POR PENDIENTE POR (POR APARTADO Y CARPETA)", st_sec),
            t_pen,
        ]

    def _filtrar_res(df_src: pd.DataFrame, alc=None, proy=None, tipo=None, cont=None) -> pd.DataFrame:
        if df_src is None or df_src.empty:
            return pd.DataFrame()
        out = df_src
        if alc is not None:
            out = out[out["ALCANCE"] == alc]
        if proy is not None:
            out = out[out["SUBPROYECTO"] == proy]
        if tipo is not None:
            out = out[out["TIPO DE OBRA"] == tipo]
        if cont is not None:
            out = out[out["CONTRATO"] == cont]
        return out

    def _filtrar_docs(df_src: pd.DataFrame, alc=None, proy=None, tipo=None, cont=None) -> pd.DataFrame:
        if df_src is None or df_src.empty:
            return pd.DataFrame()
        out = df_src
        if alc is not None and "ALCANCE" in out.columns:
            out = out[out["ALCANCE"] == alc]
        if proy is not None and "SUBPROYECTO" in out.columns:
            out = out[out["SUBPROYECTO"] == proy]
        if tipo is not None and "TIPO_OBRA" in out.columns:
            out = out[out["TIPO_OBRA"] == tipo]
        if cont is not None and "CONTRATO" in out.columns:
            out = out[out["CONTRATO"] == cont]
        return out

    elements = []
    fecha_gen = metadata.get("fecha", "")
    corte_gen = metadata.get("corte", "")

    alcances_ordenados = sorted(df_glob["ALCANCE"].dropna().unique().tolist(), key=lambda x: str(x).upper())
    mapa_paletas_alc = {alc: PALETAS_ALCANCE[i % len(PALETAS_ALCANCE)] for i, alc in enumerate(alcances_ordenados)}

    # 0. CARÁTULA GLOBAL
    n_alc = int(df_glob["ALCANCE"].nunique())
    n_sub = int(df_glob["SUBPROYECTO"].nunique())
    n_tip = int(df_glob.groupby(["ALCANCE", "SUBPROYECTO", "TIPO DE OBRA"]).ngroups)
    n_con = int(df_glob.groupby(["ALCANCE", "SUBPROYECTO", "TIPO DE OBRA", "CONTRATO"]).ngroups)

    elements.append(_bloque_encabezado(
        "REPORTE EJECUTIVO GLOBAL",
        "RESUMEN GENERAL DE ALCANCES — SHOUGANG HIERRO PERÚ",
        f"{n_alc} Alcance(s)  |  {n_sub} Subproyecto(s)  |  {n_tip} Tipo(s) de Obra  |  {n_con} Contrato(s)  |  Corte: {corte_gen} ({fecha_gen})",
        PALETA_GLOBAL,
    ))
    elements.append(Spacer(1, 6))
    elements.append(_bloque_kpis(df_glob, df_docs, PALETA_GLOBAL))
    elements.append(Spacer(1, 6))
    elements.append(Paragraph("RESUMEN CONSOLIDADO POR ALCANCE", _st_seccion(PALETA_GLOBAL)))
    elements.append(_tabla_agrupada(df_glob, df_docs, "ALCANCE", PALETA_GLOBAL, col_hijo="SUBPROYECTO", etiqueta_hijo="SUBPROY."))
    elements.append(Spacer(1, 8))
    elements.append(Paragraph("DESGLOSE DE SUBPROYECTOS, TIPOS DE OBRA Y CONTRATOS", _st_seccion(PALETA_GLOBAL)))
    elements.append(_tabla_desglose_portada(df_glob, df_docs, mapa_paletas_alc))

    # 1. ALCANCE -> 2. SUBPROYECTO -> 3. TIPO DE OBRA -> 4. CONTRATO
    for alc in alcances_ordenados:
        paleta = mapa_paletas_alc[alc]
        st_sec_alc = _st_seccion(paleta)

        df_a = _filtrar_res(df_glob, alc=alc)
        df_docs_a = _filtrar_docs(df_docs, alc=alc)
        n_sub_a = int(df_a["SUBPROYECTO"].nunique())
        n_tip_a = int(df_a.groupby(["SUBPROYECTO", "TIPO DE OBRA"]).ngroups)
        n_con_a = int(df_a.groupby(["SUBPROYECTO", "TIPO DE OBRA", "CONTRATO"]).ngroups)

        if n_con_a == 1:
            proy_u = str(df_a["SUBPROYECTO"].iloc[0])
            tipo_u = str(df_a["TIPO DE OBRA"].iloc[0])
            cont_u = str(df_a["CONTRATO"].iloc[0])
            n_carp_u = int(df_a["CARPETA"].nunique())

            elements.append(PageBreak())
            elements.append(_bloque_encabezado(
                f"ALCANCE  •  {alc}",
                f"{proy_u}  —  {cont_u}",
                f"Tipo de Obra: {tipo_u}  |  Contrato único  |  {n_carp_u} Carpeta(s)  |  Corte: {corte_gen}",
                paleta,
            ))
            elements.append(Spacer(1, 5))
            elements.append(_bloque_kpis(df_a, df_docs_a, paleta))
            elements.append(Spacer(1, 5))
            elements.append(Paragraph("RESUMEN POR CARPETA DEL CONTRATO", st_sec_alc))
            elements.append(_tabla_agrupada(df_a, df_docs_a, "CARPETA", paleta))
            elements.append(Spacer(1, 6))
            elements.extend(_bloque_revisiones_estado_y_pendiente(df_a, df_docs_a, paleta))
            continue

        if n_sub_a > 1:
            elements.append(PageBreak())
            elements.append(_bloque_encabezado(
                "ALCANCE",
                alc,
                f"Contiene: {n_sub_a} Subproyecto(s)  |  {n_tip_a} Tipo(s) de Obra  |  {n_con_a} Contrato(s)  |  Corte: {corte_gen}",
                paleta,
            ))
            elements.append(Spacer(1, 5))
            elements.append(_bloque_kpis(df_a, df_docs_a, paleta))
            elements.append(Spacer(1, 5))
            elements.append(Paragraph("RESUMEN CONSOLIDADO POR SUBPROYECTO", st_sec_alc))
            elements.append(_tabla_agrupada(df_a, df_docs_a, "SUBPROYECTO", paleta, col_hijo="TIPO DE OBRA", etiqueta_hijo="TIPOS OBRA"))
            elements.append(Spacer(1, 6))
            elements.extend(_bloque_revisiones_estado_y_pendiente(df_a, df_docs_a, paleta))

        for proy in sorted(df_a["SUBPROYECTO"].dropna().unique().tolist(), key=lambda x: str(x).upper()):
            df_p = _filtrar_res(df_a, proy=proy)
            df_docs_p = _filtrar_docs(df_docs_a, proy=proy)
            n_tip_p = int(df_p["TIPO DE OBRA"].nunique())
            n_con_p = int(df_p.groupby(["TIPO DE OBRA", "CONTRATO"]).ngroups)

            if n_con_p == 1:
                tipo_u = str(df_p["TIPO DE OBRA"].iloc[0])
                cont_u = str(df_p["CONTRATO"].iloc[0])
                n_carp_u = int(df_p["CARPETA"].nunique())

                elements.append(PageBreak())
                elements.append(_bloque_encabezado(
                    f"SUBPROYECTO  •  {alc}",
                    f"{proy}  —  {cont_u}",
                    f"Tipo de Obra: {tipo_u}  |  Contrato único  |  {n_carp_u} Carpeta(s)  |  Corte: {corte_gen}",
                    paleta,
                ))
                elements.append(Spacer(1, 5))
                elements.append(_bloque_kpis(df_p, df_docs_p, paleta))
                elements.append(Spacer(1, 5))
                elements.append(Paragraph("RESUMEN POR CARPETA DEL CONTRATO", st_sec_alc))
                elements.append(_tabla_agrupada(df_p, df_docs_p, "CARPETA", paleta))
                elements.append(Spacer(1, 6))
                elements.extend(_bloque_revisiones_estado_y_pendiente(df_p, df_docs_p, paleta))
                continue

            if n_tip_p > 1:
                elements.append(PageBreak())
                elements.append(_bloque_encabezado(
                    f"SUBPROYECTO  •  {alc}",
                    proy,
                    f"Contiene: {n_tip_p} Tipo(s) de Obra  |  {n_con_p} Contrato(s)  |  Corte: {corte_gen}",
                    paleta,
                ))
                elements.append(Spacer(1, 5))
                elements.append(_bloque_kpis(df_p, df_docs_p, paleta))
                elements.append(Spacer(1, 5))
                elements.append(Paragraph("RESUMEN CONSOLIDADO POR TIPO DE OBRA", st_sec_alc))
                elements.append(_tabla_agrupada(df_p, df_docs_p, "TIPO DE OBRA", paleta, col_hijo="CONTRATO", etiqueta_hijo="CONTRATOS"))
                elements.append(Spacer(1, 6))
                elements.extend(_bloque_revisiones_estado_y_pendiente(df_p, df_docs_p, paleta))

            for tipo in sorted(df_p["TIPO DE OBRA"].dropna().unique().tolist(), key=lambda x: str(x).upper()):
                df_to = _filtrar_res(df_p, tipo=tipo)
                df_docs_to = _filtrar_docs(df_docs_p, tipo=tipo)
                contratos_tipo = sorted(df_to["CONTRATO"].dropna().unique().tolist(), key=lambda x: str(x).upper())
                n_con_t = len(contratos_tipo)

                if n_con_t == 1:
                    cont_unico = contratos_tipo[0]
                    n_carp_u = int(df_to["CARPETA"].nunique())

                    elements.append(PageBreak())
                    elements.append(_bloque_encabezado(
                        f"TIPO DE OBRA  •  {alc}  >  {proy}",
                        f"{tipo}  —  {cont_unico}",
                        f"Contrato único  |  Contiene: {n_carp_u} Carpeta(s)  |  Corte: {corte_gen}",
                        paleta,
                    ))
                    elements.append(Spacer(1, 5))
                    elements.append(_bloque_kpis(df_to, df_docs_to, paleta))
                    elements.append(Spacer(1, 5))
                    elements.append(Paragraph("RESUMEN POR CARPETA DEL CONTRATO", st_sec_alc))
                    elements.append(_tabla_agrupada(df_to, df_docs_to, "CARPETA", paleta))
                    elements.append(Spacer(1, 6))
                    elements.extend(_bloque_revisiones_estado_y_pendiente(df_to, df_docs_to, paleta))
                else:
                    elements.append(PageBreak())
                    elements.append(_bloque_encabezado(
                        f"TIPO DE OBRA  •  {alc}  >  {proy}",
                        tipo,
                        f"Contiene: {n_con_t} Contrato(s)  |  Corte: {corte_gen}",
                        paleta,
                    ))
                    elements.append(Spacer(1, 5))
                    elements.append(_bloque_kpis(df_to, df_docs_to, paleta))
                    elements.append(Spacer(1, 5))
                    elements.append(Paragraph("RESUMEN CONSOLIDADO POR CONTRATO", st_sec_alc))
                    elements.append(_tabla_agrupada(df_to, df_docs_to, "CONTRATO", paleta, col_hijo="CARPETA", etiqueta_hijo="CARPETAS"))
                    elements.append(Spacer(1, 6))
                    elements.extend(_bloque_revisiones_estado_y_pendiente(df_to, df_docs_to, paleta))

                    for cont in contratos_tipo:
                        df_ct = _filtrar_res(df_to, cont=cont)
                        df_docs_ct = _filtrar_docs(df_docs_to, cont=cont)
                        n_carp_c = int(df_ct["CARPETA"].nunique())

                        elements.append(PageBreak())
                        elements.append(_bloque_encabezado(
                            f"DETALLE DE CONTRATO  •  {alc}  >  {proy}  >  {tipo}",
                            cont,
                            f"Contiene: {n_carp_c} Carpeta(s)  |  Corte: {corte_gen}",
                            paleta,
                        ))
                        elements.append(Spacer(1, 5))
                        elements.append(_bloque_kpis(df_ct, df_docs_ct, paleta))
                        elements.append(Spacer(1, 5))
                        elements.append(Paragraph("RESUMEN POR CARPETA DEL CONTRATO", st_sec_alc))
                        elements.append(_tabla_agrupada(df_ct, df_docs_ct, "CARPETA", paleta))
                        elements.append(Spacer(1, 6))
                        elements.extend(_bloque_revisiones_estado_y_pendiente(df_ct, df_docs_ct, paleta))

    doc.build(elements, onFirstPage=_pie_pagina, onLaterPages=_pie_pagina)
    buf.seek(0)
    return buf.getvalue()


def _render_modo_administrador():
    st.subheader("🔐 Modo Administrador — Estructura y Reportes Diarios")

    if "admin_autenticado" not in st.session_state:
        st.session_state["admin_autenticado"] = False

    if not st.session_state["admin_autenticado"]:
        st.info("Ingresa tu usuario y contraseña de administrador para gestionar la estructura de proyectos y los reportes automáticos.")
        with st.form("form_login_admin"):
            usr_ingresado = st.text_input("Usuario:", placeholder="Ej: rcano").strip()
            pwd_ingresada = st.text_input("Contraseña:", type="password")
            btn_entrar = st.form_submit_button("🔓 Ingresar", type="primary")
            if btn_entrar:
                if usr_ingresado.lower() == ADMIN_USER.lower() and pwd_ingresada == ADMIN_PASSWORD:
                    st.session_state["admin_autenticado"] = True
                    st.rerun()
                else:
                    st.error("❌ Usuario o contraseña incorrectos.")
        return

    col_adm_info, col_adm_logout = st.columns([4, 1])
    with col_adm_info:
        st.success(f"✅ Sesión de administrador activa ({ADMIN_USER}).")
    with col_adm_logout:
        if st.button("🔒 Cerrar Sesión", width="stretch"):
            st.session_state["admin_autenticado"] = False
            st.rerun()

    estructura_fresca, sha_fresco = cargar_estructura_github(ESTRUCTURA_PROYECTOS)

    tab_rep, tab_est = st.tabs([
        "✉️ Programar y Enviar Reportes Diarios",
        "🏗️ Estructura de Proyectos y Contratos",
    ])

    with tab_rep:
        mostrar_formulario_reportes(estructura_fresca)

    with tab_est:
        mostrar_editor_estructura(estructura_fresca, sha_fresco)


def _render_vista_carpeta(
    nombre_carpeta: str,
    df_c: pd.DataFrame,
    df_t: pd.DataFrame,
    col_pendiente: str,
    diag_carp: str,
    contrato_sel: str,
    metadata_base: dict,
    cantidad_entregables: int = 0,
    entregables_por_carpeta: dict | None = None,
    es_cierre_documental: bool = False,
):
    if diag_carp:
        st.caption(f"Fuente: {diag_carp}")

    res_k = construir_resumen_carpeta(
        df_t,
        col_pendiente,
        cantidad_entregables=cantidad_entregables,
        es_cierre_documental=es_cierre_documental,
    )
    no_rec = res_k["NO RECIBIDOS"]

    k1, k2, k3, k4, k5, k6, k7 = st.columns(7)
    k1.metric("📄 Total", res_k["TOTAL"], help="Total esperado (o encontrados si no hay meta fija)")
    k2.metric("✅ Cerrados", res_k["CERRADOS"])
    k3.metric("🚫 Anulados", res_k["ANULADOS"])
    k4.metric("⏳ Pendientes", res_k["PENDIENTES"])
    k5.metric("📭 No Recibidos", no_rec, help="Entregables esperados aún no cargados en ACC (0% avance)")
    k6.metric("📊 Avance Doc.", f"{res_k['AVANCE DOC. (%)']:.1f}%", help="Cerrados / (Total - Anulados)")
    k7.metric("📈 Avance Físico", f"{res_k['AVANCE FÍSICO (%)']:.1f}%", help="Literal: 65% | Numérico abierto: 95% | Numérico cerrado: 100% | No recibidos: 0% | Anulado: N/A")

    if res_k["MAYOR RETRASO"] not in ("Sin datos", "Sin pendientes", "Sin retrasos", "Sin recibidos"):
        url_mr = str(res_k.get("MAYOR RETRASO_URL", "") or "").strip()
        if url_mr.startswith("http"):
            st.warning(f"⏰ **Mayor retraso abierto:** [{res_k['MAYOR RETRASO']}]({url_mr})")
        else:
            st.warning(f"⏰ **Mayor retraso abierto:** {res_k['MAYOR RETRASO']}")

    ap_map_local = {}
    if df_t is not None and not df_t.empty and "CARPETA" in df_t.columns and "APARTADO" in df_t.columns:
        for _, r_ap in df_t[["CARPETA", "APARTADO"]].drop_duplicates().iterrows():
            ap_map_local[str(r_ap["CARPETA"])] = str(r_ap["APARTADO"])
    if es_cierre_documental and nombre_carpeta not in ap_map_local:
        ap_map_local[nombre_carpeta] = "CIERRE DOCUMENTAL"

    ent_map_local = entregables_por_carpeta or ({nombre_carpeta: res_k["TOTAL"] - res_k["ANULADOS"]} if no_rec > 0 else {})
    df_rev_res = construir_resumen_avance_revisiones(
        df_t,
        col_pendiente,
        no_recibidos_extra=no_rec,
        entregables_por_carpeta=ent_map_local,
        apartados_por_carpeta=ap_map_local,
    )

    renderizar_graficos_carpeta(df_t, col_pendiente, nombre_carpeta, no_recibidos_extra=no_rec, df_rev_precalc=df_rev_res)

    col_res1, col_res2 = st.columns([1.5, 1.0])
    with col_res1:
        with st.expander("📐 Cuadro Resumen de Avance Físico por Revisiones (por Apartado y Carpeta)", expanded=True):
            st.dataframe(
                _estilo_filas_subtotales_y_estado(df_rev_res, None),
                width="stretch",
                hide_index=True,
                column_config=obtener_config_columnas_porcentaje(df_rev_res),
            )

    with col_res2:
        with st.expander("📌 Tabla Resumen por Estado del Documento (por Apartado)", expanded=True):
            df_res_estado = construir_tabla_resumen_por_estado(
                df_t,
                incluir_total=True,
                no_recibidos_extra=no_rec,
                apartados_por_carpeta=ap_map_local,
                col_pendiente=col_pendiente,
            )
            st.dataframe(
                _estilo_filas_subtotales_y_estado(df_res_estado, None),
                width="stretch",
                hide_index=True,
                column_config=obtener_config_columnas_porcentaje(df_res_estado),
            )

    with st.expander("👥 Tabla Resumen por Pendiente Por (por Apartado y Carpeta)", expanded=True):
        df_res_pendiente = construir_tabla_resumen_pendiente_por_carpeta(
            df_t,
            col_pendiente=col_pendiente,
            no_recibidos_extra=no_rec,
            entregables_por_carpeta=ent_map_local,
            apartados_por_carpeta=ap_map_local,
        )
        st.dataframe(
            _estilo_filas_subtotales_y_estado(df_res_pendiente, None),
            width="stretch",
            hide_index=True,
        )

    st.markdown("#### 🔍 Filtros y Detalle Documentario")
    df_c_u = normalizar_columnas_mayusculas(df_c)
    col_pen_real = resolver_col_pendiente(df_c_u, col_pendiente)
    tiene_col_carpeta = "CARPETA" in df_c_u.columns

    if tiene_col_carpeta:
        col_f0, col_f1, col_f2, col_f3 = st.columns(4)
        serie_carp_norm = (
            df_c_u["CARPETA"]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"": "Sin Carpeta", "nan": "Sin Carpeta", "None": "Sin Carpeta"})
        )
        carpetas_disp = sorted(serie_carp_norm.unique().tolist())
        f_carpetas = col_f0.multiselect(
            "Filtrar por Carpeta",
            options=carpetas_disp,
            default=carpetas_disp,
            key=f"carp_{nombre_carpeta}",
        )
    else:
        col_f1, col_f2, col_f3 = st.columns(3)
        f_carpetas = None

    estados_disp = []
    if "ESTADO" in df_c_u.columns:
        serie_est_norm = (
            df_c_u["ESTADO"]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"": "Sin Estado", "nan": "Sin Estado", "None": "Sin Estado"})
        )
        estados_disp = sorted(serie_est_norm.unique().tolist())
    f_estado = col_f1.multiselect(
        "Filtrar por Estado",
        options=estados_disp,
        default=[],
        placeholder="Todos",
        key=f"est_{nombre_carpeta}",
    )

    pend_disp = []
    if col_pen_real:
        serie_pen_norm = (
            df_c_u[col_pen_real]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"": "Sin Asignar", "nan": "Sin Asignar", "None": "Sin Asignar"})
        )
        pend_disp = sorted(serie_pen_norm.unique().tolist())
    f_pend = col_f2.multiselect(
        "Filtrar por Pendiente Por",
        options=pend_disp,
        default=[],
        placeholder="Todos",
        key=f"pen_{nombre_carpeta}",
    )
    f_busq = col_f3.text_input("Buscar código o descripción", key=f"busq_{nombre_carpeta}").strip()

    df_filtrado = df_c_u.copy()
    if tiene_col_carpeta and f_carpetas is not None:
        carp_f = (
            df_filtrado["CARPETA"]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"": "Sin Carpeta", "nan": "Sin Carpeta", "None": "Sin Carpeta"})
        )
        df_filtrado = df_filtrado[carp_f.isin(f_carpetas)]
    if f_estado and "ESTADO" in df_filtrado.columns:
        est_f = (
            df_filtrado["ESTADO"]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"": "Sin Estado", "nan": "Sin Estado", "None": "Sin Estado"})
        )
        df_filtrado = df_filtrado[est_f.isin(f_estado)]
    if f_pend and col_pen_real:
        pen_f = (
            df_filtrado[col_pen_real]
            .fillna("")
            .astype(str)
            .str.strip()
            .replace({"": "Sin Asignar", "nan": "Sin Asignar", "None": "Sin Asignar"})
        )
        df_filtrado = df_filtrado[pen_f.isin(f_pend)]
    if f_busq:
        mask_b = pd.Series(False, index=df_filtrado.index)
        for col_b in ["CODIGO", "DESCRIPCION"]:
            if col_b in df_filtrado.columns:
                mask_b = mask_b | df_filtrado[col_b].astype(str).str.contains(f_busq, case=False, na=False)
        df_filtrado = df_filtrado[mask_b]

    st.caption(f"Mostrando **{len(df_filtrado)}** de **{len(df_c_u)}** documentos recibidos en `{nombre_carpeta}`")
    if df_filtrado.empty:
        if no_rec > 0:
            st.info(f"📭 Carpeta sin documentos cargados aún en ACC: **NO RECIBIDOS = {no_rec}** (0.0% avance).")
        else:
            st.warning("No hay registros recibidos para mostrar en esta carpeta con el filtro o corte actual.")
    else:
        df_display, col_cfg = preparar_df_con_links(df_filtrado, df_t)
        st.dataframe(
            estilizar_tabla_streamlit(df_display, col_pendiente),
            width="stretch",
            hide_index=True,
            column_config=col_cfg,
        )

    c_b1, c_b2 = st.columns(2)
    excel_bytes = exportar_df_a_excel(
        df_filtrado,
        f"{contrato_sel} - {nombre_carpeta}",
        metadata_base,
        RUTA_LOGO,
        col_pendiente,
    )
    c_b1.download_button(
        label="📥 Descargar Excel",
        data=excel_bytes,
        file_name=f"{contrato_sel}_{nombre_carpeta}.xlsx".replace(" ", "_"),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_xlsx_{nombre_carpeta}",
        width="stretch",
    )

    pdf_bytes = exportar_df_a_pdf(
        df_filtrado,
        f"{contrato_sel} - {nombre_carpeta}",
        metadata_base,
        RUTA_LOGO,
        col_pendiente,
    )
    c_b2.download_button(
        label="📄 Descargar PDF",
        data=pdf_bytes,
        file_name=f"{contrato_sel}_{nombre_carpeta}.pdf".replace(" ", "_"),
        mime="application/pdf",
        key=f"dl_pdf_{nombre_carpeta}",
        width="stretch",
    )


# --- Estado inicial de sesión ---
if "version_cache" not in st.session_state:
    st.session_state.version_cache = 0
if "ultima_actualizacion" not in st.session_state:
    st.session_state.ultima_actualizacion = obtener_hora_peru().strftime("%d/%m/%Y %H:%M")
if "ejecutar_sync_acc" not in st.session_state:
    st.session_state.ejecutar_sync_acc = False

periodo_hoy = obtener_periodo_actual()

# --- Barra lateral de navegación ---
with st.sidebar:
    if os.path.exists(RUTA_LOGO):
        st.image(RUTA_LOGO, width=180)
    st.title("📊 Control Documentario")

    cortes_bd = listar_cortes_disponibles_bd(30) if bd_disponible() else []
    opciones_cortes = [periodo_hoy] + [c for c in cortes_bd if c != periodo_hoy]
    periodo_actual = st.selectbox("🗓️ Corte Histórico:", options=opciones_cortes, index=0)
    st.caption(f"🕒 Última sincronización: {st.session_state.ultima_actualizacion}")

    estado_bd = "🟢 Supabase PostgreSQL activo" if bd_disponible() else "⚪ Caché en memoria (sin BD)"
    st.info(estado_bd)

    if st.button("🔄 Actualizar Datos desde ACC", width="stretch"):
        st.session_state.ejecutar_sync_acc = True
        st.rerun()

    st.divider()
    alcances = list(ESTRUCTURA_PROYECTOS.keys()) if isinstance(ESTRUCTURA_PROYECTOS, dict) else []
    alcance_sel = st.selectbox("📌 Alcance", alcances, index=0 if alcances else None)

    subproyectos = obtener_subproyectos(alcance_sel) if alcance_sel else []
    sub_sel = st.selectbox("🏗️ Subproyecto", subproyectos, index=0 if subproyectos else None)

    tipos_obra = obtener_tipos_obra(alcance_sel, sub_sel) if (alcance_sel and sub_sel) else []
    tipo_sel = st.selectbox("🔧 Tipo de Obra", tipos_obra, index=0 if tipos_obra else None)

    contratos = obtener_contratos(alcance_sel, sub_sel, tipo_sel) if (alcance_sel and sub_sel and tipo_sel) else []
    contrato_sel = st.selectbox("📄 Contrato", contratos, index=0 if contratos else None)

    st.divider()
    modo_vista = st.radio(
        "🧭 Vista del Dashboard",
        [
            "📁 Detalle de Contrato",
            "🗂️ Consolidado",
            "🌐 Reporte Global",
            "🛠️ Constructor Dinámico",
            "🔐 Modo Administrador",
        ],
    )

# --- Cabecera principal ---
st.title("📊 Tablero de Control Documentario - Shougang Hierro Perú")

if modo_vista == "🔐 Modo Administrador":
    _render_modo_administrador()
    st.stop()

if not alcance_sel or not sub_sel or not tipo_sel or not contrato_sel:
    st.warning("Selecciona un Alcance, Subproyecto, Tipo de Obra y Contrato en la barra lateral.")
    st.stop()

info_contrato_raw = obtener_info_contrato(alcance_sel, sub_sel, tipo_sel, contrato_sel) or {}
info_contrato_ctx = dict(info_contrato_raw)
info_contrato_ctx["_alcance"] = alcance_sel
info_contrato_ctx["_subproyecto"] = sub_sel
info_contrato_ctx["_tipo_obra"] = tipo_sel
info_contrato_ctx["_contrato"] = contrato_sel

if st.session_state.ejecutar_sync_acc:
    st.session_state.ejecutar_sync_acc = False
    ejecutar_actualizacion_contrato_actual(info_contrato_ctx, periodo_actual)

with st.spinner(f"Cargando datos de {contrato_sel}..."):
    paquete_contrato = extraer_datos_contrato_completo(
        contrato_key=contrato_sel,
        info_contrato_tuple=_congelar_estructura(info_contrato_ctx),
        periodo_corte=periodo_actual,
        version_cache=st.session_state.version_cache,
    )

datos_vista = paquete_contrato.get("datos", {})
datos_completos = paquete_contrato.get("datos_completos", {})
col_pendiente = paquete_contrato.get("col_pendiente", "PENDIENTE POR")
diagnosticos = paquete_contrato.get("diagnosticos", {})
grupos_carpetas = paquete_contrato.get("grupos_carpetas", {})
entregables_carpetas = paquete_contrato.get("entregables_carpetas", {})

fecha_export_str = obtener_hora_peru().strftime("%d/%m/%Y %H:%M")
metadata_base = {
    "fecha": fecha_export_str,
    "alcance": alcance_sel,
    "subproyecto": sub_sel,
    "tipo_obra": tipo_sel,
    "contrato": contrato_sel,
}

# --- 1. Detalle de Contrato ---
if modo_vista == "📁 Detalle de Contrato":
    st.subheader(f"📁 Detalle de Contrato: {contrato_sel}")

    with st.expander("ℹ️ Información del Contrato", expanded=False):
        ic1, ic2, ic3 = st.columns(3)
        ic1.markdown(f"**Proyecto:** {info_contrato_raw.get('nombre_proyecto') or 'N/A'}")
        ic1.markdown(f"**Tipo de Contrato:** {info_contrato_raw.get('tipo_contrato') or 'N/A'}")
        ic2.markdown(f"**Supervisor:** {info_contrato_raw.get('nombre_supervisor') or 'N/A'}")
        ic2.markdown(f"**Coordinador SHP:** {info_contrato_raw.get('coordinador_shp') or 'N/A'}")
        ic3.markdown(f"**Admin. Contratos:** {info_contrato_raw.get('administrador_contratos') or 'N/A'}")

    if not datos_vista:
        st.info("No hay carpetas configuradas para este contrato en `estructura_proyectos.json`.")
    else:
        nombres_operativas = [k for k, g in grupos_carpetas.items() if g != "CIERRE DOCUMENTAL"]
        nombres_cierre = [k for k, g in grupos_carpetas.items() if g == "CIERRE DOCUMENTAL"]
        nombres_todas = list(datos_vista.keys())

        mostrar_tab_cierre_consolidado = len(nombres_cierre) > 1

        etiquetas_tabs = ["📂 Todas las Carpetas"]
        if mostrar_tab_cierre_consolidado:
            etiquetas_tabs.append("🏁 Cierre Documental")
        etiquetas_tabs += [f"📂 {k}" for k in nombres_operativas]
        etiquetas_tabs += [f"🏁 {k}" for k in nombres_cierre]

        pestanas = st.tabs(etiquetas_tabs)
        idx_tab = 0

        with pestanas[idx_tab]:
            carpetas_sel_todas = st.multiselect(
                "📂 Selecciona las carpetas a incluir en esta vista:",
                options=nombres_todas,
                default=nombres_todas,
                key=f"ms_todas_carpetas_{contrato_sel}",
            )
            if not carpetas_sel_todas:
                st.info("Selecciona al menos una carpeta.")
            else:
                dfs_v_all, dfs_t_all = [], []
                filas_res_carp_contrato = []
                total_entregables_sel = 0
                ent_map_sel = {}

                for nom_c in carpetas_sel_todas:
                    df_vi = normalizar_columnas_mayusculas(datos_vista[nom_c])
                    df_ti = normalizar_columnas_mayusculas(datos_completos.get(nom_c, df_vi))
                    ap_c = grupos_carpetas.get(nom_c, "OPERATIVA")
                    if not df_ti.empty:
                        df_ti["CARPETA"] = nom_c
                        df_ti["APARTADO"] = ap_c
                    es_cie_c = (ap_c == "CIERRE DOCUMENTAL")
                    cant_ent_c = entregables_carpetas.get(nom_c, 0)
                    rk_c = construir_resumen_carpeta(
                        df_ti,
                        col_pendiente,
                        cantidad_entregables=cant_ent_c,
                        es_cierre_documental=es_cie_c,
                    )
                    if rk_c["NO RECIBIDOS"] > 0:
                        ent_map_sel[nom_c] = rk_c["TOTAL"] - rk_c["ANULADOS"]
                    total_entregables_sel += (rk_c["TOTAL"] - rk_c["ANULADOS"])

                    filas_res_carp_contrato.append({
                        "CARPETA": nom_c,
                        "APARTADO": ap_c,
                        **rk_c,
                    })
                    if not df_vi.empty:
                        if "CARPETA" not in df_vi.columns:
                            df_vi.insert(0, "CARPETA", nom_c)
                        dfs_v_all.append(df_vi)
                    if not df_ti.empty:
                        dfs_t_all.append(df_ti)

                df_res_por_carp_raw = pd.DataFrame(filas_res_carp_contrato)
                df_res_por_carp = construir_tabla_por_apartado_con_subtotales(df_res_por_carp_raw)
                if not df_res_por_carp.empty:
                    df_res_carp_vis, col_cfg_carp = preparar_tabla_resumen_con_link_retraso(df_res_por_carp)
                    with st.expander("📊 Desglose por Apartado, Avance y Total General", expanded=True):
                        st.dataframe(
                            _estilo_filas_subtotales_y_estado(df_res_carp_vis, None),
                            width="stretch",
                            hide_index=True,
                            column_config=col_cfg_carp,
                        )

                df_v_todas = pd.concat(dfs_v_all, ignore_index=True) if dfs_v_all else pd.DataFrame(columns=["CARPETA"] + ORDEN_COLUMNAS_DASHBOARD)
                df_t_todas = pd.concat(dfs_t_all, ignore_index=True) if dfs_t_all else df_v_todas.copy()
                _render_vista_carpeta(
                    nombre_carpeta="Todas las Carpetas",
                    df_c=df_v_todas,
                    df_t=df_t_todas,
                    col_pendiente=col_pendiente,
                    diag_carp=f"Consolidado de {len(carpetas_sel_todas)} carpetas ({len(df_t_todas)} documentos recibidos)",
                    contrato_sel=contrato_sel,
                    metadata_base=metadata_base,
                    cantidad_entregables=total_entregables_sel,
                    entregables_por_carpeta=ent_map_sel,
                )
        idx_tab += 1

        if mostrar_tab_cierre_consolidado:
            with pestanas[idx_tab]:
                dfs_v_cie, dfs_t_cie = [], []
                total_ent_cierre = 0
                ent_map_cierre = {}
                for nom_c in nombres_cierre:
                    df_vi = normalizar_columnas_mayusculas(datos_vista[nom_c])
                    df_ti = normalizar_columnas_mayusculas(datos_completos.get(nom_c, df_vi))
                    if not df_ti.empty:
                        df_ti["CARPETA"] = nom_c
                        df_ti["APARTADO"] = "CIERRE DOCUMENTAL"
                    cant_ent_c = entregables_carpetas.get(nom_c, 0)
                    rk_c = construir_resumen_carpeta(
                        df_ti,
                        col_pendiente,
                        cantidad_entregables=cant_ent_c,
                        es_cierre_documental=True,
                    )
                    if rk_c["NO RECIBIDOS"] > 0:
                        ent_map_cierre[nom_c] = rk_c["TOTAL"] - rk_c["ANULADOS"]
                    total_ent_cierre += (rk_c["TOTAL"] - rk_c["ANULADOS"])
                    if not df_vi.empty:
                        if "CARPETA" not in df_vi.columns:
                            df_vi.insert(0, "CARPETA", nom_c)
                        dfs_v_cie.append(df_vi)
                    if not df_ti.empty:
                        dfs_t_cie.append(df_ti)
                df_v_cierre = pd.concat(dfs_v_cie, ignore_index=True) if dfs_v_cie else pd.DataFrame(columns=["CARPETA"] + ORDEN_COLUMNAS_DASHBOARD)
                df_t_cierre = pd.concat(dfs_t_cie, ignore_index=True) if dfs_t_cie else df_v_cierre.copy()
                _render_vista_carpeta(
                    nombre_carpeta="Cierre Documental",
                    df_c=df_v_cierre,
                    df_t=df_t_cierre,
                    col_pendiente=col_pendiente,
                    diag_carp=f"Apartado Cierre Documental ({len(nombres_cierre)} carpetas, {len(df_t_cierre)} documentos recibidos)",
                    contrato_sel=contrato_sel,
                    metadata_base=metadata_base,
                    cantidad_entregables=total_ent_cierre,
                    entregables_por_carpeta=ent_map_cierre,
                    es_cierre_documental=True,
                )
            idx_tab += 1

        for nombre_carpeta in (nombres_operativas + nombres_cierre):
            with pestanas[idx_tab]:
                df_ti_ind = normalizar_columnas_mayusculas(datos_completos.get(nombre_carpeta, datos_vista[nombre_carpeta]))
                ap_ind = grupos_carpetas.get(nombre_carpeta, "OPERATIVA")
                if not df_ti_ind.empty:
                    df_ti_ind["CARPETA"] = nombre_carpeta
                    df_ti_ind["APARTADO"] = ap_ind
                _render_vista_carpeta(
                    nombre_carpeta=nombre_carpeta,
                    df_c=datos_vista[nombre_carpeta],
                    df_t=df_ti_ind,
                    col_pendiente=col_pendiente,
                    diag_carp=diagnosticos.get(nombre_carpeta, ""),
                    contrato_sel=contrato_sel,
                    metadata_base=metadata_base,
                    cantidad_entregables=entregables_carpetas.get(nombre_carpeta, 0),
                    es_cierre_documental=(ap_ind == "CIERRE DOCUMENTAL"),
                )
            idx_tab += 1

# --- 2. Consolidado ---
elif modo_vista == "🗂️ Consolidado":
    st.subheader("🗂️ Consolidado Documentario")
    alcances_todos = list(ESTRUCTURA_PROYECTOS.keys()) if isinstance(ESTRUCTURA_PROYECTOS, dict) else []

    f1, f2 = st.columns(2)
    with f1:
        alcances_cons = st.multiselect(
            "📌 Alcances / Proyectos",
            options=alcances_todos,
            default=[alcance_sel] if alcance_sel in alcances_todos else alcances_todos[:1],
            key="cons_ms_alcances",
        )
    subs_disp, _, _ = obtener_opciones_cascada_consolidado(ESTRUCTURA_PROYECTOS, alcances_cons, [], [])
    with f2:
        default_subs = [sub_sel] if sub_sel in subs_disp else subs_disp
        subs_cons = st.multiselect("🏗️ Subproyectos", options=subs_disp, default=default_subs, key="cons_ms_subs")

    _, tipos_disp, _ = obtener_opciones_cascada_consolidado(ESTRUCTURA_PROYECTOS, alcances_cons, subs_cons, [])
    f3, f4 = st.columns(2)
    with f3:
        tipos_cons = st.multiselect("🔧 Tipos de Obra", options=tipos_disp, default=tipos_disp, key="cons_ms_tipos")
    _, _, contratos_disp = obtener_opciones_cascada_consolidado(ESTRUCTURA_PROYECTOS, alcances_cons, subs_cons, tipos_cons)
    with f4:
        contratos_cons = st.multiselect("📄 Contratos", options=contratos_disp, default=contratos_disp, key="cons_ms_contratos")

    g_col1, g_col2 = st.columns([3, 1])
    with g_col1:
        agrupar_por = st.selectbox(
            "📊 Agrupar tabla y gráfico por:",
            ["CONTRATO", "SUBPROYECTO", "TIPO DE OBRA", "ALCANCE", "CARPETA"],
            index=0,
            key="cons_agrupar_por",
        )
    with g_col2:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        btn_aplicar = st.button("✅ Aplicar", type="primary", width="stretch", key="btn_aplicar_consolidado")

    if btn_aplicar:
        contratos_a_consolidar = recolectar_contratos_multiseleccion(
            estructura=ESTRUCTURA_PROYECTOS,
            alcances_sel=alcances_cons,
            subs_sel=subs_cons,
            tipos_sel=tipos_cons,
            contratos_sel=contratos_cons,
        )
        if not contratos_a_consolidar:
            st.warning("Selecciona al menos un Alcance, Subproyecto, Tipo de Obra y Contrato antes de aplicar.")
            st.session_state["consolidado_resultado"] = None
        else:
            total_c = len(contratos_a_consolidar)
            barra = st.progress(0, text=f"Iniciando consolidación de {total_c} contrato(s)...")
            grupos_dfs = {}
            filas_detalle = []
            dfs_todos_cons = []
            total_norec_cons = 0
            ent_map_cons = {}
            ap_map_cons = {}

            for idx, c_ctx in enumerate(contratos_a_consolidar, start=1):
                c_nom = c_ctx["_contrato"]
                res_c = extraer_datos_contrato_completo(
                    contrato_key=f"{c_ctx['_alcance']}::{c_ctx['_subproyecto']}::{c_ctx['_tipo_obra']}::{c_nom}",
                    info_contrato_tuple=_congelar_estructura(c_ctx),
                    periodo_corte=periodo_actual,
                    version_cache=st.session_state.version_cache,
                )
                cp = res_c.get("col_pendiente", "PENDIENTE POR")
                ents_c = res_c.get("entregables_carpetas", {})
                grps_c = res_c.get("grupos_carpetas", {})
                for carp_nom, df_full in res_c.get("datos_completos", {}).items():
                    df_full_u = normalizar_columnas_mayusculas(df_full) if df_full is not None else pd.DataFrame()
                    ap_c = grps_c.get(carp_nom, "OPERATIVA")
                    ap_map_cons[carp_nom] = ap_c
                    if not df_full_u.empty:
                        df_full_u["CARPETA"] = carp_nom
                        df_full_u["APARTADO"] = ap_c
                        dfs_todos_cons.append(df_full_u)
                    es_cie_c = (ap_c == "CIERRE DOCUMENTAL")
                    cant_ec = ents_c.get(carp_nom, 0)
                    rk = construir_resumen_carpeta(
                        df_full_u,
                        cp,
                        cantidad_entregables=cant_ec,
                        es_cierre_documental=es_cie_c,
                    )
                    total_norec_cons += rk["NO RECIBIDOS"]
                    if rk["NO RECIBIDOS"] > 0:
                        ent_map_cons[carp_nom] = ent_map_cons.get(carp_nom, 0) + (rk["TOTAL"] - rk["ANULADOS"])
                    meta_fila = {
                        "ALCANCE": c_ctx["_alcance"],
                        "SUBPROYECTO": c_ctx["_subproyecto"],
                        "TIPO DE OBRA": c_ctx["_tipo_obra"],
                        "CONTRATO": c_nom,
                        "APARTADO": ap_c,
                        "CARPETA": carp_nom,
                    }
                    filas_detalle.append({**meta_fila, **rk})
                    clave_grupo = meta_fila[agrupar_por]
                    if clave_grupo not in grupos_dfs:
                        grupos_dfs[clave_grupo] = {"dfs": [], "col_pendiente": cp, "no_recibidos": 0}
                    if not df_full_u.empty:
                        grupos_dfs[clave_grupo]["dfs"].append(df_full_u)
                    grupos_dfs[clave_grupo]["no_recibidos"] += rk["NO RECIBIDOS"]
                barra.progress(idx / total_c, text=f"Consolidado: {idx}/{total_c} contrato(s) procesados")

            filas_agrupadas = []
            for clave_grupo, info_g in grupos_dfs.items():
                df_comb = pd.concat(info_g["dfs"], ignore_index=True) if info_g["dfs"] else pd.DataFrame()
                cant_esp_g = (
                    (len(df_comb) - int(obtener_mascara_anulados_o_rechazados(df_comb, info_g["col_pendiente"]).sum()) + info_g["no_recibidos"])
                    if info_g["no_recibidos"] > 0
                    else 0
                )
                rk_g = construir_resumen_carpeta(df_comb, info_g["col_pendiente"], cantidad_entregables=cant_esp_g)
                filas_agrupadas.append({agrupar_por: clave_grupo, **rk_g})

            barra.empty()
            df_todos_comb = pd.concat(dfs_todos_cons, ignore_index=True) if dfs_todos_cons else pd.DataFrame()
            st.session_state["consolidado_resultado"] = {
                "df_agrupado": pd.DataFrame(filas_agrupadas),
                "df_detalle": construir_tabla_por_apartado_con_subtotales(pd.DataFrame(filas_detalle)),
                "df_revisiones": construir_resumen_avance_revisiones(
                    df_todos_comb,
                    no_recibidos_extra=total_norec_cons,
                    entregables_por_carpeta=ent_map_cons,
                    apartados_por_carpeta=ap_map_cons,
                ),
                "df_pendientes": construir_tabla_resumen_pendiente_por_carpeta(
                    df_todos_comb,
                    no_recibidos_extra=total_norec_cons,
                    entregables_por_carpeta=ent_map_cons,
                    apartados_por_carpeta=ap_map_cons,
                ),
                "agrupar_por": agrupar_por,
                "meta": {
                    "fecha": fecha_export_str,
                    "alcance": ", ".join(alcances_cons),
                    "subproyecto": ", ".join(subs_cons),
                    "tipo_obra": ", ".join(tipos_cons),
                    "contrato": ", ".join(contratos_cons),
                },
                "total_contratos": total_c,
            }

    res_cons = st.session_state.get("consolidado_resultado")
    if res_cons and not res_cons["df_agrupado"].empty:
        df_agrupado = res_cons["df_agrupado"]
        df_detalle = res_cons["df_detalle"]
        df_rev_cons = res_cons.get("df_revisiones", pd.DataFrame())
        df_pen_cons = res_cons.get("df_pendientes", pd.DataFrame())
        agrup_actual = res_cons["agrupar_por"]
        meta_cons = res_cons["meta"]

        tot_s = int(df_agrupado["TOTAL"].sum())
        cer_s = int(df_agrupado["CERRADOS"].sum())
        anu_s = int(df_agrupado["ANULADOS"].sum())
        pen_s = int(df_agrupado["PENDIENTES"].sum())
        nrec_s = int(df_agrupado["NO RECIBIDOS"].sum()) if "NO RECIBIDOS" in df_agrupado.columns else 0
        base_doc_s = tot_s - anu_s
        av_doc_s = round((cer_s / base_doc_s * 100), 1) if base_doc_s > 0 else 0.0
        av_s = 0.0
        if not df_rev_cons.empty:
            fila_tot_rev = df_rev_cons[df_rev_cons["CARPETA"] == "TOTAL GENERAL"]
            if fila_tot_rev.empty:
                fila_tot_rev = df_rev_cons
            av_s = float(fila_tot_rev["AVANCE FÍSICO (%)"].iloc[0])

        ks1, ks2, ks3, ks4, ks5, ks6, ks7 = st.columns(7)
        ks1.metric("📄 Total", tot_s)
        ks2.metric("✅ Cerrados", cer_s)
        ks3.metric("🚫 Anulados", anu_s)
        ks4.metric("⏳ Pendientes", pen_s)
        ks5.metric("📭 No Recibidos", nrec_s)
        ks6.metric("📊 Avance Doc.", f"{av_doc_s:.1f}%")
        ks7.metric("📈 Avance Físico", f"{av_s:.1f}%")

        if not df_rev_cons.empty:
            with st.expander("📐 Cuadro Resumen Consolidado de Avance Físico por Revisiones (por Apartado)", expanded=True):
                st.dataframe(
                    _estilo_filas_subtotales_y_estado(df_rev_cons, None),
                    width="stretch",
                    hide_index=True,
                    column_config=obtener_config_columnas_porcentaje(df_rev_cons),
                )

        if not df_pen_cons.empty:
            with st.expander("👥 Tabla Resumen por Pendiente Por (por Apartado y Carpeta)", expanded=True):
                st.dataframe(
                    _estilo_filas_subtotales_y_estado(df_pen_cons, None),
                    width="stretch",
                    hide_index=True,
                )

        gc1, gc2 = st.columns(2)
        with gc1:
            fig_s = px.bar(
                df_agrupado,
                x=agrup_actual,
                y=["CERRADOS", "ANULADOS", "PENDIENTES", "NO RECIBIDOS"],
                barmode="stack",
                color_discrete_map={
                    "CERRADOS": "#28a745",
                    "ANULADOS": "#6c757d",
                    "PENDIENTES": "#ffc107",
                    "NO RECIBIDOS": "#94a3b8",
                },
                title=f"📊 Estado Documentario por {agrup_actual.title()}",
            )
            fig_s.update_layout(height=360, xaxis_title="", yaxis_title="Documentos")
            st.plotly_chart(fig_s, width="stretch", key="graf_cons_estado")
        with gc2:
            renderizar_grafico_avance_revisiones(
                df_rev_cons,
                clave_unica="consolidado_rev",
                titulo="📐 Avance Físico Consolidado por Revisiones",
            )

        st.markdown(f"#### 📋 Resumen Agrupado por {agrup_actual}")
        df_agrupado_vis, col_cfg_agrup = preparar_tabla_resumen_con_link_retraso(df_agrupado)
        st.dataframe(
            df_agrupado_vis,
            width="stretch",
            hide_index=True,
            column_config=col_cfg_agrup,
        )

        if not df_detalle.empty:
            df_det_vis, col_cfg_det = preparar_tabla_resumen_con_link_retraso(df_detalle)
            with st.expander("📂 Ver desglose por Apartado y Carpeta", expanded=False):
                st.dataframe(
                    _estilo_filas_subtotales_y_estado(df_det_vis, None),
                    width="stretch",
                    hide_index=True,
                    column_config=col_cfg_det,
                )

        nombre_archivo_cons = f"Consolidado_{agrup_actual}".replace(" ", "_")
        c_dl1, c_dl2 = st.columns(2)
        c_dl1.download_button(
            label="📥 Descargar Consolidado (Excel)",
            data=exportar_df_a_excel(df_agrupado, f"Consolidado Documentario - {agrup_actual}", meta_cons, RUTA_LOGO),
            file_name=f"{nombre_archivo_cons}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_cons_sub_xlsx",
            width="stretch",
        )
        c_dl2.download_button(
            label="📄 Descargar Consolidado (PDF)",
            data=exportar_df_a_pdf(df_agrupado, f"Consolidado Documentario - {agrup_actual}", meta_cons, RUTA_LOGO),
            file_name=f"{nombre_archivo_cons}.pdf",
            mime="application/pdf",
            key="dl_cons_sub_pdf",
            width="stretch",
        )
    else:
        st.info("Selecciona los filtros que deseas consolidar y haz clic en **✅ Aplicar** para generar el reporte.")

# --- 3. Reporte Global ---
elif modo_vista == "🌐 Reporte Global":
    st.subheader("🌐 Reporte Global de Contratos")
    clave_corte_global = f"{periodo_actual}_v{st.session_state.version_cache}_rev_v12"

    if st.session_state.get("reporte_global_corte") != clave_corte_global:
        items_glob = listar_carpetas_de_estructura(ESTRUCTURA_PROYECTOS)
        filas_glob = []
        dfs_glob_all = []
        total_items = len(items_glob)
        barra_g = st.progress(0, text="Cargando resumen global desde Supabase...")

        for idx, item_c in enumerate(items_glob, start=1):
            c_ctx = {
                "_alcance": item_c["alcance"],
                "_subproyecto": item_c["subproyecto"],
                "_tipo_obra": item_c["tipo_obra"],
                "_contrato": item_c["contrato"],
                "carpetas": [{
                    "carpeta": item_c["carpeta"],
                    "nombre_pestana": item_c["carpeta"],
                    "url": item_c["url"],
                    "longitud_maxima": item_c["longitud_maxima"],
                    "grupo_carpeta": item_c["grupo_carpeta"],
                    "cantidad_entregables": item_c["cantidad_entregables"],
                }],
                "urls_excluidas": item_c["urls_excluidas"],
                "campos_personalizados": item_c["config_sub"].get("campos_personalizados", {}),
                "id_campo_fecha": item_c["config_sub"].get("id_campo_fecha", "6011839"),
                "id_campo_pendiente": item_c["config_sub"].get("id_campo_pendiente", "6011840"),
            }
            paq = extraer_datos_contrato_completo(
                contrato_key=f"{item_c['contrato']}::{item_c['carpeta']}",
                info_contrato_tuple=_congelar_estructura(c_ctx),
                periodo_corte=periodo_actual,
                version_cache=st.session_state.version_cache,
            )
            cp = paq.get("col_pendiente", "PENDIENTE POR")
            df_full = paq.get("datos_completos", {}).get(item_c["carpeta"], pd.DataFrame())
            if df_full is not None and not df_full.empty:
                df_doc_meta = normalizar_columnas_mayusculas(df_full).copy()
                df_doc_meta["ALCANCE"] = item_c["alcance"]
                df_doc_meta["SUBPROYECTO"] = item_c["subproyecto"]
                df_doc_meta["TIPO_OBRA"] = item_c["tipo_obra"]
                df_doc_meta["CONTRATO"] = item_c["contrato"]
                df_doc_meta["APARTADO"] = item_c["grupo_carpeta"]
                df_doc_meta["CARPETA"] = item_c["carpeta"]
                dfs_glob_all.append(df_doc_meta)

            rk = construir_resumen_carpeta(
                df_full,
                cp,
                cantidad_entregables=item_c["cantidad_entregables"],
                es_cierre_documental=(item_c["grupo_carpeta"] == "CIERRE DOCUMENTAL"),
            )
            filas_glob.append({
                "ALCANCE": item_c["alcance"],
                "SUBPROYECTO": item_c["subproyecto"],
                "TIPO DE OBRA": item_c["tipo_obra"],
                "CONTRATO": item_c["contrato"],
                "APARTADO": item_c["grupo_carpeta"],
                "CARPETA": item_c["carpeta"],
                **rk,
            })
            barra_g.progress(idx / max(1, total_items), text=f"Cargando global: {idx}/{total_items} carpetas")

        barra_g.empty()
        df_concat_g = pd.concat(dfs_glob_all, ignore_index=True) if dfs_glob_all else pd.DataFrame()
        st.session_state["reporte_global_df"] = pd.DataFrame(filas_glob)
        st.session_state["reporte_global_docs_df"] = df_concat_g
        st.session_state["reporte_global_corte"] = clave_corte_global

    df_glob_base = st.session_state.get("reporte_global_df", pd.DataFrame())
    df_docs_base = st.session_state.get("reporte_global_docs_df", pd.DataFrame())

    if not df_glob_base.empty:
        st.markdown("#### 🔍 Filtros del Reporte Global")
        fg1, fg2, fg3, fg4 = st.columns(4)

        alc_opts = sorted(df_glob_base["ALCANCE"].dropna().unique().tolist(), key=lambda x: str(x).upper())
        f_alc = fg1.multiselect("📌 Alcance", alc_opts, default=[], placeholder="Todos", key="glob_f_alc")
        df_tmp = df_glob_base[df_glob_base["ALCANCE"].isin(f_alc)] if f_alc else df_glob_base

        sub_opts = sorted(df_tmp["SUBPROYECTO"].dropna().unique().tolist(), key=lambda x: str(x).upper())
        f_sub = fg2.multiselect("🏗️ Subproyecto", sub_opts, default=[], placeholder="Todos", key="glob_f_sub")
        df_tmp = df_tmp[df_tmp["SUBPROYECTO"].isin(f_sub)] if f_sub else df_tmp

        tipo_opts = sorted(df_tmp["TIPO DE OBRA"].dropna().unique().tolist(), key=lambda x: str(x).upper())
        f_tipo = fg3.multiselect("🔧 Tipo de Obra", tipo_opts, default=[], placeholder="Todos", key="glob_f_tipo")
        df_tmp = df_tmp[df_tmp["TIPO DE OBRA"].isin(f_tipo)] if f_tipo else df_tmp

        cont_opts = sorted(df_tmp["CONTRATO"].dropna().unique().tolist(), key=lambda x: str(x).upper())
        f_cont = fg4.multiselect("📄 Contrato", cont_opts, default=[], placeholder="Todos", key="glob_f_cont")
        df_tmp = df_tmp[df_tmp["CONTRATO"].isin(f_cont)] if f_cont else df_tmp

        fg5, fg6 = st.columns(2)
        apar_opts = sorted(df_tmp["APARTADO"].dropna().unique().tolist(), key=lambda x: str(x).upper())
        f_apar = fg5.multiselect("🏁 Apartado", apar_opts, default=[], placeholder="Todos (Operativas y Cierre)", key="glob_f_apar")
        df_tmp = df_tmp[df_tmp["APARTADO"].isin(f_apar)] if f_apar else df_tmp

        carp_opts = sorted(df_tmp["CARPETA"].dropna().unique().tolist(), key=lambda x: str(x).upper())
        f_carp = fg6.multiselect("📂 Carpeta", carp_opts, default=[], placeholder="Todas", key="glob_f_carp")
        df_glob = df_tmp[df_tmp["CARPETA"].isin(f_carp)].copy() if f_carp else df_tmp.copy()

        df_docs_f = df_docs_base.copy()
        if not df_docs_f.empty:
            if f_alc:
                df_docs_f = df_docs_f[df_docs_f["ALCANCE"].isin(f_alc)]
            if f_sub:
                df_docs_f = df_docs_f[df_docs_f["SUBPROYECTO"].isin(f_sub)]
            if f_tipo:
                df_docs_f = df_docs_f[df_docs_f["TIPO_OBRA"].isin(f_tipo)]
            if f_cont:
                df_docs_f = df_docs_f[df_docs_f["CONTRATO"].isin(f_cont)]
            if f_apar:
                df_docs_f = df_docs_f[df_docs_f["APARTADO"].isin(f_apar)]
            if f_carp:
                df_docs_f = df_docs_f[df_docs_f["CARPETA"].isin(f_carp)]

        no_rec_glob = int(df_glob["NO RECIBIDOS"].sum()) if (not df_glob.empty and "NO RECIBIDOS" in df_glob.columns) else 0
        ent_map_glob = {}
        ap_map_glob = {}
        if not df_glob.empty:
            for (ap_n, c_n), g_c in df_glob.groupby(["APARTADO", "CARPETA"]):
                ap_map_glob[c_n] = ap_n
                if int(g_c["NO RECIBIDOS"].sum()) > 0:
                    ent_map_glob[c_n] = int(g_c["TOTAL"].sum() - g_c["ANULADOS"].sum())

        df_rev_glob = construir_resumen_avance_revisiones(
            df_docs_f,
            no_recibidos_extra=no_rec_glob,
            entregables_por_carpeta=ent_map_glob,
            apartados_por_carpeta=ap_map_glob,
        )
        df_pen_glob = construir_tabla_resumen_pendiente_por_carpeta(
            df_docs_f,
            no_recibidos_extra=no_rec_glob,
            entregables_por_carpeta=ent_map_glob,
            apartados_por_carpeta=ap_map_glob,
        )

        if df_glob.empty:
            st.warning("No hay registros para los filtros seleccionados.")
        else:
            tot_g = int(df_glob["TOTAL"].sum())
            cer_g = int(df_glob["CERRADOS"].sum())
            anu_g = int(df_glob["ANULADOS"].sum())
            pen_g = int(df_glob["PENDIENTES"].sum())
            base_doc_g = tot_g - anu_g
            av_doc_g = round((cer_g / base_doc_g * 100), 1) if base_doc_g > 0 else 0.0
            av_g = 0.0
            if not df_rev_glob.empty:
                fila_t = df_rev_glob[df_rev_glob["CARPETA"] == "TOTAL GENERAL"]
                if fila_t.empty:
                    fila_t = df_rev_glob
                av_g = float(fila_t["AVANCE FÍSICO (%)"].iloc[0])

            kg1, kg2, kg3, kg4, kg5, kg6, kg7 = st.columns(7)
            kg1.metric("📄 Total Global", tot_g)
            kg2.metric("✅ Cerrados", cer_g)
            kg3.metric("🚫 Anulados", anu_g)
            kg4.metric("⏳ Pendientes", pen_g)
            kg5.metric("📭 No Recibidos", no_rec_glob)
            kg6.metric("📊 Avance Doc.", f"{av_doc_g:.1f}%")
            kg7.metric("📈 Avance Físico", f"{av_g:.1f}%")

            gg1, gg2 = st.columns(2)
            with gg1:
                eje_x_glob = "CONTRATO" if (len(f_sub) == 1 or len(f_cont) > 0) else "SUBPROYECTO"
                df_graf_g = df_glob.groupby(eje_x_glob, as_index=False)[["CERRADOS", "ANULADOS", "PENDIENTES", "NO RECIBIDOS"]].sum()
                fig_g = px.bar(
                    df_graf_g,
                    x=eje_x_glob,
                    y=["CERRADOS", "ANULADOS", "PENDIENTES", "NO RECIBIDOS"],
                    barmode="stack",
                    color_discrete_map={
                        "CERRADOS": "#28a745",
                        "ANULADOS": "#6c757d",
                        "PENDIENTES": "#ffc107",
                        "NO RECIBIDOS": "#94a3b8",
                    },
                    title=f"📊 Estado Documentario Global por {eje_x_glob.title()}",
                )
                fig_g.update_layout(height=360, xaxis_title="", yaxis_title="Documentos")
                st.plotly_chart(fig_g, width="stretch", key="graf_glob_proy")
            with gg2:
                renderizar_grafico_avance_revisiones(
                    df_rev_glob,
                    clave_unica="global_rev",
                    titulo="📐 Avance Físico Global por Revisiones (por Carpeta)",
                )

            if not df_rev_glob.empty:
                with st.expander("📐 Cuadro Resumen Global de Avance Físico por Revisiones (por Apartado)", expanded=True):
                    st.dataframe(
                        _estilo_filas_subtotales_y_estado(df_rev_glob, None),
                        width="stretch",
                        hide_index=True,
                        column_config=obtener_config_columnas_porcentaje(df_rev_glob),
                    )

            if not df_pen_glob.empty:
                with st.expander("👥 Tabla Resumen Global por Pendiente Por (por Apartado y Carpeta)", expanded=True):
                    st.dataframe(
                        _estilo_filas_subtotales_y_estado(df_pen_glob, None),
                        width="stretch",
                        hide_index=True,
                    )

            df_glob_tabular = formatear_tabla_tabular(
                df_glob,
                ["ALCANCE", "SUBPROYECTO", "TIPO DE OBRA", "CONTRATO", "APARTADO"],
            )
            df_glob_vis, col_cfg_glob = preparar_tabla_resumen_con_link_retraso(df_glob_tabular)
            st.dataframe(
                df_glob_vis,
                width="stretch",
                hide_index=True,
                column_config=col_cfg_glob,
            )

            meta_glob_export = {
                "fecha": fecha_export_str,
                "alcance": ", ".join(f_alc) if f_alc else "Todos",
                "subproyecto": ", ".join(f_sub) if f_sub else "Todos",
                "tipo_obra": ", ".join(f_tipo) if f_tipo else "Todos",
                "contrato": ", ".join(f_cont) if f_cont else "Todos",
            }

            c_gdl1, c_gdl2, c_gdl3 = st.columns(3)
            c_gdl1.download_button(
                label="📥 Descargar Reporte Global (Excel)",
                data=exportar_df_a_excel(df_glob_tabular, "Reporte Global", meta_glob_export, RUTA_LOGO),
                file_name="Reporte_Global_ACC.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_global_xlsx",
                width="stretch",
            )
            c_gdl2.download_button(
                label="📄 Descargar Tabla Global (PDF)",
                data=exportar_df_a_pdf(df_glob_tabular, "Reporte Global", meta_glob_export, RUTA_LOGO),
                file_name="Reporte_Global_ACC.pdf",
                mime="application/pdf",
                key="dl_global_pdf",
                width="stretch",
            )
            if c_gdl3.button("📑 Generar Reporte Ejecutivo (PDF)", type="primary", width="stretch", key="btn_gen_ejecutivo"):
                with st.spinner("Generando Reporte Ejecutivo en PDF..."):
                    meta_ej = {
                        "fecha": fecha_export_str,
                        "corte": periodo_actual,
                    }
                    st.session_state["pdf_ejecutivo_bytes"] = exportar_reporte_ejecutivo_pdf(
                        df_glob=df_glob,
                        df_docs=df_docs_f,
                        metadata=meta_ej,
                        ruta_logo=RUTA_LOGO,
                    )
                    st.session_state["pdf_ejecutivo_corte"] = f"{periodo_actual}_{hash((tuple(f_alc), tuple(f_sub), tuple(f_tipo), tuple(f_cont), tuple(f_apar), tuple(f_carp)))}"

            clave_ej_actual = f"{periodo_actual}_{hash((tuple(f_alc), tuple(f_sub), tuple(f_tipo), tuple(f_cont), tuple(f_apar), tuple(f_carp)))}"
            if st.session_state.get("pdf_ejecutivo_bytes") and st.session_state.get("pdf_ejecutivo_corte") == clave_ej_actual:
                st.download_button(
                    label="⬇️ Descargar Reporte Ejecutivo (PDF Listo)",
                    data=st.session_state["pdf_ejecutivo_bytes"],
                    file_name=f"Reporte_Ejecutivo_SHP_{periodo_actual}.pdf",
                    mime="application/pdf",
                    key="dl_ejecutivo_pdf",
                    width="stretch",
                )
    else:
        st.info("No hay contratos configurados o datos disponibles para el corte actual.")

# --- 4. Constructor Dinámico de Reporte Personalizado ---
elif modo_vista == "🛠️ Constructor Dinámico":
    st.subheader(f"🛠️ Constructor Dinámico de Reporte Personalizado - {contrato_sel}")
    if datos_completos:
        carpetas_disp = list(datos_completos.keys())
        carpetas_sel = st.multiselect(
            "Selecciona carpetas",
            carpetas_disp,
            default=carpetas_disp[:1] if carpetas_disp else [],
            key="pers_carpetas",
        )
        if carpetas_sel:
            dfs_unidos = []
            for cp_nom in carpetas_sel:
                df_tmp = normalizar_columnas_mayusculas(datos_completos[cp_nom])
                if "CARPETA" not in df_tmp.columns:
                    df_tmp["CARPETA"] = cp_nom
                dfs_unidos.append(df_tmp)
            df_base_pers = pd.concat(dfs_unidos, ignore_index=True)

            cols_disp = list(df_base_pers.columns)
            default_cols = [c for c in ORDEN_COLUMNAS_DASHBOARD if c in cols_disp] or cols_disp[:6]
            campos_sel = st.multiselect(
                "Selecciona campos para el reporte",
                cols_disp,
                default=default_cols,
                key="pers_campos",
            )

            if campos_sel:
                df_pers_final = df_base_pers[campos_sel].copy()
                df_pers_disp, col_cfg_p = preparar_df_con_links(df_pers_final, df_base_pers)
                st.dataframe(
                    estilizar_tabla_streamlit(df_pers_disp, col_pendiente),
                    width="stretch",
                    hide_index=True,
                    column_config=col_cfg_p,
                )

                c_pbtn1, c_pbtn2 = st.columns(2)
                with c_pbtn1:
                    excel_pers = exportar_df_a_excel(
                        df_pers_final,
                        f"Reporte Dinámico - {contrato_sel}",
                        metadata_base,
                        RUTA_LOGO,
                        col_pendiente if resolver_col_pendiente(df_pers_final, col_pendiente) else None,
                    )
                    st.download_button(
                        label="📥 Descargar Reporte Dinámico (Excel)",
                        data=excel_pers,
                        file_name=f"Reporte_Dinamico_{contrato_sel.replace(' ', '_')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="btn_descarga_pers_xlsx",
                        width="stretch",
                    )

                with c_pbtn2:
                    pdf_pers = exportar_df_a_pdf(
                        df_pers_final,
                        f"Reporte Dinámico - {contrato_sel}",
                        metadata_base,
                        RUTA_LOGO,
                        col_pendiente if resolver_col_pendiente(df_pers_final, col_pendiente) else None,
                    )
                    st.download_button(
                        label="📄 Descargar Reporte Dinámico (PDF)",
                        data=pdf_pers,
                        file_name=f"Reporte_Dinamico_{contrato_sel.replace(' ', '_')}.pdf",
                        mime="application/pdf",
                        key="btn_descarga_pers_pdf",
                        width="stretch",
                    )
            else:
                st.warning("Selecciona al menos un campo para generar la vista previa y exportar.")
        else:
            st.info("Selecciona al menos una carpeta para explorar los campos disponibles.")
    else:
        st.info("No hay datos extendidos disponibles para este contrato.")
