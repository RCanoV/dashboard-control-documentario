import os
import re
import json
import time
import base64
import zipfile
import urllib.parse
import smtplib
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage

import requests
import pandas as pd
import numpy as np

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

import openpyxl
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Font, PatternFill, Alignment

from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.platypus import Image as RLImage

from modulo_acc import (
    SESION_HTTP,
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

try:
    from modulo_bd import bd_disponible, guardar_documentos_bd, cargar_documentos_bd
except Exception:
    bd_disponible = lambda: False
    guardar_documentos_bd = lambda *args, **kwargs: 0
    cargar_documentos_bd = lambda *args, **kwargs: pd.DataFrame()

CLIENT_ID = os.environ["CLIENT_ID"]
CLIENT_SECRET = os.environ["CLIENT_SECRET"]
SMTP_SERVER = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))
SMTP_USER = os.environ.get("SMTP_USER", "neocano@gmail.com")
SMTP_PASS = os.environ.get("SMTP_PASS", "")
REPLY_TO_CORREO = "rcano@shp.pe"

RUTA_LOGO = "logoshp.jpeg"
RUTA_ESTADO_LONGITUDES = "estado_longitudes_acc.json"
DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]


def corresponde_ejecutar_ahora(reporte: dict, ahora_peru: datetime, tolerancia_minutos: int = 55) -> bool:
    if not reporte.get("activo", True):
        return False
    if os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch":
        return True

    dia_actual = DIAS_ES[ahora_peru.weekday()]
    dias_conf = reporte.get("dias_semana", DIAS_ES)
    if dia_actual not in dias_conf:
        return False

    horas_conf = reporte.get("horarios", [])
    minutos_actuales = ahora_peru.hour * 60 + ahora_peru.minute

    for h_str in horas_conf:
        try:
            hh, mm = map(int, str(h_str).strip().split(":"))
            minutos_conf = hh * 60 + mm
            diferencia = minutos_actuales - minutos_conf
            if -5 <= diferencia <= tolerancia_minutos:
                return True
        except ValueError:
            continue

    return False


def _parsear_longitud_segura(valor, defecto: int = 10) -> int:
    if valor is None or isinstance(valor, bool):
        return defecto
    try:
        num = int(float(str(valor).strip()))
        return num if num > 0 else defecto
    except (ValueError, TypeError):
        return defecto


def _parsear_entregables_seguro(valor) -> int:
    if valor is None or isinstance(valor, bool):
        return 0
    try:
        num = int(float(str(valor).strip()))
        return num if num > 0 else 0
    except (ValueError, TypeError):
        return 0


def _cargar_mapa_estructura_local(ruta_json: str = "estructura_proyectos.json") -> dict:
    mapa_por_url = {}
    if not os.path.exists(ruta_json):
        return mapa_por_url

    try:
        with open(ruta_json, "r", encoding="utf-8") as f:
            raw = f.read().strip()
            est = json.loads(raw) if raw else {}
    except Exception as e:
        print(f"⚠️ No se pudo leer {ruta_json}: {e}")
        return mapa_por_url

    if not isinstance(est, dict):
        return mapa_por_url

    for alcance, subs in est.items():
        if not isinstance(subs, dict):
            continue
        for sub, obras in subs.items():
            if sub == "config" or not isinstance(obras, dict):
                continue
            cfg_sub = obras.get("config", {}) if isinstance(obras.get("config"), dict) else {}
            for obra, contratos in obras.items():
                if obra == "config" or not isinstance(contratos, dict):
                    continue
                for contrato, info in contratos.items():
                    if not isinstance(info, dict):
                        continue
                    for clave_lista, grupo in (("carpetas_config", "OPERATIVA"), ("carpetas_cierre", "CIERRE DOCUMENTAL")):
                        carpetas = info.get(clave_lista) or ([] if clave_lista == "carpetas_cierre" else info.get("carpetas", []))
                        if not isinstance(carpetas, list):
                            continue
                        for c in carpetas:
                            if not isinstance(c, dict):
                                continue
                            u = str(c.get("url", "")).strip()
                            nom = str(c.get("nombre") or c.get("carpeta") or "").strip()
                            if u:
                                mapa_por_url[u] = {
                                    "alcance": str(alcance).strip(),
                                    "subproyecto": str(sub).strip(),
                                    "tipo_obra": str(obra).strip(),
                                    "contrato": str(contrato).strip(),
                                    "carpeta": nom,
                                    "grupo_carpeta": grupo,
                                    "longitud_maxima": _parsear_longitud_segura(c.get("longitud_maxima"), 10),
                                    "cantidad_entregables": _parsear_entregables_seguro(c.get("cantidad_entregables")),
                                    "config_sub": cfg_sub,
                                    "urls_excluidas": info.get("urls_excluidas", []),
                                    "ruta_guardado_local": info.get("ruta_guardado_local", ""),
                                }
    return mapa_por_url


def _cargar_estado_longitudes_github() -> tuple[dict, str | None]:
    repo = os.getenv("GITHUB_REPOSITORY", "rcanov/dashboard-control-documentario")
    token = os.getenv("GITHUB_TOKEN", "").strip()
    if token:
        url = f"https://api.github.com/repos/{repo}/contents/{RUTA_ESTADO_LONGITUDES}"
        headers = {"Authorization": f"token {token}", "Accept": "application/vnd.github.v3+json"}
        try:
            r = SESION_HTTP.get(url, headers=headers, timeout=15)
            if r.status_code == 200:
                data = r.json()
                sha = data.get("sha")
                txt = base64.b64decode(data.get("content", "")).decode("utf-8").strip()
                return (json.loads(txt) if txt else {}), sha
        except Exception:
            pass

    if os.path.exists(RUTA_ESTADO_LONGITUDES):
        try:
            with open(RUTA_ESTADO_LONGITUDES, "r", encoding="utf-8") as f:
                return json.loads(f.read().strip() or "{}"), None
        except Exception:
            pass
    return {}, None


def _guardar_estado_longitudes_github(estado: dict, sha: str | None = None):
    try:
        with open(RUTA_ESTADO_LONGITUDES, "w", encoding="utf-8") as f:
            json.dump(estado, f, indent=2, ensure_ascii=False)
    except Exception:
        pass

    repo = os.getenv("GITHUB_REPOSITORY", "rcanov/dashboard-control-documentario")
    token = os.getenv("GITHUB_TOKEN", "").strip()
    if not token:
        return

    url = f"https://api.github.com/repos/{repo}/contents/{RUTA_ESTADO_LONGITUDES}"
    headers = {"Authorization": f"token {token}", "Accept": "application/vnd.github.v3+json"}
    b64 = base64.b64encode(json.dumps(estado, indent=2, ensure_ascii=False).encode("utf-8")).decode("utf-8")
    payload = {
        "message": "Actualizar registro de longitudes de carpetas ACC",
        "content": b64,
    }
    if sha:
        payload["sha"] = sha
    try:
        SESION_HTTP.put(url, headers=headers, json=payload, timeout=20)
    except Exception as e:
        print(f"⚠️ No se pudo persistir {RUTA_ESTADO_LONGITUDES} en GitHub: {e}")


def aplicar_condiciones_filtro(df: pd.DataFrame, condiciones: list) -> pd.DataFrame:
    if df.empty or not condiciones:
        return df

    mask_final = None
    for cond in condiciones:
        logica = str(cond.get("logica", "Y (AND)")).strip().upper()
        campo = cond.get("campo")
        op = cond.get("operador")
        val = str(cond.get("valor", "")).strip()

        if campo == "DIAS_TRANSCURRIDOS" and "DIAS_TRANSCURRIDOS" not in df.columns and "DIAS" in df.columns:
            campo = "DIAS"
        if campo not in df.columns and str(campo).upper() in df.columns:
            campo = str(campo).upper()
        if campo not in df.columns:
            continue

        serie_str = df[campo].astype(str).str.strip()
        mask_actual = None

        if op == "igual a":
            mask_actual = serie_str.str.lower() == val.lower()
        elif op == "diferente de":
            mask_actual = serie_str.str.lower() != val.lower()
        elif op == "está en (lista)":
            lista_vals = [v.strip().lower() for v in val.split(",") if v.strip()]
            mask_actual = serie_str.str.lower().isin(lista_vals)
        elif op == "no está en (lista)":
            lista_vals = [v.strip().lower() for v in val.split(",") if v.strip()]
            mask_actual = ~serie_str.str.lower().isin(lista_vals)
        elif op == "contiene":
            mask_actual = serie_str.str.lower().str.contains(val.lower(), na=False)
        elif op == "no contiene":
            mask_actual = ~serie_str.str.lower().str.contains(val.lower(), na=False)
        elif op in ["mayor que", "menor que"]:
            serie_num = pd.to_numeric(df[campo], errors="coerce")
            try:
                val_num = float(val)
                mask_actual = (serie_num > val_num) if op == "mayor que" else (serie_num < val_num)
            except ValueError:
                continue

        if mask_actual is None:
            continue

        if mask_final is None:
            mask_final = mask_actual
        elif "OR" in logica or logica.startswith("O "):
            mask_final = mask_final | mask_actual
        else:
            mask_final = mask_final & mask_actual

    return df[mask_final].copy() if mask_final is not None else df


def construir_tabla_resumen_pendiente_por_carpeta(
    df_full: pd.DataFrame,
    col_pendiente: str = "PENDIENTE POR",
    no_recibidos_extra: int = 0,
    entregables_por_carpeta: dict | None = None,
    apartados_por_carpeta: dict | None = None,
) -> pd.DataFrame:
    """Cuadro resumen de PENDIENTE POR subdividido por APARTADO y CARPETA con subtotales y total general."""
    ent_map = entregables_por_carpeta or {}
    ap_map = apartados_por_carpeta or {}
    n_norec = max(0, int(no_recibidos_extra or 0))

    if (df_full is None or df_full.empty) and not ent_map and n_norec == 0:
        return pd.DataFrame(columns=["APARTADO", "CARPETA", "TOTAL"])

    df_src = pd.DataFrame()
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


def construir_resumen_ejecutivo(hojas_info: list):
    roles_detectados = []
    for info in hojas_info:
        df_full = info["df_full"]
        col_pen = resolver_col_pendiente(df_full, info["col_pendiente"])
        if col_pen:
            mask_excl = obtener_mascara_anulados_o_rechazados(df_full, col_pen)
            mask_cerr = obtener_mascara_cerrados(df_full, col_pen)
            vals = df_full.loc[~(mask_excl | mask_cerr), col_pen].astype(str).str.strip().str.upper().unique()
            for v in vals:
                if v and v not in ["CERRADO", "ANULADO", "RECHAZADO", "NAN", "NAT", "NONE", "NULL", ""] and v not in roles_detectados:
                    roles_detectados.append(v)

    filas_resumen = []
    total_global = 0
    cerrados_global = 0
    anulados_global = 0
    norec_global = 0
    dfs_todos = []
    ent_por_carpeta = {}
    ap_por_carpeta = {}

    multi_contrato = len({h["metadatos"]["contrato"] for h in hojas_info}) > 1

    for info in hojas_info:
        df_full = info["df_full"].copy()
        meta = info["metadatos"]
        grupo_c = str(meta.get("grupo_carpeta", "OPERATIVA")).strip() or "OPERATIVA"
        carp_label = f"{meta['contrato']} - {meta['carpeta']}" if multi_contrato else meta["carpeta"]
        ap_por_carpeta[carp_label] = grupo_c

        if not df_full.empty:
            df_full["CARPETA"] = carp_label
            df_full["APARTADO"] = grupo_c
            dfs_todos.append(df_full)

        col_pen = resolver_col_pendiente(df_full, info["col_pendiente"])
        cant_esp = _parsear_entregables_seguro(info.get("cantidad_entregables", 0))
        if grupo_c == "CIERRE DOCUMENTAL" and cant_esp == 0 and df_full.empty:
            cant_esp = 1

        if cant_esp > 0:
            ent_por_carpeta[carp_label] = ent_por_carpeta.get(carp_label, 0) + cant_esp

        encontrados_carp = len(df_full)
        mask_excl = obtener_mascara_anulados_o_rechazados(df_full, info["col_pendiente"])
        mask_cerr_puros = obtener_mascara_cerrados(df_full, info["col_pendiente"]) & (~mask_excl)

        anulados_carp = int(mask_excl.sum())
        cerrados_carp = int(mask_cerr_puros.sum())
        pendientes_carp = max(0, encontrados_carp - cerrados_carp - anulados_carp)

        validos_recibidos = cerrados_carp + pendientes_carp
        norec_carp = max(0, cant_esp - validos_recibidos) if cant_esp > 0 else 0
        total_carp = cerrados_carp + anulados_carp + pendientes_carp + norec_carp

        fila = {
            "Contrato": meta["contrato"],
            "Apartado": grupo_c,
            "Carpeta": meta["carpeta"],
            "Cerrados": cerrados_carp,
            "Anulados": anulados_carp,
        }

        if col_pen:
            estados_abiertos = df_full.loc[~(mask_cerr_puros | mask_excl), col_pen].astype(str).str.strip().str.upper()
            for rol in roles_detectados:
                fila[rol.title()] = int((estados_abiertos == rol).sum())

            df_abiertos = df_full[~(mask_cerr_puros | mask_excl)].copy()
            if not df_abiertos.empty and "DIAS" in df_abiertos.columns:
                df_abiertos["DIAS_NUM"] = pd.to_numeric(df_abiertos["DIAS"], errors="coerce").fillna(0)
                if df_abiertos["DIAS_NUM"].max() > 0:
                    idx_max = df_abiertos["DIAS_NUM"].idxmax()
                    cod = str(df_abiertos.loc[idx_max, "CODIGO"]) if "CODIGO" in df_abiertos.columns else "Doc"
                    dias_max = int(df_abiertos.loc[idx_max, "DIAS_NUM"])
                    resp = str(df_abiertos.loc[idx_max, col_pen]).strip()
                    fila["Mayor Retraso"] = f"{cod} ({dias_max} d) [{resp}]"
                else:
                    fila["Mayor Retraso"] = "Sin retrasos"
            else:
                fila["Mayor Retraso"] = "Sin recibidos" if (encontrados_carp == 0 and norec_carp > 0) else "Sin pendientes"
        else:
            for rol in roles_detectados:
                fila[rol.title()] = 0
            fila["Mayor Retraso"] = "Sin recibidos" if (encontrados_carp == 0 and norec_carp > 0) else "N/A"

        base_valida_carp = total_carp - anulados_carp
        av_doc_carp = round((cerrados_carp / base_valida_carp * 100), 1) if base_valida_carp > 0 else 0.0

        av_validos = pd.to_numeric(df_full.get("AVANCE_FISICO", pd.Series(dtype=float)), errors="coerce").dropna()
        denom_fis_carp = len(av_validos) + norec_carp
        av_fisico_carp = round(float(av_validos.sum()) / denom_fis_carp, 1) if denom_fis_carp > 0 else 0.0

        fila["No Recibidos"] = norec_carp
        fila["Total"] = total_carp
        fila["Avance Doc. (%)"] = f"{av_doc_carp:.1f}%"
        fila["Avance Físico (%)"] = f"{av_fisico_carp:.1f}%"

        total_global += total_carp
        cerrados_global += cerrados_carp
        anulados_global += anulados_carp
        norec_global += norec_carp
        filas_resumen.append(fila)

    roles_cols = [r.title() for r in roles_detectados]
    orden_res = (
        ["Contrato", "Apartado", "Carpeta", "Cerrados", "Anulados"]
        + roles_cols
        + ["No Recibidos", "Total", "Avance Doc. (%)", "Avance Físico (%)", "Mayor Retraso"]
    )
    df_resumen = pd.DataFrame(filas_resumen)[orden_res]

    pendientes_global = max(0, total_global - cerrados_global - anulados_global - norec_global)
    base_valida_global = total_global - anulados_global
    avance_doc_global = round((cerrados_global / base_valida_global * 100), 1) if base_valida_global > 0 else 0.0

    df_concat_global = pd.concat(dfs_todos, ignore_index=True) if dfs_todos else pd.DataFrame()
    av_glob_serie = pd.to_numeric(df_concat_global.get("AVANCE_FISICO", pd.Series(dtype=float)), errors="coerce").dropna()
    denom_fis_global = len(av_glob_serie) + norec_global
    avance_fisico_global = round(float(av_glob_serie.sum()) / denom_fis_global, 1) if denom_fis_global > 0 else 0.0

    df_resumen_revisiones = construir_resumen_avance_revisiones(
        df_concat_global,
        no_recibidos_extra=norec_global,
        entregables_por_carpeta=ent_por_carpeta,
        apartados_por_carpeta=ap_por_carpeta,
    )
    df_resumen_pendientes = construir_tabla_resumen_pendiente_por_carpeta(
        df_concat_global,
        no_recibidos_extra=norec_global,
        entregables_por_carpeta=ent_por_carpeta,
        apartados_por_carpeta=ap_por_carpeta,
    )

    kpis = {
        "total": total_global,
        "cerrados": cerrados_global,
        "anulados": anulados_global,
        "pendientes": pendientes_global,
        "no_recibidos": norec_global,
        "avance_doc": f"{avance_doc_global:.1f}%",
        "avance": f"{avance_fisico_global:.1f}%",
    }
    return df_resumen, roles_cols, kpis, df_resumen_revisiones, df_resumen_pendientes


def construir_resumen_por_estado(hojas_info: list) -> pd.DataFrame:
    estados_set = set()
    tiene_norec = False
    for info in hojas_info:
        df_full = info["df_full"]
        meta = info["metadatos"]
        cant_esp = _parsear_entregables_seguro(info.get("cantidad_entregables", 0))
        if meta.get("grupo_carpeta") == "CIERRE DOCUMENTAL" and cant_esp == 0 and df_full.empty:
            cant_esp = 1
        if cant_esp > 0:
            tiene_norec = True
        if "ESTADO" in df_full.columns:
            s = df_full["ESTADO"].fillna("").astype(str).str.strip().str.upper()
            s = s.replace({"": "SIN ESTADO", "NAN": "SIN ESTADO", "NONE": "SIN ESTADO", "NULL": "SIN ESTADO"})
            estados_set.update(s.unique())

    if tiene_norec:
        estados_set.add("NO RECIBIDOS")

    estados_ord = sorted(estados_set)
    filas = []
    for info in hojas_info:
        df_full = info["df_full"]
        meta = info["metadatos"]
        cant_esp = _parsear_entregables_seguro(info.get("cantidad_entregables", 0))
        if meta.get("grupo_carpeta") == "CIERRE DOCUMENTAL" and cant_esp == 0 and df_full.empty:
            cant_esp = 1
        mask_excl = obtener_mascara_anulados_o_rechazados(df_full, info["col_pendiente"])
        validos_rec = len(df_full) - int(mask_excl.sum())
        norec_c = max(0, cant_esp - validos_rec) if cant_esp > 0 else 0

        fila = {
            "Contrato": meta["contrato"],
            "Apartado": meta.get("grupo_carpeta", "OPERATIVA"),
            "Carpeta": meta["carpeta"],
        }
        if "ESTADO" in df_full.columns:
            s = df_full["ESTADO"].fillna("").astype(str).str.strip().str.upper()
            s = s.replace({"": "SIN ESTADO", "NAN": "SIN ESTADO", "NONE": "SIN ESTADO", "NULL": "SIN ESTADO"})
            conteos = s.value_counts().to_dict()
        else:
            conteos = {}
        if norec_c > 0:
            conteos["NO RECIBIDOS"] = int(conteos.get("NO RECIBIDOS", 0)) + norec_c

        for est in estados_ord:
            fila[est.title()] = int(conteos.get(est, 0))
        fila["Total"] = int(len(df_full) + norec_c)
        filas.append(fila)

    return pd.DataFrame(filas)


def generar_grafico_resumen(
    df_resumen: pd.DataFrame,
    roles_cols: list,
    ruta_img: str,
    df_resumen_revisiones: pd.DataFrame = None,
):
    if df_resumen.empty:
        return None

    tiene_rev = df_resumen_revisiones is not None and not df_resumen_revisiones.empty
    if tiene_rev:
        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13.5, 4.0), gridspec_kw={"width_ratios": [1.15, 1.15]})
    else:
        fig, ax1 = plt.subplots(figsize=(9, 3.4))
        ax2 = None

    etiquetas = [
        f"{row['Contrato'][:14]} - {row['Carpeta']}" if len(df_resumen["Contrato"].unique()) > 1 else str(row["Carpeta"])
        for _, row in df_resumen.iterrows()
    ]
    columnas_graf = ["Cerrados", "Anulados"] + roles_cols + ["No Recibidos"]
    colores_paleta = ["#28a745", "#6c757d", "#ffc107", "#dc3545", "#007bff", "#6f42c1", "#17a2b8", "#94a3b8"]

    x = np.arange(len(etiquetas))
    acumulado = np.zeros(len(etiquetas))

    for i, col in enumerate(columnas_graf):
        if col not in df_resumen.columns:
            continue
        valores = pd.to_numeric(df_resumen[col], errors="coerce").fillna(0).values
        if valores.sum() == 0 and col == "No Recibidos":
            continue
        ax1.bar(x, valores, bottom=acumulado, label=col, color=colores_paleta[i % len(colores_paleta)], width=0.55)
        acumulado += valores

    ax1.set_title("Estado Documentario por Carpeta y Responsable", fontsize=10, fontweight="bold", color="#1A365D")
    ax1.set_xticks(x)
    ax1.set_xticklabels(etiquetas, rotation=18, ha="right", fontsize=8)
    ax1.set_ylabel("Cantidad de Documentos", fontsize=8)
    ax1.grid(axis="y", linestyle="--", alpha=0.4)
    ax1.legend(fontsize=7.5, loc="upper right")

    if ax2 is not None:
        df_rev_plot = df_resumen_revisiones[
            (~df_resumen_revisiones["CARPETA"].astype(str).str.startswith("SUBTOTAL", na=False))
            & (df_resumen_revisiones["CARPETA"] != "TOTAL GENERAL")
        ].copy()
        etiquetas_rev = [str(c) for c in df_rev_plot["CARPETA"]]
        x2 = np.arange(len(etiquetas_rev))
        acum2 = np.zeros(len(etiquetas_rev))

        series_rev = [
            ("LITERAL (65%)", "Literal (65%)", "#f59e0b"),
            ("NUM. ABIERTA (95%)", "Num. Abierta (95%)", "#3b82f6"),
            ("NUM. CERRADA (100%)", "Num. Cerrada (100%)", "#10b981"),
            ("NO RECIBIDOS (0%)", "No Recib. (0%)", "#94a3b8"),
            ("EXCLUIDOS (N/A)", "Excluidos (N/A)", "#6b7280"),
        ]
        for col_r, lbl_r, color_r in series_rev:
            if col_r not in df_rev_plot.columns:
                continue
            vals_r = pd.to_numeric(df_rev_plot[col_r], errors="coerce").fillna(0).values
            if vals_r.sum() == 0 and col_r in ("NO RECIBIDOS (0%)", "EXCLUIDOS (N/A)"):
                continue
            ax2.bar(x2, vals_r, bottom=acum2, label=lbl_r, color=color_r, width=0.55)
            acum2 += vals_r

        max_y2 = max(acum2) if len(acum2) > 0 else 1
        ax2.set_ylim(0, max(1, max_y2 * 1.22))
        for idx_b, (tot_h, av_f) in enumerate(zip(acum2, df_rev_plot["AVANCE FÍSICO (%)"].values)):
            ax2.text(
                x2[idx_b],
                tot_h + max(0.2, max_y2 * 0.03),
                f"{float(av_f):.1f}%",
                ha="center",
                va="bottom",
                fontsize=7.5,
                fontweight="bold",
                color="#1A365D",
            )

        ax2.set_title("Avance Físico por Revisiones por Carpeta", fontsize=10, fontweight="bold", color="#1A365D")
        ax2.set_xticks(x2)
        ax2.set_xticklabels(etiquetas_rev, rotation=18, ha="right", fontsize=8)
        ax2.set_ylabel("Documentos", fontsize=8)
        ax2.grid(axis="y", linestyle="--", alpha=0.4)
        ax2.legend(fontsize=7.2, loc="upper right")

    plt.tight_layout()
    plt.savefig(ruta_img, format="png", dpi=180, bbox_inches="tight")
    plt.close(fig)
    return ruta_img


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


def limpiar_nombre_hoja(nombre: str, usados: set) -> str:
    limpio = re.sub(r'[\\/*?:\[\]]', '_', nombre).strip()[:31] or "Documentos"
    base = limpio
    contador = 2
    while limpio in usados:
        sufijo = f"_{contador}"
        limpio = f"{base[:31 - len(sufijo)]}{sufijo}"
        contador += 1
    usados.add(limpio)
    return limpio


def _escribir_tabla_resumen_excel(ws, fila_cursor: int, titulo: str, df_tabla: pd.DataFrame, color_hdr: str) -> int:
    if df_tabla is None or df_tabla.empty:
        return fila_cursor
    ws.cell(row=fila_cursor, column=1, value=titulo).font = Font(size=11, bold=True, color="1A365D")
    fila_cursor += 1
    for col_num, col_name in enumerate(df_tabla.columns, 1):
        c_hdr = ws.cell(row=fila_cursor, column=col_num, value=col_name)
        c_hdr.font = Font(bold=True, color="FFFFFF")
        c_hdr.fill = PatternFill(start_color=color_hdr, end_color=color_hdr, fill_type="solid")
        c_hdr.alignment = Alignment(horizontal="center")
    fila_cursor += 1
    for r_idx, row_data in enumerate(df_tabla.values, fila_cursor):
        etiqueta = str(row_data[1] if len(row_data) > 1 else row_data[0]).strip().upper()
        if etiqueta == "TOTAL GENERAL":
            bg_row, fg_row, is_bold = "1A365D", "FFFFFF", True
        elif etiqueta.startswith("SUBTOTAL"):
            bg_row, fg_row, is_bold = "E2E8F0", "1A365D", True
        else:
            bg_row = "FFFFFF" if r_idx % 2 == 0 else "F7FAFC"
            fg_row, is_bold = "000000", False

        for c_idx, value in enumerate(row_data, 1):
            col_n_r = str(df_tabla.columns[c_idx - 1]).upper()
            val_celda = f"{float(value):.1f}%" if ("AVANCE" in col_n_r and pd.notna(value)) else ("" if pd.isna(value) else value)
            cell = ws.cell(row=r_idx, column=c_idx, value=val_celda)
            cell.fill = PatternFill(start_color=bg_row, end_color=bg_row, fill_type="solid")
            cell.font = Font(color=fg_row, bold=is_bold)
    return fila_cursor + len(df_tabla) + 2


def exportar_hojas_a_excel(
    hojas_info,
    ruta_excel,
    ruta_logo,
    nombre_rep,
    fecha_hora_str,
    df_resumen,
    kpis,
    ruta_grafico,
    df_resumen_estado=None,
    df_resumen_revisiones=None,
    df_resumen_pendientes=None,
):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_res = wb.create_sheet(title="Resumen")
    if os.path.exists(ruta_logo):
        img_logo = ExcelImage(ruta_logo)
        img_logo.height = 40
        img_logo.width = 120
        ws_res.add_image(img_logo, "K1")

    ws_res["A1"] = f"Resumen Ejecutivo - {nombre_rep}"
    ws_res["A1"].font = Font(size=14, bold=True, color="1A365D")
    ws_res["A2"] = f"Fecha de Emisión: {fecha_hora_str}"
    ws_res["A2"].font = Font(size=10, italic=True, color="4A5568")

    tarjetas = [
        ("A", "TOTAL", kpis["total"], "E2E8F0", "1A365D"),
        ("C", "CERRADOS", kpis["cerrados"], "D4EDDA", "155724"),
        ("E", "ANULADOS", kpis["anulados"], "E2E3E5", "383D41"),
        ("G", "PENDIENTES", kpis["pendientes"], "FFF3CD", "856404"),
        ("I", "NO RECIBIDOS", kpis["no_recibidos"], "F1F5F9", "475569"),
        ("K", "AVANCE DOC.", kpis["avance_doc"], "EBF8FF", "2B6CB0"),
        ("M", "AVANCE FÍSICO", kpis["avance"], "CCE5FF", "004085"),
    ]
    for col_l, titulo_kpi, valor_kpi, bg_hex, fg_hex in tarjetas:
        c_tit, c_val = ws_res[f"{col_l}4"], ws_res[f"{col_l}5"]
        c_tit.value, c_val.value = titulo_kpi, valor_kpi
        c_tit.font = Font(size=8.5, bold=True, color=fg_hex)
        c_val.font = Font(size=12, bold=True, color=fg_hex)
        c_tit.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        c_val.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        c_tit.alignment = Alignment(horizontal="center")
        c_val.alignment = Alignment(horizontal="center")

    fila_ini_res = 7
    for col_num, col_name in enumerate(df_resumen.columns, 1):
        cell = ws_res.cell(row=fila_ini_res, column=col_num, value=col_name)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
        col_u = str(col_name).upper()
        ancho = 38 if col_u == "MAYOR RETRASO" else (24 if col_u in ["CONTRATO", "CARPETA", "APARTADO"] else 15)
        ws_res.column_dimensions[openpyxl.utils.get_column_letter(col_num)].width = ancho

    for r_idx, row_data in enumerate(df_resumen.values, fila_ini_res + 1):
        bg_row = "FFFFFF" if r_idx % 2 == 0 else "F7FAFC"
        for c_idx, value in enumerate(row_data, 1):
            cell = ws_res.cell(row=r_idx, column=c_idx, value="" if pd.isna(value) else value)
            cell.fill = PatternFill(start_color=bg_row, end_color=bg_row, fill_type="solid")

    fila_cursor = fila_ini_res + len(df_resumen) + 2
    fila_cursor = _escribir_tabla_resumen_excel(
        ws_res, fila_cursor, "Resumen de Avance Físico por Revisiones (por Apartado y Carpeta)", df_resumen_revisiones, "2C5282"
    )
    fila_cursor = _escribir_tabla_resumen_excel(
        ws_res, fila_cursor, "Resumen por Pendiente Por (por Apartado y Carpeta)", df_resumen_pendientes, "234E52"
    )
    fila_cursor = _escribir_tabla_resumen_excel(
        ws_res, fila_cursor, "Resumen por Estado del Documento", df_resumen_estado, "2B6CB0"
    )

    if ruta_grafico and os.path.exists(ruta_grafico):
        img_graf = ExcelImage(ruta_grafico)
        img_graf.width = 760
        img_graf.height = 240
        ws_res.add_image(img_graf, f"A{fila_cursor}")
        fila_pie_res = fila_cursor + 15
    else:
        fila_pie_res = fila_cursor + 1

    pie_res = ws_res.cell(row=fila_pie_res, column=1, value="Desarrollado por Roberto Cano - Shougang Hierro Perú")
    pie_res.font = Font(italic=True, color="4A5568")

    for info in hojas_info:
        ws = wb.create_sheet(title=info["hoja"])
        df = info["df"]
        meta = info["metadatos"]
        col_pendiente = info["col_pendiente"]

        if os.path.exists(ruta_logo):
            img = ExcelImage(ruta_logo)
            img.height = 40
            img.width = 120
            ws.add_image(img, "H1")

        ws["A1"] = info["titulo"]
        ws["A1"].font = Font(size=14, bold=True)
        ws["A3"], ws["B3"] = "Fecha de Exportación:", meta["fecha"]
        ws["A4"], ws["B4"] = "Alcance:", meta["alcance"]
        ws["A5"], ws["B5"] = "Subproyecto:", meta["subproyecto"]
        ws["A6"], ws["B6"] = "Tipo de Obra:", meta["tipo_obra"]
        ws["A7"], ws["B7"] = "Contrato:", meta["contrato"]
        for row in range(3, 8):
            ws[f"A{row}"].font = Font(bold=True)

        fila_inicio = 9
        for col_num, col_name in enumerate(df.columns, 1):
            cell = ws.cell(row=fila_inicio, column=col_num, value=col_name)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
            col_u = str(col_name).upper()
            ancho = 42 if col_u == "DESCRIPCION" else (28 if col_u == "CODIGO" else 18)
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_num)].width = ancho

        col_idx_pendiente = df.columns.tolist().index(col_pendiente) if (col_pendiente and col_pendiente in df.columns) else None

        for r_idx, row_data in enumerate(df.values, fila_inicio + 1):
            bg_hex, font_hex = "FFFFFF", "000000"
            if col_idx_pendiente is not None:
                bg, text = obtener_colores_estado(row_data[col_idx_pendiente])
                bg_hex, font_hex = bg.replace("#", ""), text.replace("#", "")

            for c_idx, value in enumerate(row_data, 1):
                col_n = str(df.columns[c_idx - 1]).upper()
                if col_n == "AVANCE_FISICO":
                    val_str = "N/A" if pd.isna(value) else f"{float(value):.0f}%"
                else:
                    val_str = "" if pd.isna(value) else str(value)
                cell = ws.cell(row=r_idx, column=c_idx, value=val_str)
                if col_idx_pendiente is not None:
                    cell.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
                    cell.font = Font(color=font_hex)

        fila_pie = fila_inicio + len(df) + 2
        pie_cell = ws.cell(row=fila_pie, column=1, value="Desarrollado por Roberto Cano - Shougang Hierro Perú")
        pie_cell.font = Font(italic=True, color="4A5568")

    wb.save(ruta_excel)


def _construir_tabla_pdf_resumen(df_tabla: pd.DataFrame, ancho_util: float, color_hdr: str, header_style, cell_style) -> Table:
    enc = [Paragraph(str(c), header_style) for c in df_tabla.columns]
    mat = [enc]
    estilos = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(color_hdr)),
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
    ]
    for r_i, (_, row) in enumerate(df_tabla.iterrows(), start=1):
        etiqueta = str(row.iloc[1] if len(row) > 1 else row.iloc[0]).strip().upper()
        if etiqueta == "TOTAL GENERAL":
            estilos.append(("BACKGROUND", (0, r_i), (-1, r_i), colors.HexColor("#1A365D")))
            fg = "#FFFFFF"
        elif etiqueta.startswith("SUBTOTAL"):
            estilos.append(("BACKGROUND", (0, r_i), (-1, r_i), colors.HexColor("#E2E8F0")))
            fg = "#1A365D"
        else:
            estilos.append(("BACKGROUND", (0, r_i), (-1, r_i), colors.white if r_i % 2 != 0 else colors.HexColor("#F9FAFB")))
            fg = "#000000"

        fila_r = []
        for idx_c, v in enumerate(row):
            col_n_r = str(df_tabla.columns[idx_c]).upper()
            txt = f"{float(v):.1f}%" if ("AVANCE" in col_n_r and pd.notna(v)) else ("" if pd.isna(v) else str(v))
            txt_esc = txt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            if fg != "#000000":
                txt_esc = f'<b><font color="{fg}">{txt_esc}</font></b>'
            fila_r.append(Paragraph(txt_esc, cell_style))
        mat.append(fila_r)

    n_cols = len(df_tabla.columns)
    if n_cols >= 3:
        anchos = [ancho_util * 0.14, ancho_util * 0.22] + [(ancho_util * 0.64) / (n_cols - 2)] * (n_cols - 2)
    else:
        anchos = [ancho_util / max(1, n_cols)] * n_cols
    t = Table(mat, repeatRows=1, colWidths=anchos)
    t.setStyle(TableStyle(estilos))
    return t


def exportar_hojas_a_pdf(
    hojas_info,
    ruta_pdf,
    ruta_logo,
    nombre_rep,
    fecha_hora_str,
    df_resumen,
    kpis,
    ruta_grafico,
    df_resumen_estado=None,
    df_resumen_revisiones=None,
    df_resumen_pendientes=None,
):
    def agregar_pie_pagina(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 9)
        canvas.setFillColor(colors.HexColor("#4A5568"))
        canvas.drawString(doc.leftMargin, 15, "Desarrollado por Roberto Cano - Shougang Hierro Perú")
        canvas.restoreState()

    doc = SimpleDocTemplate(ruta_pdf, pagesize=landscape(letter), leftMargin=25, rightMargin=25, topMargin=25, bottomMargin=35)
    ancho_util = 742
    elements = []
    styles = getSampleStyleSheet()

    cell_style = ParagraphStyle(name="CellText", parent=styles["Normal"], fontSize=6.6, leading=8.3)
    header_style = ParagraphStyle(name="HeaderCellText", parent=styles["Normal"], fontSize=6.6, leading=8.3, textColor=colors.whitesmoke, fontName="Helvetica-Bold")
    kpi_style = ParagraphStyle(name="KPIText", parent=styles["Normal"], fontSize=8, leading=10.5, alignment=1)

    logo_p1 = RLImage(ruta_logo, width=100, height=30, kind="proportional") if os.path.exists(ruta_logo) else Paragraph("", styles["Normal"])
    meta_p1 = (
        f"<b><font size=13>Resumen Ejecutivo: {nombre_rep}</font></b><br/><br/>"
        f"<b>Fecha de Emisión:</b> {fecha_hora_str}<br/>"
        f"<b>Institución:</b> Shougang Hierro Perú - Control Documentario"
    )
    tabla_cab_p1 = Table([[logo_p1, Paragraph(meta_p1, styles["Normal"])]], colWidths=[120, 620])
    tabla_cab_p1.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE")]))
    elements.append(tabla_cab_p1)
    elements.append(Spacer(1, 10))

    kpi_data = [[
        Paragraph(f"<b>TOTAL</b><br/><font size=11>{kpis['total']}</font>", kpi_style),
        Paragraph(f"<b>CERRADOS</b><br/><font size=11 color='#155724'>{kpis['cerrados']}</font>", kpi_style),
        Paragraph(f"<b>ANULADOS</b><br/><font size=11 color='#383D41'>{kpis['anulados']}</font>", kpi_style),
        Paragraph(f"<b>PENDIENTES</b><br/><font size=11 color='#856404'>{kpis['pendientes']}</font>", kpi_style),
        Paragraph(f"<b>NO RECIB.</b><br/><font size=11 color='#475569'>{kpis['no_recibidos']}</font>", kpi_style),
        Paragraph(f"<b>AV. DOC.</b><br/><font size=11 color='#2B6CB0'>{kpis['avance_doc']}</font>", kpi_style),
        Paragraph(f"<b>AV. FÍSICO</b><br/><font size=11 color='#004085'>{kpis['avance']}</font>", kpi_style),
    ]]
    tabla_kpi = Table(kpi_data, colWidths=[ancho_util / 7] * 7)
    tabla_kpi.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#E2E8F0")),
        ("BACKGROUND", (1, 0), (1, 0), colors.HexColor("#D4EDDA")),
        ("BACKGROUND", (2, 0), (2, 0), colors.HexColor("#E2E3E5")),
        ("BACKGROUND", (3, 0), (3, 0), colors.HexColor("#FFF3CD")),
        ("BACKGROUND", (4, 0), (4, 0), colors.HexColor("#F1F5F9")),
        ("BACKGROUND", (5, 0), (5, 0), colors.HexColor("#EBF8FF")),
        ("BACKGROUND", (6, 0), (6, 0), colors.HexColor("#CCE5FF")),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E0")),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.white),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    elements.append(tabla_kpi)
    elements.append(Spacer(1, 10))

    enc_res = [Paragraph(str(c), header_style) for c in df_resumen.columns]
    mat_res = [enc_res]
    for _, row in df_resumen.iterrows():
        mat_res.append([Paragraph(str("" if pd.isna(v) else v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"), cell_style) for v in row])

    anchos_res = []
    for c in df_resumen.columns:
        cu = str(c).upper()
        if cu == "CONTRATO":
            anchos_res.append(0.15 * ancho_util)
        elif cu in ("CARPETA", "APARTADO"):
            anchos_res.append(0.10 * ancho_util)
        elif cu == "MAYOR RETRASO":
            anchos_res.append(0.20 * ancho_util)
        else:
            anchos_res.append(0.065 * ancho_util)
    norm_r = ancho_util / max(1e-6, sum(anchos_res))
    anchos_res = [w * norm_r for w in anchos_res]

    tabla_res = Table(mat_res, repeatRows=1, colWidths=anchos_res)
    tabla_res.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1A365D")),
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F9FAFB")]),
    ]))
    elements.append(tabla_res)
    elements.append(Spacer(1, 8))

    if df_resumen_revisiones is not None and not df_resumen_revisiones.empty:
        elements.append(Paragraph("<b>Resumen de Avance Físico por Revisiones (por Apartado y Carpeta)</b>", styles["Heading4"]))
        elements.append(Spacer(1, 3))
        elements.append(_construir_tabla_pdf_resumen(df_resumen_revisiones, ancho_util, "#2C5282", header_style, cell_style))
        elements.append(Spacer(1, 8))

    if df_resumen_pendientes is not None and not df_resumen_pendientes.empty:
        elements.append(Paragraph("<b>Resumen por Pendiente Por (por Apartado y Carpeta)</b>", styles["Heading4"]))
        elements.append(Spacer(1, 3))
        elements.append(_construir_tabla_pdf_resumen(df_resumen_pendientes, ancho_util, "#234E52", header_style, cell_style))
        elements.append(Spacer(1, 8))

    if df_resumen_estado is not None and not df_resumen_estado.empty:
        elements.append(Paragraph("<b>Resumen por Estado del Documento</b>", styles["Heading4"]))
        elements.append(Spacer(1, 3))
        elements.append(_construir_tabla_pdf_resumen(df_resumen_estado, ancho_util, "#2B6CB0", header_style, cell_style))
        elements.append(Spacer(1, 8))

    if ruta_grafico and os.path.exists(ruta_grafico):
        elements.append(RLImage(ruta_grafico, width=650, height=200, kind="proportional"))

    for info in hojas_info:
        elements.append(PageBreak())
        df = info["df"]
        meta = info["metadatos"]
        col_pendiente = info["col_pendiente"]

        logo = RLImage(ruta_logo, width=100, height=30, kind="proportional") if os.path.exists(ruta_logo) else Paragraph("", styles["Normal"])
        meta_text = (
            f"<b><font size=12>{info['titulo']}</font></b><br/><br/>"
            f"<b>Fecha de Emisión:</b> {meta['fecha']}<br/>"
            f"<b>Alcance:</b> {meta['alcance']}<br/>"
            f"<b>Subproyecto:</b> {meta['subproyecto']}<br/>"
            f"<b>Tipo de Obra:</b> {meta['tipo_obra']}<br/>"
            f"<b>Contrato:</b> {meta['contrato']}"
        )
        tabla_cabecera = Table([[logo, Paragraph(meta_text, styles["Normal"])]], colWidths=[120, 600])
        tabla_cabecera.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ALIGN", (0, 0), (-1, -1), "LEFT")]))
        elements.append(tabla_cabecera)
        elements.append(Spacer(1, 15))

        encabezados = [Paragraph(str(col), header_style) for col in df.columns]
        data_matrix = [encabezados]
        estilos_tabla = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1A365D")),
            ("ALIGN", (0, 0), (-1, -1), "LEFT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1D5DB")),
        ]

        for row_idx, (_, row) in enumerate(df.iterrows(), start=1):
            if col_pendiente and col_pendiente in df.columns:
                bg_color, text_color = obtener_colores_estado(row[col_pendiente])
            else:
                bg_color = "#ffffff" if row_idx % 2 != 0 else "#f9fafb"
                text_color = "#000000"
            estilos_tabla.append(("BACKGROUND", (0, row_idx), (-1, row_idx), colors.HexColor(bg_color)))

            fila = []
            for col_name in df.columns:
                val = row[col_name]
                if str(col_name).upper() == "AVANCE_FISICO":
                    raw_s = "N/A" if pd.isna(val) else f"{float(val):.0f}%"
                else:
                    raw_s = "" if pd.isna(val) else str(val)
                text_str = raw_s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                if col_pendiente and col_pendiente in df.columns:
                    text_str = f'<font color="{text_color}">{text_str}</font>'
                fila.append(Paragraph(text_str, cell_style))
            data_matrix.append(fila)

        anchos_columnas = []
        for col in df.columns:
            col_u = str(col).upper()
            if col_u == "CODIGO":
                anchos_columnas.append(0.18 * ancho_util)
            elif col_u == "DESCRIPCION":
                anchos_columnas.append(0.32 * ancho_util)
            elif col_u in ["REV", "DIAS"]:
                anchos_columnas.append(0.06 * ancho_util)
            elif col_u == "AVANCE_FISICO":
                anchos_columnas.append(0.08 * ancho_util)
            elif col_u == "FECHA":
                anchos_columnas.append(0.09 * ancho_util)
            elif col_u == "ESTADO":
                anchos_columnas.append(0.11 * ancho_util)
            elif col_u == "PENDIENTE POR":
                anchos_columnas.append(0.14 * ancho_util)
            else:
                anchos_columnas.append(0.10 * ancho_util)
        factor_norm = ancho_util / max(1e-6, sum(anchos_columnas))
        anchos_columnas = [w * factor_norm for w in anchos_columnas]

        tabla = Table(data_matrix, repeatRows=1, colWidths=anchos_columnas)
        tabla.setStyle(TableStyle(estilos_tabla))
        elements.append(tabla)

    doc.build(elements, onFirstPage=agregar_pie_pagina, onLaterPages=agregar_pie_pagina)


def subir_pdf_a_github_release(ruta_pdf: str, fecha_archivo: str) -> str:
    repo = os.getenv("GITHUB_REPOSITORY", "rcanov/dashboard-control-documentario")
    token = os.getenv("GITHUB_TOKEN", "").strip()
    if not token or not os.path.exists(ruta_pdf):
        return ""

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
    }
    tag = f"reportes-pdf-{fecha_archivo[:8]}"
    url_release = f"https://api.github.com/repos/{repo}/releases/tags/{tag}"

    try:
        r = SESION_HTTP.get(url_release, headers=headers, timeout=25)
        if r.status_code == 404:
            r_create = SESION_HTTP.post(
                f"https://api.github.com/repos/{repo}/releases",
                headers=headers,
                json={
                    "tag_name": tag,
                    "name": f"Reportes PDF {fecha_archivo[:8]}",
                    "body": "Archivos PDF generados automáticamente por Reportes Diarios ACC.",
                    "draft": False,
                    "prerelease": False,
                },
                timeout=25,
            )
            if r_create.status_code not in (200, 201):
                return ""
            release_data = r_create.json()
        elif r.status_code == 200:
            release_data = r.json()
        else:
            return ""

        upload_url = release_data.get("upload_url", "").split("{")[0]
        nombre_archivo = os.path.basename(ruta_pdf)

        for asset in release_data.get("assets", []):
            if asset.get("name") == nombre_archivo:
                SESION_HTTP.delete(asset["url"], headers=headers, timeout=25)

        with open(ruta_pdf, "rb") as f:
            r_up = SESION_HTTP.post(
                f"{upload_url}?name={urllib.parse.quote(nombre_archivo)}",
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/pdf",
                },
                data=f.read(),
                timeout=90,
            )

        if r_up.status_code in (200, 201):
            return r_up.json().get("browser_download_url", "")
        return ""
    except requests.exceptions.RequestException:
        return ""


def generar_tabla_html(df: pd.DataFrame) -> str:
    df_fmt = df.copy()
    for col in df_fmt.columns:
        col_u = str(col).upper()
        if "PORCENTAJE" in col_u or "AVANCE" in col_u:
            df_fmt[col] = df_fmt[col].apply(lambda v: "N/A" if pd.isna(v) else (f"{float(v):.1f}%" if isinstance(v, (int, float)) else str(v)))
    html = df_fmt.to_html(index=False)
    html = html.replace('<table border="1" class="dataframe">', '<table cellpadding="6" cellspacing="0" style="border-collapse: collapse; width: 100%; font-family: Arial, sans-serif; font-size: 11px; text-align: center; border: 1px solid #ddd;">')
    html = html.replace('<th>', '<th style="background-color: #1A365D; color: #ffffff; padding: 8px; border: 1px solid #ddd;">')
    html = html.replace('<td>', '<td style="padding: 6px; border: 1px solid #ddd;">')
    return html


def enviar_correo(
    cfg,
    ruta_excel,
    ruta_pdf,
    variables,
    df_resumen,
    kpis,
    ruta_grafico=None,
    url_pdf_descarga="",
    df_resumen_estado=None,
    df_resumen_revisiones=None,
    df_resumen_pendientes=None,
):
    patron_email = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
    para_raw = cfg.get("para", [])
    cc_raw = cfg.get("cc", [])
    if isinstance(para_raw, str):
        para_raw = re.split(r"[;,]", para_raw)
    if isinstance(cc_raw, str):
        cc_raw = re.split(r"[;,]", cc_raw)

    para_validos = [c.strip() for c in para_raw if patron_email.match(c.strip())]
    cc_validos = [c.strip() for c in cc_raw if patron_email.match(c.strip())]

    if not para_validos or not SMTP_USER:
        print("⚠️ Correo omitido: no hay destinatarios válidos o falta SMTP_USER.")
        return

    LIMITE_RAW_BYTES = 14 * 1024 * 1024
    tam_excel = os.path.getsize(ruta_excel) if os.path.exists(ruta_excel) else 0
    tam_pdf = os.path.getsize(ruta_pdf) if os.path.exists(ruta_pdf) else 0
    tam_graf = os.path.getsize(ruta_grafico) if (ruta_grafico and os.path.exists(ruta_grafico)) else 0

    adjuntar_excel = True
    adjuntar_pdf = False if url_pdf_descarga else ((tam_excel + tam_pdf + tam_graf) <= LIMITE_RAW_BYTES)
    ruta_excel_final = ruta_excel
    nota_peso_txt = ""
    nota_peso_html = ""

    if not adjuntar_pdf:
        if url_pdf_descarga:
            nota_peso_txt = f"\n\nEl archivo PDF detallado está disponible para descarga aquí: {url_pdf_descarga}"
            nota_peso_html = (
                f'<p style="margin-top: 12px;">'
                f'<a href="{url_pdf_descarga}" style="background-color: #1A365D; color: #ffffff; padding: 8px 14px; text-decoration: none; border-radius: 4px; font-weight: bold;">📄 Descargar Reporte PDF</a>'
                f'</p>'
            )
        if (tam_excel + tam_graf) > LIMITE_RAW_BYTES:
            ruta_zip = f"{os.path.splitext(ruta_excel)[0]}.zip"
            with zipfile.ZipFile(ruta_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.write(ruta_excel, arcname=os.path.basename(ruta_excel))
            if (os.path.getsize(ruta_zip) + tam_graf) <= LIMITE_RAW_BYTES:
                ruta_excel_final = ruta_zip
            else:
                adjuntar_excel = False

    para_str = ", ".join(para_validos)
    cc_str = ", ".join(cc_validos)

    asunto_tpl = cfg.get("asunto", "Reporte Control Documentario - {nombre_reporte} ({fecha})")
    cuerpo_tpl = cfg.get("cuerpo", "Adjunto el reporte {nombre_reporte} al {fecha} ({total_registros} registros).")
    cuerpo_texto = cuerpo_tpl.format(**variables) + nota_peso_txt
    cuerpo_intro_html = cuerpo_tpl.format(**variables).replace("\n", "<br>")

    bloque_revisiones_html = ""
    if df_resumen_revisiones is not None and not df_resumen_revisiones.empty:
        bloque_revisiones_html = f"""
        <h4 style="color: #1A365D; margin-top: 16px; margin-bottom: 6px;">Resumen de Avance Físico por Revisiones (por Apartado y Carpeta)</h4>
        {generar_tabla_html(df_resumen_revisiones)}
        """

    bloque_pendientes_html = ""
    if df_resumen_pendientes is not None and not df_resumen_pendientes.empty:
        bloque_pendientes_html = f"""
        <h4 style="color: #1A365D; margin-top: 16px; margin-bottom: 6px;">Resumen por Pendiente Por (por Apartado y Carpeta)</h4>
        {generar_tabla_html(df_resumen_pendientes)}
        """

    bloque_estado_html = ""
    if df_resumen_estado is not None and not df_resumen_estado.empty:
        bloque_estado_html = f"""
        <h4 style="color: #1A365D; margin-top: 16px; margin-bottom: 6px;">Resumen por Estado Documentario</h4>
        {generar_tabla_html(df_resumen_estado)}
        """

    bloque_grafico_html = ""
    if ruta_grafico and os.path.exists(ruta_grafico):
        bloque_grafico_html = """
        <div style="margin-top: 16px; text-align: center;">
            <img src="cid:grafico_resumen" style="max-width: 100%; height: auto; border: 1px solid #e2e8f0; border-radius: 4px;" />
        </div>
        """

    cuerpo_html = f"""
    <html>
    <body style="font-family: Arial, sans-serif; color: #2d3748; font-size: 13px; line-height: 1.5;">
        <p>{cuerpo_intro_html}</p>
        <h3 style="color: #1A365D; border-bottom: 2px solid #1A365D; padding-bottom: 4px;">
            Resumen Ejecutivo - {variables['nombre_reporte']} ({variables['fecha']})
        </h3>
        <table cellpadding="6" cellspacing="4" style="width: 100%; border-collapse: separate; margin-bottom: 14px; text-align: center;">
            <tr>
                <td style="background-color: #E2E8F0; color: #1A365D; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">TOTAL</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['total']}</div>
                </td>
                <td style="background-color: #D4EDDA; color: #155724; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">CERRADOS</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['cerrados']}</div>
                </td>
                <td style="background-color: #E2E3E5; color: #383D41; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">ANULADOS</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['anulados']}</div>
                </td>
                <td style="background-color: #FFF3CD; color: #856404; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">PENDIENTES</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['pendientes']}</div>
                </td>
                <td style="background-color: #F1F5F9; color: #475569; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">NO RECIBIDOS</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['no_recibidos']}</div>
                </td>
                <td style="background-color: #EBF8FF; color: #2B6CB0; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">AVANCE DOC.</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['avance_doc']}</div>
                </td>
                <td style="background-color: #CCE5FF; color: #004085; border-radius: 6px; width: 14.2%;">
                    <div style="font-size: 9px; font-weight: bold;">AVANCE FÍSICO</div>
                    <div style="font-size: 17px; font-weight: bold;">{kpis['avance']}</div>
                </td>
            </tr>
        </table>
        {generar_tabla_html(df_resumen)}
        {bloque_revisiones_html}
        {bloque_pendientes_html}
        {bloque_estado_html}
        {bloque_grafico_html}
        {nota_peso_html}
        <p style="margin-top: 18px; font-size: 12px; color: #4A5568;">
            Consulte el detalle interactivo en:
            <a href="https://dashboard-control-documentario-tpzxfmbgpfnz5amgqzsff2.streamlit.app/" style="color: #1A365D; font-weight: bold;">Control Documentario SHP</a>.
        </p>
        <p style="font-size: 12px; color: #4A5568; margin-top: 14px;">
            Saludos,<br><b>Roberto Cano Vílchez</b><br>Control Documentario - Shougang Hierro Perú
        </p>
    </body>
    </html>
    """

    msg = EmailMessage()
    msg["Subject"] = asunto_tpl.format(**variables)
    msg["From"] = f"Control Documentario SHP <{SMTP_USER}>"
    msg["Reply-To"] = REPLY_TO_CORREO
    msg["To"] = para_str
    if cc_str:
        msg["Cc"] = cc_str

    msg.set_content(cuerpo_texto)
    msg.add_alternative(cuerpo_html, subtype="html")

    if ruta_grafico and os.path.exists(ruta_grafico):
        with open(ruta_grafico, "rb") as img_f:
            msg.get_payload()[1].add_related(img_f.read(), maintype="image", subtype="png", cid="<grafico_resumen>")

    if adjuntar_excel:
        if ruta_excel_final.endswith(".zip"):
            with open(ruta_excel_final, "rb") as f:
                msg.add_attachment(f.read(), maintype="application", subtype="zip", filename=os.path.basename(ruta_excel_final))
        else:
            with open(ruta_excel_final, "rb") as f:
                msg.add_attachment(f.read(), maintype="application", subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=os.path.basename(ruta_excel_final))

    if adjuntar_pdf:
        with open(ruta_pdf, "rb") as f:
            msg.add_attachment(f.read(), maintype="application", subtype="pdf", filename=os.path.basename(ruta_pdf))

    servidor = SMTP_SERVER.strip()
    usuario = SMTP_USER.strip()
    clave = SMTP_PASS.replace(" ", "").strip()

    if SMTP_PORT == 465:
        with smtplib.SMTP_SSL(servidor, SMTP_PORT, timeout=30) as server:
            server.login(usuario, clave)
            server.send_message(msg)
    else:
        with smtplib.SMTP(servidor, SMTP_PORT, timeout=30) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(usuario, clave)
            server.send_message(msg)

    print(f"✅ Correo enviado a: {para_str}")


def _obtener_df_carpeta(
    tarea: dict,
    periodo_corte: str,
    fecha_hoy_ts: pd.Timestamp,
) -> tuple[tuple, pd.DataFrame, int]:
    clave_cache = tarea["clave_cache"]
    contrato_obj = tarea["contrato"]
    carpeta_obj = tarea["carpeta"]
    url_obj = tarea["url"]
    longitud_max = tarea["longitud_maxima"]
    forzar_reescaneo = tarea["forzar_reescaneo"]
    col_pendiente = tarea["col_pendiente"]

    df = pd.DataFrame()
    if not forzar_reescaneo and bd_disponible() and contrato_obj:
        try:
            df_bd = cargar_documentos_bd(
                periodo_corte=periodo_corte,
                contrato=contrato_obj,
                carpeta=carpeta_obj,
                incluir_extra=True,
            )
            if df_bd is not None and not df_bd.empty:
                df = df_bd.copy()
                df.columns = [str(c).strip().upper() for c in df.columns]
                df = enriquecer_df_avance_y_dias(df, col_pendiente)
                print(f"🟢 [{contrato_obj} | {carpeta_obj}] Cargado desde Supabase ({len(df)} docs).")
        except Exception as e_bd_read:
            print(f"⚠️ Error leyendo Supabase ({contrato_obj} | {carpeta_obj}): {e_bd_read}")

    if df.empty:
        project_id, fid = extraer_project_y_folder_id(url_obj)
        if not project_id or not fid:
            return clave_cache, pd.DataFrame(), longitud_max

        excluidas_ids = {extraer_project_y_folder_id(u)[1] for u in tarea["urls_excluidas"] if u}
        campos_pers = tarea["campos_pers"]
        id_fecha = tarea["id_fecha"]

        datos_carpeta = []
        escanear_recursivo_acc(
            client_id=CLIENT_ID,
            client_secret=CLIENT_SECRET,
            project_id=project_id,
            folder_id=fid,
            lista_datos=datos_carpeta,
            longitud_maxima=longitud_max,
            ids_excluidos=excluidas_ids,
            campos_personalizados=campos_pers,
            ruta_actual=carpeta_obj,
        )
        if not datos_carpeta:
            return clave_cache, pd.DataFrame(), longitud_max

        df_completo = pd.DataFrame(datos_carpeta)
        if "ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION" not in df_completo.columns:
            df_completo["ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION"] = ""

        for campo_id in campos_pers.keys():
            col_c = f"CAMPO_CUSTOM_{campo_id}"
            if col_c not in df_completo.columns:
                df_completo[col_c] = pd.NaT if campo_id == id_fecha else ""

        col_fecha_raw = f"CAMPO_CUSTOM_{id_fecha}"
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
        for cid, nombre_col in campos_pers.items():
            renombres[f"CAMPO_CUSTOM_{cid}"] = str(nombre_col).strip().upper()
        df = df_completo.rename(columns=renombres)
        df.columns = [str(c).strip().upper() for c in df.columns]
        df = enriquecer_df_avance_y_dias(df, col_pendiente)

        df["ALCANCE"] = tarea["alcance"]
        df["SUBPROYECTO"] = tarea["subproyecto"]
        df["TIPO_OBRA"] = tarea["tipo_obra"]
        df["CONTRATO"] = contrato_obj
        df["CARPETA"] = carpeta_obj
        df["GRUPO_CARPETA"] = tarea.get("grupo_carpeta", "OPERATIVA")

        print(f"☁️ [{contrato_obj} | {carpeta_obj}] Escaneado desde ACC ({len(df)} docs).")

        if bd_disponible():
            try:
                guardar_documentos_bd(
                    df_todo=df,
                    periodo_corte=periodo_corte,
                    alcance=tarea["alcance"],
                    subproyecto=tarea["subproyecto"],
                    tipo_obra=tarea["tipo_obra"],
                    contrato=contrato_obj,
                    carpeta=carpeta_obj,
                    reemplazar_carpeta=forzar_reescaneo,
                )
            except Exception as e_bd:
                print(f"⚠️ No se pudo guardar carpeta en BD: {e_bd}")

    return clave_cache, df, longitud_max


def main():
    if not os.path.exists("config_reportes.json"):
        print("No existe config_reportes.json")
        return

    with open("config_reportes.json", "r", encoding="utf-8") as f:
        contenido = f.read().strip()
        plantillas = json.loads(contenido) if contenido else {}

    if not plantillas:
        print("No hay reportes configurados.")
        return

    if not asegurar_token_acc(CLIENT_ID, CLIENT_SECRET):
        raise RuntimeError("No se pudo obtener el token de Autodesk ACC.")

    hora_peru = obtener_hora_peru()
    fecha_str = hora_peru.strftime("%d/%m/%Y")
    fecha_hora_str = hora_peru.strftime("%d/%m/%Y %H:%M")
    fecha_archivo = hora_peru.strftime("%Y%m%d_%H%M")
    periodo_corte = obtener_periodo_actual(hora_peru)
    fecha_hoy_ts = pd.Timestamp(hora_peru.date())

    reporte_objetivo = os.getenv("REPORTE_OBJETIVO", "").strip()
    objetivos_lista = [r.strip() for r in reporte_objetivo.split(";") if r.strip()]

    estado_longitudes, sha_estado_long = _cargar_estado_longitudes_github()
    mapa_estructura_url = _cargar_mapa_estructura_local("estructura_proyectos.json")

    reportes_a_ejecutar = []
    tareas_unicas = {}

    for nombre_rep, cfg in plantillas.items():
        if objetivos_lista and nombre_rep not in objetivos_lista:
            continue
        modo = cfg.get("modo_envio", "☁️ Nube (GitHub + Gmail)")
        if "Local" in modo:
            print(f"💻 Omitido en GitHub Actions '{nombre_rep}' (modo Local).")
            continue
        if not objetivos_lista and not corresponde_ejecutar_ahora(cfg, hora_peru):
            print(f"⏭️ Omitido '{nombre_rep}' (inactivo o fuera de su día/horario).")
            continue

        reportes_a_ejecutar.append((nombre_rep, cfg))
        for obj in cfg.get("carpetas_seleccionadas", []):
            url_obj = str(obj.get("url", "")).strip()
            override_est = mapa_estructura_url.get(url_obj, {})
            contrato_obj = str(override_est.get("contrato") or obj.get("contrato", "")).strip()
            carpeta_obj = str(override_est.get("carpeta") or obj.get("carpeta_real") or obj.get("carpeta", "Raíz")).strip()
            config_sub = override_est.get("config_sub") if isinstance(override_est.get("config_sub"), dict) else obj.get("config_sub", {})
            urls_excluidas_obj = override_est.get("urls_excluidas") if "urls_excluidas" in override_est else obj.get("urls_excluidas", [])
            longitud_max = int(override_est.get("longitud_maxima", obj.get("longitud_maxima", 10)))

            campos_pers = config_sub.get("campos_personalizados", {}) if isinstance(config_sub, dict) else {}
            id_fecha = str(config_sub.get("id_campo_fecha", "")) if isinstance(config_sub, dict) else ""
            id_pendiente = str(config_sub.get("id_campo_pendiente", "")) if isinstance(config_sub, dict) else ""
            col_pendiente = str(campos_pers.get(id_pendiente, "PENDIENTE POR")).strip().upper()

            clave_cache = (contrato_obj, carpeta_obj, url_obj)
            clave_estado = f"{url_obj}||{contrato_obj}||{carpeta_obj}"
            longitud_previa = estado_longitudes.get(clave_estado)
            forzar_reescaneo = (longitud_previa is not None and int(longitud_previa) != longitud_max)

            if forzar_reescaneo:
                print(f"🔄 Cambio de longitud detectado en [{contrato_obj} | {carpeta_obj}]: {longitud_previa} -> {longitud_max}.")

            if clave_cache not in tareas_unicas:
                tareas_unicas[clave_cache] = {
                    "clave_cache": clave_cache,
                    "clave_estado": clave_estado,
                    "alcance": str(override_est.get("alcance") or obj.get("alcance", "")).strip(),
                    "subproyecto": str(override_est.get("subproyecto") or obj.get("subproyecto", "")).strip(),
                    "tipo_obra": str(override_est.get("tipo_obra") or obj.get("tipo_obra", "")).strip(),
                    "contrato": contrato_obj,
                    "carpeta": carpeta_obj,
                    "grupo_carpeta": override_est.get("grupo_carpeta") or obj.get("grupo_carpeta", "OPERATIVA"),
                    "url": url_obj,
                    "longitud_maxima": longitud_max,
                    "urls_excluidas": urls_excluidas_obj,
                    "campos_pers": campos_pers,
                    "id_fecha": id_fecha,
                    "id_pendiente": id_pendiente,
                    "col_pendiente": col_pendiente,
                    "forzar_reescaneo": forzar_reescaneo,
                }

    if not reportes_a_ejecutar:
        print("ℹ️ No hay reportes programados para ejecutar en esta ventana.")
        return

    cache_carpetas = {}
    with ThreadPoolExecutor(max_workers=5) as executor:
        futuros = {
            executor.submit(_obtener_df_carpeta, tarea, periodo_corte, fecha_hoy_ts): tarea
            for tarea in tareas_unicas.values()
        }
        for futuro in as_completed(futuros):
            tarea = futuros[futuro]
            try:
                clave_c, df_res, len_usada = futuro.result()
                cache_carpetas[clave_c] = df_res
                estado_longitudes[tarea["clave_estado"]] = len_usada
            except Exception as e_t:
                print(f"⚠️ Error cargando carpeta {tarea['clave_cache']}: {e_t}")

    for nombre_rep, cfg in reportes_a_ejecutar:
        print(f"🚀 Procesando reporte en Nube: {nombre_rep}...")
        try:
            hojas_info = []
            hojas_usadas = set()
            total_registros = 0

            for obj in cfg.get("carpetas_seleccionadas", []):
                url_obj = str(obj.get("url", "")).strip()
                override_est = mapa_estructura_url.get(url_obj, {})
                alcance_obj = str(override_est.get("alcance") or obj.get("alcance", "")).strip()
                subproyecto_obj = str(override_est.get("subproyecto") or obj.get("subproyecto", "")).strip()
                tipo_obra_obj = str(override_est.get("tipo_obra") or obj.get("tipo_obra", "")).strip()
                contrato_obj = str(override_est.get("contrato") or obj.get("contrato", "")).strip()
                carpeta_obj = str(override_est.get("carpeta") or obj.get("carpeta_real") or obj.get("carpeta", "Raíz")).strip()
                grupo_carpeta_obj = str(override_est.get("grupo_carpeta") or obj.get("grupo_carpeta", "OPERATIVA")).strip()
                cant_entregables_obj = _parsear_entregables_seguro(
                    override_est.get("cantidad_entregables", obj.get("cantidad_entregables", 0))
                )
                config_sub = override_est.get("config_sub") if isinstance(override_est.get("config_sub"), dict) else obj.get("config_sub", {})
                campos_pers = config_sub.get("campos_personalizados", {}) if isinstance(config_sub, dict) else {}
                id_pendiente = str(config_sub.get("id_campo_pendiente", "")) if isinstance(config_sub, dict) else ""
                col_pendiente = str(campos_pers.get(id_pendiente, "PENDIENTE POR")).strip().upper()

                clave_cache = (contrato_obj, carpeta_obj, url_obj)
                df_raw_carp = cache_carpetas.get(clave_cache, pd.DataFrame()).copy()
                es_cierre_obj = (grupo_carpeta_obj == "CIERRE DOCUMENTAL")

                if df_raw_carp.empty and cant_entregables_obj == 0 and not es_cierre_obj:
                    continue

                df_filtrado = aplicar_condiciones_filtro(df_raw_carp, cfg.get("condiciones_filtro", [])) if not df_raw_carp.empty else pd.DataFrame()
                if df_filtrado.empty and cant_entregables_obj == 0 and not es_cierre_obj:
                    continue

                cols_usuario = cfg.get("columnas_excel", [])
                if cols_usuario:
                    cols_mapeadas = ["DIAS" if str(c).upper() == "DIAS_TRANSCURRIDOS" else str(c).strip().upper() for c in cols_usuario]
                    cols_finales = [c for c in cols_mapeadas if c in df_filtrado.columns]
                else:
                    cols_finales = [c for c in ORDEN_COLUMNAS_DASHBOARD if c in df_filtrado.columns]

                df_export = df_filtrado[cols_finales].copy() if not df_filtrado.empty else pd.DataFrame(columns=cols_finales)
                total_registros += len(df_export)

                etiqueta_hoja = f"{contrato_obj}_{carpeta_obj}"
                hojas_info.append({
                    "hoja": limpiar_nombre_hoja(etiqueta_hoja, hojas_usadas),
                    "titulo": f"Detalle de Documentos: {carpeta_obj}",
                    "df": df_export,
                    "df_full": df_filtrado,
                    "col_pendiente": col_pendiente,
                    "cantidad_entregables": cant_entregables_obj,
                    "metadatos": {
                        "fecha": fecha_hora_str,
                        "alcance": alcance_obj,
                        "subproyecto": subproyecto_obj,
                        "tipo_obra": tipo_obra_obj,
                        "contrato": contrato_obj,
                        "carpeta": carpeta_obj,
                        "grupo_carpeta": grupo_carpeta_obj,
                    },
                })

            if not hojas_info:
                print(f"ℹ️ Sin resultados que cumplan los filtros para '{nombre_rep}'.")
                continue

            df_resumen, roles_cols, kpis, df_resumen_revisiones, df_resumen_pendientes = construir_resumen_ejecutivo(hojas_info)
            incluir_est = bool(cfg.get("incluir_resumen_estado", True))
            df_resumen_estado = construir_resumen_por_estado(hojas_info) if incluir_est else None

            base_archivo = re.sub(r'[^\w\-]', '_', nombre_rep)
            ruta_grafico = f"grafico_{base_archivo}.png"
            generar_grafico_resumen(
                df_resumen,
                roles_cols,
                ruta_grafico,
                df_resumen_revisiones=df_resumen_revisiones,
            )

            ruta_excel = f"{base_archivo}_{fecha_archivo}.xlsx"
            ruta_pdf = f"{base_archivo}_{fecha_archivo}.pdf"

            exportar_hojas_a_excel(
                hojas_info,
                ruta_excel,
                RUTA_LOGO,
                nombre_rep,
                fecha_hora_str,
                df_resumen,
                kpis,
                ruta_grafico,
                df_resumen_estado=df_resumen_estado,
                df_resumen_revisiones=df_resumen_revisiones,
                df_resumen_pendientes=df_resumen_pendientes,
            )
            exportar_hojas_a_pdf(
                hojas_info,
                ruta_pdf,
                RUTA_LOGO,
                nombre_rep,
                fecha_hora_str,
                df_resumen,
                kpis,
                ruta_grafico,
                df_resumen_estado=df_resumen_estado,
                df_resumen_revisiones=df_resumen_revisiones,
                df_resumen_pendientes=df_resumen_pendientes,
            )

            tam_excel = os.path.getsize(ruta_excel) if os.path.exists(ruta_excel) else 0
            tam_pdf = os.path.getsize(ruta_pdf) if os.path.exists(ruta_pdf) else 0
            url_pdf_descarga = ""
            if (tam_excel + tam_pdf) > (14 * 1024 * 1024):
                url_pdf_descarga = subir_pdf_a_github_release(ruta_pdf, fecha_archivo)

            variables = {
                "nombre_reporte": nombre_rep,
                "fecha": fecha_str,
                "total_registros": total_registros,
                "REPORTE": nombre_rep,
                "FECHA": fecha_str,
                "TOTAL": total_registros,
                "url_pdf": url_pdf_descarga,
            }
            enviar_correo(
                cfg,
                ruta_excel,
                ruta_pdf,
                variables,
                df_resumen,
                kpis,
                ruta_grafico,
                url_pdf_descarga=url_pdf_descarga,
                df_resumen_estado=df_resumen_estado,
                df_resumen_revisiones=df_resumen_revisiones,
                df_resumen_pendientes=df_resumen_pendientes,
            )
        except Exception as e:
            print(f"❌ Error procesando o enviando el reporte '{nombre_rep}': {e}")
            continue

    _guardar_estado_longitudes_github(estado_longitudes, sha_estado_long)


if __name__ == "__main__":
    main()
