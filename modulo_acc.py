import os
import re
import time
import threading
import urllib.parse
from datetime import datetime, timedelta, timezone

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import pandas as pd
import numpy as np

ORDEN_COLUMNAS_DASHBOARD = [
    "CODIGO",
    "REV",
    "DESCRIPCION",
    "FECHA",
    "ESTADO",
    "PENDIENTE POR",
    "DIAS",
    "AVANCE_FISICO",
]

_token_global = ""
_tiempo_inicio_token = 0.0
_token_lock = threading.Lock()


def crear_sesion_http() -> requests.Session:
    sesion = requests.Session()
    reintentos = Retry(
        total=5,
        connect=5,
        read=5,
        status=5,
        backoff_factor=1.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "POST", "PUT", "DELETE"],
        raise_on_status=False,
    )
    adaptador = HTTPAdapter(max_retries=reintentos, pool_connections=25, pool_maxsize=25)
    sesion.mount("https://", adaptador)
    sesion.mount("http://", adaptador)
    return sesion


SESION_HTTP = crear_sesion_http()


def obtener_hora_peru() -> datetime:
    return datetime.now(timezone(timedelta(hours=-5)))


def obtener_periodo_actual(ahora_pe: datetime | None = None) -> str:
    ref = ahora_pe or obtener_hora_peru()
    fecha_corte = (ref - timedelta(hours=4)).strftime("%Y-%m-%d")
    return f"{fecha_corte}_04AM"


def asegurar_token_acc(client_id: str, client_secret: str, scope: str = "data:read") -> str:
    global _token_global, _tiempo_inicio_token
    if not client_id or not client_secret:
        return ""
    if _token_global and (time.time() - _tiempo_inicio_token) < 2700:
        return _token_global

    with _token_lock:
        if _token_global and (time.time() - _tiempo_inicio_token) < 2700:
            return _token_global

        url = "https://developer.api.autodesk.com/authentication/v2/token"
        headers = {
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        }
        for intento in range(4):
            try:
                resp = SESION_HTTP.post(
                    url,
                    headers=headers,
                    data={"grant_type": "client_credentials", "scope": scope},
                    auth=(client_id, client_secret),
                    timeout=30,
                )
                if resp.status_code == 200:
                    _token_global = str(resp.json().get("access_token", "")).strip()
                    _tiempo_inicio_token = time.time()
                    return _token_global
                time.sleep(2 * (intento + 1))
            except requests.exceptions.RequestException:
                time.sleep(2 * (intento + 1))

    return ""


def extraer_project_y_folder_id(url_carpeta: str) -> tuple[str, str]:
    if not url_carpeta:
        return "", ""
    match_proj = re.search(r"/projects/([^/?#]+)", url_carpeta)
    project_id = match_proj.group(1) if match_proj else ""
    if project_id and not project_id.startswith("b."):
        project_id = f"b.{project_id}"

    if "folderUrn=" in url_carpeta:
        fid = url_carpeta.split("folderUrn=")[1].split("&")[0]
    elif "folders/" in url_carpeta:
        fid = url_carpeta.split("folders/")[1].split("/")[0].split("?")[0]
    else:
        fid = url_carpeta

    fid = urllib.parse.unquote(fid).replace("%3A", ":")
    return project_id, fid


def deconstruir_diccionario(datos, prefijo: str, resultado: dict):
    if isinstance(datos, dict):
        for llave, valor in datos.items():
            nueva_llave = (
                f"{prefijo}_{llave.strip().upper()}" if prefijo else llave.strip().upper()
            )
            if any(x in nueva_llave for x in ["LINKS", "SCHEMA", "HREF", "DERIVATIVES"]):
                continue
            deconstruir_diccionario(valor, nueva_llave, resultado)
    elif isinstance(datos, list):
        for i, elemento in enumerate(datos):
            if isinstance(elemento, dict):
                name = (
                    elemento.get("name")
                    or elemento.get("displayName")
                    or elemento.get("title")
                )
                val = elemento.get("value") or elemento.get("displayValue")
                if name and val is not None:
                    resultado[f"CAMPO_CUSTOM_{str(name).strip().upper()}"] = val
                else:
                    deconstruir_diccionario(elemento, f"{prefijo}_{i}", resultado)
            else:
                resultado[prefijo] = datos
    else:
        resultado[prefijo] = datos


def obtener_atributos_en_lote_acc(
    client_id: str,
    client_secret: str,
    project_id: str,
    version_ids: list[str],
    campos_personalizados: dict,
) -> dict:
    mapa_attrs = {}
    if not project_id or not version_ids or not campos_personalizados:
        return mapa_attrs

    proj_sin_b = project_id.replace("b.", "")
    url_batch = (
        f"https://developer.api.autodesk.com/bim360/docs/v1/projects/"
        f"{proj_sin_b}/versions:batch-get"
    )
    campos_objetivo = set(str(k) for k in campos_personalizados.keys())

    for i in range(0, len(version_ids), 50):
        lote = version_ids[i : i + 50]
        for intento in range(5):
            token = asegurar_token_acc(client_id, client_secret)
            if not token:
                break
            headers = {
                "Authorization": f"Bearer {token}",
                "Content-Type": "application/json",
            }
            try:
                r = SESION_HTTP.post(url_batch, headers=headers, json={"urns": lote}, timeout=45)
                if r.status_code == 429:
                    espera = int(r.headers.get("Retry-After", 3 * (intento + 1)))
                    time.sleep(espera)
                    continue
                if r.status_code == 200:
                    for res_v in r.json().get("results", []):
                        vid = str(res_v.get("urn", "")).strip()
                        vals = {}
                        for attr in res_v.get("customAttributes", []) or []:
                            aid = str(attr.get("id", ""))
                            if aid in campos_objetivo:
                                val = attr.get("value")
                                vals[f"CAMPO_CUSTOM_{aid}"] = "" if val is None else str(val).strip()
                        if vid:
                            mapa_attrs[vid] = vals
                    break
                if r.status_code in (500, 502, 503, 504):
                    time.sleep(2 * (intento + 1))
                    continue
                break
            except requests.exceptions.RequestException:
                time.sleep(2 * (intento + 1))

    return mapa_attrs


def escanear_recursivo_acc(
    client_id: str,
    client_secret: str,
    project_id: str,
    folder_id: str,
    lista_datos: list,
    longitud_maxima: int,
    ids_excluidos: set,
    campos_personalizados: dict,
    ruta_actual: str = "Raíz",
):
    if not project_id or not folder_id or folder_id in ids_excluidos:
        return

    encoded_fid = urllib.parse.quote(folder_id, safe="")
    url_api = (
        f"https://developer.api.autodesk.com/data/v1/projects/{project_id}/"
        f"folders/{encoded_fid}/contents"
    )

    while url_api:
        res = None
        for intento in range(5):
            token = asegurar_token_acc(client_id, client_secret)
            if not token:
                return
            for region in ("US", "EMEA"):
                headers = {"Authorization": f"Bearer {token}", "x-ads-region": region}
                try:
                    r = SESION_HTTP.get(url_api, headers=headers, timeout=30)
                    if r.status_code == 200:
                        res = r
                        break
                    if r.status_code == 429:
                        espera = int(r.headers.get("Retry-After", 4 * (intento + 1)))
                        time.sleep(espera)
                        res = None
                        break
                    res = r
                except requests.exceptions.RequestException:
                    time.sleep(2 * (intento + 1))
                    res = None
                    break
            if res is not None and res.status_code == 200:
                break

        if res is None or res.status_code != 200:
            break

        data = res.json()
        items_pdf = []
        for item in data.get("data", []):
            tipo = item.get("type")
            name = str(item.get("attributes", {}).get("displayName", "Sin Nombre")).strip()
            if tipo == "folders":
                sub_id = str(item.get("id", "")).replace("%3A", ":")
                if sub_id in ids_excluidos:
                    continue
                if len(name) <= longitud_maxima:
                    escanear_recursivo_acc(
                        client_id=client_id,
                        client_secret=client_secret,
                        project_id=project_id,
                        folder_id=sub_id,
                        lista_datos=lista_datos,
                        longitud_maxima=longitud_maxima,
                        ids_excluidos=ids_excluidos,
                        campos_personalizados=campos_personalizados,
                        ruta_actual=f"{ruta_actual} > {name}",
                    )
            elif tipo == "items" and ".pdf" in name.lower():
                items_pdf.append((item, name))

        if items_pdf:
            vids_lote = []
            registros_lote = []
            for it, nom in items_pdf:
                item_id = str(it.get("id", "")).strip()
                url_webview = (
                    it.get("links", {}).get("webView", {}).get("href", "")
                    if isinstance(it.get("links"), dict)
                    else ""
                )
                vid = (
                    it.get("relationships", {})
                    .get("tip", {})
                    .get("data", {})
                    .get("id", "")
                )
                reg = {
                    "NOMBRE_DEL_ARCHIVO": nom,
                    "RUTA_EN_AUTODESK": ruta_actual,
                    "ITEM_ID": item_id,
                    "URL_DOC": str(url_webview or "").strip(),
                    "_VID": vid,
                }
                deconstruir_diccionario(it, "ITEM", reg)
                registros_lote.append(reg)
                if vid:
                    vids_lote.append(vid)

            mapa_lote = obtener_atributos_en_lote_acc(
                client_id=client_id,
                client_secret=client_secret,
                project_id=project_id,
                version_ids=vids_lote,
                campos_personalizados=campos_personalizados,
            )
            for reg in registros_lote:
                vid = reg.pop("_VID", "")
                if vid in mapa_lote:
                    reg.update(mapa_lote[vid])
                lista_datos.append(reg)

        enlaces = data.get("links", {})
        url_api = enlaces["next"].get("href") if "next" in enlaces else None


def resolver_col_pendiente(df: pd.DataFrame, col_pendiente: str = None):
    if df is None or not col_pendiente:
        return None
    if col_pendiente in df.columns:
        return col_pendiente
    objetivo = str(col_pendiente).strip().upper()
    for c in df.columns:
        if str(c).strip().upper() == objetivo:
            return c
    return None


def obtener_mascara_anulados_o_rechazados(df: pd.DataFrame, col_pendiente: str = "PENDIENTE POR") -> pd.Series:
    """Identifica documentos ANULADOS o RECHAZADOS (excluidos del avance físico)."""
    if df is None or df.empty:
        return pd.Series(dtype=bool)
    mask = pd.Series(False, index=df.index)
    col_pen_real = resolver_col_pendiente(df, col_pendiente)
    if col_pen_real:
        s_pen = df[col_pen_real].fillna("").astype(str).str.strip().str.upper()
        mask = mask | s_pen.str.contains("ANULAD|RECHAZAD", regex=True)
    if "ESTADO" in df.columns:
        s_est = df["ESTADO"].fillna("").astype(str).str.strip().str.upper()
        mask = mask | s_est.str.contains("ANULAD|RECHAZAD", regex=True)
    return mask


def obtener_mascara_cerrados(df: pd.DataFrame, col_pendiente: str = "PENDIENTE POR") -> pd.Series:
    if df is None or df.empty:
        return pd.Series(dtype=bool)
    mask = pd.Series(False, index=df.index)
    col_pen_real = resolver_col_pendiente(df, col_pendiente)
    if col_pen_real:
        s_pen = df[col_pen_real].fillna("").astype(str).str.strip().str.upper()
        mask = mask | (s_pen == "CERRADO")
    if "ESTADO" in df.columns:
        s_est = df["ESTADO"].fillna("").astype(str).str.strip().str.upper()
        mask = mask | (s_est == "CERRADO")
    return mask


def calcular_avance_revision_fila(rev_val, estado_val, pendiente_val) -> float:
    """
    Reglas de avance físico por revisión:
    - ANULADO o RECHAZADO -> np.nan (sale fuera del avance físico y no tiene porcentaje calculable)
    - Revisión literal (ej. A, B, C, PA) -> 65.0%
    - Revisión numérica (ej. 0, 1, 2) + Cerrado -> 100.0%
    - Revisión numérica (ej. 0, 1, 2) + Abierto -> 95.0%
    """
    est_u = str("" if pd.isna(estado_val) else estado_val).strip().upper()
    pen_u = str("" if pd.isna(pendiente_val) else pendiente_val).strip().upper()
    rev_u = str("" if pd.isna(rev_val) else rev_val).strip().upper()

    if any(k in est_u for k in ("ANULAD", "RECHAZAD")) or any(k in pen_u for k in ("ANULAD", "RECHAZAD")):
        return np.nan

    rev_limpia = re.sub(r"^REV[\.\s\-_:]*", "", rev_u).strip()
    if not rev_limpia or rev_limpia in ("NAN", "NONE", "NULL", "-"):
        return 0.0

    es_cerrado = (est_u == "CERRADO") or (pen_u == "CERRADO")

    if re.fullmatch(r"\d+", rev_limpia):
        return 100.0 if es_cerrado else 95.0

    if re.fullmatch(r"[A-Z]+", rev_limpia):
        return 65.0

    if rev_limpia[0].isdigit():
        return 100.0 if es_cerrado else 95.0
    return 65.0


def enriquecer_df_avance_y_dias(df: pd.DataFrame, col_pendiente: str = "PENDIENTE POR") -> pd.DataFrame:
    """Normaliza DIAS (0 para CERRADO/ANULADO/RECHAZADO) y calcula AVANCE_FISICO (%)."""
    if df is None or df.empty:
        return df
    out = df.copy()
    col_pen_real = resolver_col_pendiente(out, col_pendiente)

    mask_excl = obtener_mascara_anulados_o_rechazados(out, col_pendiente)
    mask_cerr = obtener_mascara_cerrados(out, col_pendiente)

    if "DIAS" in out.columns:
        out["DIAS"] = pd.to_numeric(out["DIAS"], errors="coerce").fillna(0).round(0).astype(int)
        out.loc[mask_excl | mask_cerr, "DIAS"] = 0

    revs = out["REV"] if "REV" in out.columns else pd.Series([""] * len(out), index=out.index)
    ests = out["ESTADO"] if "ESTADO" in out.columns else pd.Series([""] * len(out), index=out.index)
    pens = out[col_pen_real] if col_pen_real else pd.Series([""] * len(out), index=out.index)

    out["AVANCE_FISICO"] = [
        calcular_avance_revision_fila(r, e, p)
        for r, e, p in zip(revs, ests, pens)
    ]
    return out


def construir_resumen_avance_revisiones(
    df_full: pd.DataFrame,
    col_pendiente: str = "PENDIENTE POR",
    no_recibidos_extra: int = 0,
    entregables_por_carpeta: dict | None = None,
    apartados_por_carpeta: dict | None = None,
) -> pd.DataFrame:
    """
    Genera el cuadro resumen de avance físico por revisiones SUBDIVIDIDO POR APARTADO
    y desglosado por carpeta, con SUBTOTAL por apartado y TOTAL GENERAL.
    """
    columnas = [
        "APARTADO",
        "CARPETA",
        "LITERAL (65%)",
        "NUM. ABIERTA (95%)",
        "NUM. CERRADA (100%)",
        "NO RECIBIDOS (0%)",
        "BASE VÁLIDA",
        "AVANCE FÍSICO (%)",
        "EXCLUIDOS (N/A)",
    ]
    ent_map = entregables_por_carpeta or {}
    ap_map = apartados_por_carpeta or {}

    if (df_full is None or df_full.empty) and not ent_map and int(no_recibidos_extra or 0) == 0:
        return pd.DataFrame(columns=columnas)

    df_calc = pd.DataFrame()
    if df_full is not None and not df_full.empty:
        df_calc = enriquecer_df_avance_y_dias(df_full, col_pendiente)
        if "CARPETA" not in df_calc.columns:
            df_calc["CARPETA"] = "General"
        df_calc["CARPETA"] = (
            df_calc["CARPETA"]
            .fillna("General")
            .astype(str)
            .str.strip()
            .replace({"": "General", "nan": "General", "None": "General"})
        )
        if "APARTADO" not in df_calc.columns:
            df_calc["APARTADO"] = df_calc["CARPETA"].map(lambda c: ap_map.get(c, "OPERATIVA"))
        df_calc["APARTADO"] = (
            df_calc["APARTADO"]
            .fillna("OPERATIVA")
            .astype(str)
            .str.strip()
            .replace({"": "OPERATIVA", "nan": "OPERATIVA", "None": "OPERATIVA"})
        )

    pares_ordenados = []
    if not df_calc.empty:
        for _, r_d in df_calc[["APARTADO", "CARPETA"]].drop_duplicates().iterrows():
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
        pares_ordenados = [("OPERATIVA", "General")]

    apartados_unicos = []
    for ap_k, _ in pares_ordenados:
        if ap_k not in apartados_unicos:
            apartados_unicos.append(ap_k)

    filas_salida = []
    tot_g_lit = tot_g_na = tot_g_nc = tot_g_nrec = tot_g_base = tot_g_excl = 0
    suma_g_pesos = 0.0

    for ap_k in apartados_unicos:
        carpetas_ap = [c_k for a_k, c_k in pares_ordenados if a_k == ap_k]
        sub_lit = sub_na = sub_nc = sub_nrec = sub_base = sub_excl = 0
        suma_ap_pesos = 0.0
        filas_ap = []

        for idx_c, carp in enumerate(carpetas_ap):
            if not df_calc.empty:
                sub = df_calc[(df_calc["APARTADO"] == ap_k) & (df_calc["CARPETA"] == carp)]
            else:
                sub = pd.DataFrame()

            if not sub.empty:
                av_s = pd.to_numeric(sub["AVANCE_FISICO"], errors="coerce")
                n_excl = int(av_s.isna().sum())
                av_val = av_s.dropna()
            else:
                n_excl = 0
                av_val = pd.Series(dtype=float)

            c_lit = int((av_val == 65.0).sum())
            c_na = int((av_val == 95.0).sum())
            c_nc = int((av_val == 100.0).sum())

            cant_esp = int(ent_map.get(carp, 0) or 0)
            if cant_esp > 0:
                c_nrec = max(0, cant_esp - len(av_val))
            elif len(pares_ordenados) == 1 and int(no_recibidos_extra or 0) > 0:
                c_nrec = int(no_recibidos_extra)
            else:
                c_nrec = 0

            base_c = len(av_val) + c_nrec
            suma_c = float(av_val.sum())
            av_c = round(suma_c / base_c, 1) if base_c > 0 else 0.0

            filas_ap.append({
                "APARTADO": ap_k if idx_c == 0 else "",
                "CARPETA": carp,
                "LITERAL (65%)": c_lit,
                "NUM. ABIERTA (95%)": c_na,
                "NUM. CERRADA (100%)": c_nc,
                "NO RECIBIDOS (0%)": c_nrec,
                "BASE VÁLIDA": base_c,
                "AVANCE FÍSICO (%)": av_c,
                "EXCLUIDOS (N/A)": n_excl,
            })

            sub_lit += c_lit
            sub_na += c_na
            sub_nc += c_nc
            sub_nrec += c_nrec
            sub_base += base_c
            sub_excl += n_excl
            suma_ap_pesos += suma_c

        av_ap = round(suma_ap_pesos / sub_base, 1) if sub_base > 0 else 0.0
        filas_salida.extend(filas_ap)
        filas_salida.append({
            "APARTADO": ap_k,
            "CARPETA": f"SUBTOTAL — {ap_k}",
            "LITERAL (65%)": sub_lit,
            "NUM. ABIERTA (95%)": sub_na,
            "NUM. CERRADA (100%)": sub_nc,
            "NO RECIBIDOS (0%)": sub_nrec,
            "BASE VÁLIDA": sub_base,
            "AVANCE FÍSICO (%)": av_ap,
            "EXCLUIDOS (N/A)": sub_excl,
        })

        tot_g_lit += sub_lit
        tot_g_na += sub_na
        tot_g_nc += sub_nc
        tot_g_nrec += sub_nrec
        tot_g_base += sub_base
        tot_g_excl += sub_excl
        suma_g_pesos += suma_ap_pesos

    if len(apartados_unicos) > 1 or len(filas_salida) > 2:
        av_tot_g = round(suma_g_pesos / tot_g_base, 1) if tot_g_base > 0 else 0.0
        filas_salida.append({
            "APARTADO": "",
            "CARPETA": "TOTAL GENERAL",
            "LITERAL (65%)": tot_g_lit,
            "NUM. ABIERTA (95%)": tot_g_na,
            "NUM. CERRADA (100%)": tot_g_nc,
            "NO RECIBIDOS (0%)": tot_g_nrec,
            "BASE VÁLIDA": tot_g_base,
            "AVANCE FÍSICO (%)": av_tot_g,
            "EXCLUIDOS (N/A)": tot_g_excl,
        })

    return pd.DataFrame(filas_salida)
