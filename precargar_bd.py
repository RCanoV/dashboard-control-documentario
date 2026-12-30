import os
import json
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd

from modulo_bd import (
    bd_disponible,
    inicializar_bd,
    guardar_documentos_bd,
    depurar_cortes_antiguos_bd,
)
from modulo_acc import (
    obtener_hora_peru,
    obtener_periodo_actual,
    asegurar_token_acc,
    extraer_project_y_folder_id,
    escanear_recursivo_acc,
    enriquecer_df_avance_y_dias,
)

CLIENT_ID = os.environ.get("CLIENT_ID", "").strip()
CLIENT_SECRET = os.environ.get("CLIENT_SECRET", "").strip()
RUTA_ESTRUCTURA = "estructura_proyectos.json"
MAX_HILOS = 5


def listar_carpetas(estructura: dict) -> list[dict]:
    items = []
    for alcance, subs in (estructura or {}).items():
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
                            items.append({
                                "alcance": alcance,
                                "subproyecto": sub_nom,
                                "tipo_obra": tipo_obra,
                                "contrato": cont_nom,
                                "carpeta": carp_nom,
                                "grupo_carpeta": grupo,
                                "url": str(c.get("url", "")).strip(),
                                "longitud_maxima": int(c.get("longitud_maxima", 10) or 10),
                                "urls_excluidas": info_cont.get("urls_excluidas", []),
                                "campos_personalizados": info_cont.get("campos_personalizados") or cfg_sub.get("campos_personalizados", {}),
                                "id_campo_fecha": str(info_cont.get("id_campo_fecha") or cfg_sub.get("id_campo_fecha", "6011839")),
                                "id_campo_pendiente": str(info_cont.get("id_campo_pendiente") or cfg_sub.get("id_campo_pendiente", "6011840")),
                            })
    return items


def _procesar_una_carpeta(item: dict, periodo_corte: str, fecha_hoy_ts: pd.Timestamp) -> tuple[str, int]:
    etiqueta = f"[{item['grupo_carpeta']}] {item['contrato']} -> {item['carpeta']}"
    project_id, fid = extraer_project_y_folder_id(item["url"])
    if not project_id or not fid:
        return f"⚠️ URL inválida: {etiqueta}", 0

    ids_excl = {extraer_project_y_folder_id(u)[1] for u in item["urls_excluidas"] if u}
    campos_pers = item["campos_personalizados"] or {}
    id_fecha = item["id_campo_fecha"]
    id_pend = item["id_campo_pendiente"]
    col_pend = str(campos_pers.get(id_pend, "PENDIENTE POR")).strip().upper()

    datos_carpeta = []
    escanear_recursivo_acc(
        client_id=CLIENT_ID,
        client_secret=CLIENT_SECRET,
        project_id=project_id,
        folder_id=fid,
        lista_datos=datos_carpeta,
        longitud_maxima=item["longitud_maxima"],
        ids_excluidos=ids_excl,
        campos_personalizados=campos_pers,
        ruta_actual=item["carpeta"],
    )

    if not datos_carpeta:
        return f"ℹ️ Sin PDFs: {etiqueta}", 0

    df = pd.DataFrame(datos_carpeta)
    if "ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION" not in df.columns:
        df["ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION"] = ""
    if "URL_DOC" not in df.columns:
        df["URL_DOC"] = ""

    for cid in campos_pers.keys():
        col_c = f"CAMPO_CUSTOM_{cid}"
        if col_c not in df.columns:
            df[col_c] = pd.NaT if str(cid) == str(id_fecha) else ""

    col_fecha_raw = f"CAMPO_CUSTOM_{id_fecha}"
    if col_fecha_raw in df.columns:
        fechas_conv = pd.to_datetime(df[col_fecha_raw], errors="coerce")
        if fechas_conv.dt.tz is not None:
            fechas_conv = fechas_conv.dt.tz_localize(None)
        df["DIAS"] = (fecha_hoy_ts - fechas_conv).dt.days
        df[col_fecha_raw] = fechas_conv.dt.strftime("%d/%m/%Y").fillna("")
    else:
        df["DIAS"] = 0

    renombres = {
        "NOMBRE_DEL_ARCHIVO": "CODIGO",
        "ITEM_ATTRIBUTES_EXTENSION_DATA_DESCRIPTION": "DESCRIPCION",
    }
    for cid, nom_col in campos_pers.items():
        renombres[f"CAMPO_CUSTOM_{cid}"] = str(nom_col).strip().upper()
    df = df.rename(columns=renombres)
    df.columns = [str(c).strip().upper() for c in df.columns]
    df["GRUPO_CARPETA"] = item["grupo_carpeta"]

    df = enriquecer_df_avance_y_dias(df, col_pend)

    guardados = guardar_documentos_bd(
        df_todo=df,
        periodo_corte=periodo_corte,
        alcance=item["alcance"],
        subproyecto=item["subproyecto"],
        tipo_obra=item["tipo_obra"],
        contrato=item["contrato"],
        carpeta=item["carpeta"],
        reemplazar_carpeta=True,
    )
    return f"✅ {etiqueta}: {guardados} docs guardados", guardados


def main():
    if not bd_disponible():
        raise RuntimeError("DATABASE_URL no está configurada.")
    if not os.path.exists(RUTA_ESTRUCTURA):
        raise FileNotFoundError(f"No existe {RUTA_ESTRUCTURA} en el repositorio.")

    with open(RUTA_ESTRUCTURA, "r", encoding="utf-8") as f:
        estructura = json.load(f)

    carpetas = listar_carpetas(estructura)
    periodo_corte = obtener_periodo_actual()
    fecha_hoy_ts = pd.Timestamp(obtener_hora_peru().date())
    total_carpetas = len(carpetas)
    total_docs_guardados = 0

    print(f"🚀 Iniciando precarga paralela en Supabase | Corte: {periodo_corte} | Carpetas: {total_carpetas}")
    # Se inicializa la BD una sola vez antes de lanzar los hilos
    inicializar_bd()

    if not asegurar_token_acc(CLIENT_ID, CLIENT_SECRET):
        raise RuntimeError("No se pudo obtener token de Autodesk ACC.")

    with ThreadPoolExecutor(max_workers=MAX_HILOS) as executor:
        futuros = {
            executor.submit(_procesar_una_carpeta, item, periodo_corte, fecha_hoy_ts): idx
            for idx, item in enumerate(carpetas, start=1)
        }
        for futuro in as_completed(futuros):
            idx = futuros[futuro]
            try:
                msg, guardados = futuro.result()
                total_docs_guardados += guardados
                print(f"[{idx}/{total_carpetas}] {msg}")
            except Exception as e:
                print(f"❌ [{idx}/{total_carpetas}] Error: {e}")

    eliminados = depurar_cortes_antiguos_bd(dias_retencion=7)
    if eliminados > 0:
        print(f"🧹 Limpieza Supabase: {eliminados} registros antiguos (>7 días) eliminados.")

    print(f"🎉 Precarga finalizada. Total documentos guardados en Supabase: {total_docs_guardados}")


if __name__ == "__main__":
    main()
