import base64
import hashlib
import hmac
import io
import json
import traceback
import urllib.request
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Cruce Libros SII vs ERP", layout="wide")

ARCHIVO_SALIDA_COMPRAS = "Cruce_Compras_Resultado.xlsx"
ARCHIVO_SALIDA_VENTAS = "Cruce_Ventas_Resultado.xlsx"
ARCHIVO_SALIDA_BOLETAS = "Cruce_Boletas_Honorarios_Resultado.xlsx"
PBKDF2_ITERATIONS = 100_000

ENCABEZADOS_SECCION_VENTAS = {
    "FACTURA ELECTRONICA DE VENTAS",
    "FACTURA NO AFECTA O EXENTA ELECTRONICA",
    "FACTURA EXENTA ELECTRONICA DE VENTAS",
    "LIQUIDACION FACTURA ELECTRONICA",
    "LIQUIDACION FACTURA ELECTRONICA DE VENTAS",
    "NOTA DE CREDITO ELECTRONICA",
    "NOTA DE CREDITO ELECTRONICA DE VENTAS",
    "NOTA DE DEBITO ELECTRONICA",
    "NOTA DE DEBITO ELECTRONICA DE VENTAS",
    "BOLETA ELECTRONICA",
    "BOLETA ELECTRONICA DE VENTAS",
    "BOLETA EXENTA ELECTRONICA",
    "BOLETA EXENTA ELECTRONICA DE VENTAS",
    "BOLETA DE HONORARIOS ELECTRONICA",
}


def _obtener_cfg_usuario(usuario: str):
    try:
        auth_cfg = st.secrets.get("auth")
    except Exception:
        return None
    if auth_cfg is None or not hasattr(auth_cfg, "get"):
        return None
    users_cfg = auth_cfg.get("users")
    if users_cfg is None or not hasattr(users_cfg, "get"):
        return None
    cfg = users_cfg.get(usuario)
    return cfg if hasattr(cfg, "get") else None


def verificar_credenciales(usuario: str, password: str) -> bool:
    usuario = (usuario or "").strip()
    if not usuario or not password:
        return False

    cfg = _obtener_cfg_usuario(usuario)
    if cfg is None:
        return False

    salt_hex = str(cfg.get("salt", "")).strip()
    expected_hash = str(cfg.get("password_hash", "")).strip().lower()
    if not salt_hex or not expected_hash:
        return False

    try:
        salt_bytes = bytes.fromhex(salt_hex)
    except ValueError:
        return False

    computed_hash = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt_bytes,
        PBKDF2_ITERATIONS,
    ).hex()

    return hmac.compare_digest(computed_hash, expected_hash)


def pantalla_login() -> bool:
    if st.session_state.get("autenticado"):
        return True

    st.title("Iniciar sesión")
    st.caption("Cruce de Libros (SII vs Sistema Contable)")

    with st.form("form_login"):
        usuario = st.text_input("Usuario")
        password = st.text_input("Contraseña", type="password")
        entrar = st.form_submit_button("Entrar")

    if entrar:
        if verificar_credenciales(usuario, password):
            st.session_state["autenticado"] = True
            st.session_state["usuario"] = usuario.strip()
            st.rerun()
        else:
            st.error("Usuario o contraseña incorrectos.")

    return False


def limpiar_rut(rut):
    if pd.isna(rut):
        return ""
    return str(rut).replace(".", "").replace(" ", "").strip().upper()


def limpiar_folio(folio):
    if pd.isna(folio):
        return ""
    texto = str(folio).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto.lstrip("0")


def _normalizar_texto(texto):
    if pd.isna(texto):
        return ""
    t = (
        str(texto)
        .upper()
        .replace(".", " ")
        .replace("-", " ")
        .replace("É", "E")
        .replace("Ó", "O")
        .strip()
    )
    return " ".join(t.split())


def mapear_tipo_doc(texto):
    t = _normalizar_texto(texto)
    if not t:
        return ""
    if t in {"33", "34", "39", "41", "43", "46", "56", "61"}:
        return t

    if "BOLETA" in t:
        if "41" in t or "EXENTA" in t:
            return "41"
        return "39"
    if "61" in t or "CREDITO" in t or "NCE" in t or t.startswith("N C") or "NC " in t:
        return "61"
    if "56" in t or "DEBITO" in t or "NDE" in t or t.startswith("N D") or "ND " in t:
        return "56"
    if "43" in t or "LIQUIDACION" in t or "LIQ " in t:
        return "43"
    if "46" in t or ("COMPRA" in t and ("FACTURA" in t or "FACT" in t)):
        return "46"
    if "34" in t or "EXENTA" in t:
        return "34"
    if "33" in t or "ELEC" in t or "FACTURA" in t or "FACT" in t:
        return "33"
    return t


def es_codigo_boleta(codigo: str) -> bool:
    return str(codigo).strip() in {"39", "41"}


def _es_encabezado_seccion_ventas(col0_norm: str) -> bool:
    if not col0_norm or col0_norm.startswith("SUBTOTAL") or col0_norm.startswith("TOTAL"):
        return False
    if col0_norm in ENCABEZADOS_SECCION_VENTAS:
        return True
    return col0_norm.startswith((
        "NOTA DE CREDITO",
        "NOTA DE DEBITO",
        "LIQUIDACION",
        "FACTURA",
        "BOLETA",
    ))


def leer_csv_sii(archivo_subido):
    raw_bytes = archivo_subido.getvalue()
    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            df = pd.read_csv(
                io.BytesIO(raw_bytes),
                sep=";",
                encoding=encoding,
                index_col=False,
                dtype=str,
            )
            break
        except UnicodeDecodeError:
            continue
    else:
        df = pd.read_csv(
            io.BytesIO(raw_bytes),
            sep=";",
            encoding="latin-1",
            errors="replace",
            index_col=False,
            dtype=str,
        )

    df.columns = [str(c).strip() for c in df.columns]
    return df.loc[:, [c for c in df.columns if c and not c.startswith("Unnamed:")]]


def leer_planilla_erp(archivo_subido):
    nombre = (archivo_subido.name or "").lower()
    data = io.BytesIO(archivo_subido.getvalue())
    if nombre.endswith(".ods"):
        return pd.read_excel(data, engine="odf", header=None)
    return pd.read_excel(data, header=None)


def _buscar_columna(df, candidatos):
    mapa_lower = {c.lower(): c for c in df.columns}
    for cand in candidatos:
        if cand in df.columns:
            return cand
        if cand.lower() in mapa_lower:
            return mapa_lower[cand.lower()]
    return None


def _a_numero_sii(serie):
    limpia = (
        serie.fillna("0")
        .astype(str)
        .str.replace(" ", "", regex=False)
        .str.replace("-", "0", regex=False)
    )
    return pd.to_numeric(limpia, errors="coerce").fillna(0)


def _a_numero_celda(valor) -> float:
    if valor is None or pd.isna(valor):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).strip().replace(" ", "")
    if texto.startswith("(") and texto.endswith(")"):
        texto = "-" + texto[1:-1]
    texto = (
        texto.replace(".", "").replace(",", ".")
        if "." in texto and "," in texto
        else texto.replace(",", ".")
    )
    if not texto or texto == "-":
        return 0.0
    num = pd.to_numeric(texto, errors="coerce")
    return 0.0 if pd.isna(num) else float(num)


def _parsear_erp_compras(df_xls_raw):
    mask = pd.to_numeric(df_xls_raw[0], errors="coerce").notna()
    df_docs = df_xls_raw[mask].copy()
    cols = [
        "Correlativo", "Folio_ERP", "Tipo_Doc_Texto", "Tipo_Doc_Limpio", "Fecha_ERP",
        "RUT_ERP", "Contraparte_ERP", "Exento_ERP", "Neto_ERP", "IVA_ERP", "Total_ERP"
    ]
    if df_docs.empty:
        return pd.DataFrame(columns=cols)
    tipo_txt = df_docs[2].astype(str).str.strip()
    return pd.DataFrame({
        "Correlativo": df_docs[0],
        "Folio_ERP": df_docs[1].apply(limpiar_folio),
        "Tipo_Doc_Texto": tipo_txt,
        "Tipo_Doc_Limpio": tipo_txt.apply(mapear_tipo_doc),
        "Fecha_ERP": df_docs[3],
        "RUT_ERP": df_docs[6].apply(limpiar_rut),
        "Contraparte_ERP": df_docs[7],
        "Exento_ERP": df_docs[8].apply(_a_numero_celda),
        "Neto_ERP": df_docs[9].apply(_a_numero_celda),
        "IVA_ERP": df_docs[10].apply(_a_numero_celda),
        "Total_ERP": df_docs[21].apply(_a_numero_celda),
    })


def _parsear_erp_ventas(df_xls_raw):
    seccion_actual = ""
    filas = []

    for _, row in df_xls_raw.iterrows():
        col0 = "" if pd.isna(row.get(0)) else str(row.get(0)).strip()
        col0_norm = _normalizar_texto(col0)

        if _es_encabezado_seccion_ventas(col0_norm):
            seccion_actual = col0
            continue

        if col0_norm in {"SUBTOTALES", "TOTALES", "FECHA", ""}:
            continue

        folio_raw = row.get(1)
        rut_raw = row.get(5)
        if pd.isna(folio_raw) or pd.isna(rut_raw):
            continue
        folio_str = str(folio_raw).strip()
        if folio_str.endswith(".0"):
            folio_str = folio_str[:-2]
        if not folio_str.isdigit():
            continue

        tipo_texto = seccion_actual or "FACTURA ELECTRONICA DE VENTAS"
        filas.append({
            "Correlativo": "",
            "Folio_ERP": limpiar_folio(folio_str),
            "Tipo_Doc_Texto": tipo_texto,
            "Tipo_Doc_Limpio": mapear_tipo_doc(tipo_texto),
            "Fecha_ERP": col0,
            "RUT_ERP": limpiar_rut(rut_raw),
            "Contraparte_ERP": row.get(6),
            "Exento_ERP": _a_numero_celda(row.get(7)),
            "Neto_ERP": _a_numero_celda(row.get(8)),
            "IVA_ERP": _a_numero_celda(row.get(9)),
            "Total_ERP": _a_numero_celda(row.get(20)),
        })

    cols = [
        "Correlativo", "Folio_ERP", "Tipo_Doc_Texto", "Tipo_Doc_Limpio", "Fecha_ERP",
        "RUT_ERP", "Contraparte_ERP", "Exento_ERP", "Neto_ERP", "IVA_ERP", "Total_ERP"
    ]
    return pd.DataFrame(filas, columns=cols) if filas else pd.DataFrame(columns=cols)


def ejecutar_cruce(sii_upload, excel_upload, modo="compras", incluir_comision_liq=True):
    df_sii = leer_csv_sii(sii_upload)

    col_tipo = _buscar_columna(df_sii, ["Tipo Doc", "Tipo Documento", "Nro"])
    col_folio = _buscar_columna(df_sii, ["Folio"])
    col_fecha = _buscar_columna(df_sii, ["Fecha Docto", "Fecha Documento"])
    col_rut_sii = _buscar_columna(
        df_sii,
        (
            ["Rut cliente", "RUT Cliente", "RUT Contraparte", "RUT Proveedor", "Rut"]
            if modo == "ventas"
            else ["RUT Proveedor", "RUT Contraparte", "Rut cliente", "RUT Cliente", "Rut"]
        ),
    )
    if not col_rut_sii or not col_folio or not col_tipo:
        raise ValueError(f"Columnas insuficientes en SII: {list(df_sii.columns)}")

    col_razon_sii = _buscar_columna(
        df_sii, ["Razon Social", "Razón Social", "Nombre Cliente", "Cliente"]
    )
    col_exento = _buscar_columna(df_sii, ["Monto Exento"])
    col_neto = _buscar_columna(df_sii, ["Monto Neto"])
    col_iva_sii = _buscar_columna(df_sii, ["Monto IVA Recuperable", "Monto IVA"])
    col_total_sii = _buscar_columna(df_sii, ["Monto total", "Monto Total"])

    df_sii["RUT_Limpio"] = df_sii[col_rut_sii].apply(limpiar_rut)
    df_sii["Folio_Limpio"] = df_sii[col_folio].apply(limpiar_folio)
    df_sii["Tipo_Doc_Limpio"] = df_sii[col_tipo].apply(mapear_tipo_doc)

    df_sii = df_sii[~df_sii["Tipo_Doc_Limpio"].apply(es_codigo_boleta)].copy()
    df_sii["Llave"] = (
        df_sii["RUT_Limpio"] + "_" + df_sii["Tipo_Doc_Limpio"] + "_" + df_sii["Folio_Limpio"]
    )

    df_sii["Exento_SII"] = _a_numero_sii(df_sii[col_exento]) if col_exento else 0.0
    df_sii["Neto_SII"] = _a_numero_sii(df_sii[col_neto]) if col_neto else 0.0
    df_sii["IVA_SII"] = _a_numero_sii(df_sii[col_iva_sii]) if col_iva_sii else 0.0
    df_sii["Total_SII_Base"] = _a_numero_sii(df_sii[col_total_sii]) if col_total_sii else 0.0

    comision_total = pd.Series(0.0, index=df_sii.index)
    if modo == "ventas" and incluir_comision_liq:
        for c_com in (
            "Neto Comision Liquid. Factura",
            "Exento Comision Liquid. Factura",
            "IVA Comision Liquid. Factura",
        ):
            col_found = _buscar_columna(df_sii, [c_com])
            if col_found:
                comision_total += _a_numero_sii(df_sii[col_found])

    es_liq_sii = df_sii["Tipo_Doc_Limpio"] == "43"
    df_sii["Comision_Liq_SII"] = comision_total.where(es_liq_sii, 0.0)
    df_sii["Total_SII"] = df_sii["Total_SII_Base"] + df_sii["Comision_Liq_SII"]

    df_xls_raw = leer_planilla_erp(excel_upload)
    df_erp = (
        _parsear_erp_ventas(df_xls_raw)
        if modo == "ventas"
        else _parsear_erp_compras(df_xls_raw)
    )
    if df_erp.empty:
        raise ValueError("No se detectaron filas de documentos en la planilla ERP.")

    es_boleta_erp = df_erp["Tipo_Doc_Limpio"].apply(es_codigo_boleta)
    boletas_df = df_erp[es_boleta_erp].copy()
    df_erp_cruce = df_erp[~es_boleta_erp].copy()

    df_erp_cruce["Llave"] = (
        df_erp_cruce["RUT_ERP"]
        + "_"
        + df_erp_cruce["Tipo_Doc_Limpio"]
        + "_"
        + df_erp_cruce["Folio_ERP"]
    )

    cols_sii = ["Llave", "Tipo_Doc_Limpio", col_tipo, col_rut_sii]
    if col_razon_sii:
        cols_sii.append(col_razon_sii)
    if col_fecha:
        cols_sii.append(col_fecha)
    cols_sii.extend([
        col_folio, "Exento_SII", "Neto_SII", "IVA_SII",
        "Comision_Liq_SII", "Total_SII_Base", "Total_SII",
    ])
    sii_corto = df_sii[cols_sii].rename(columns={"Tipo_Doc_Limpio": "Tipo_Doc_SII"})

    cruce = pd.merge(
        sii_corto,
        df_erp_cruce[[
            "Llave", "Tipo_Doc_Limpio", "Correlativo", "Tipo_Doc_Texto",
            "RUT_ERP", "Contraparte_ERP", "Folio_ERP",
            "Exento_ERP", "Neto_ERP", "IVA_ERP", "Total_ERP",
        ]].rename(columns={"Tipo_Doc_Limpio": "Tipo_Doc_ERP"}),
        on="Llave",
        how="outer",
        indicator=True,
    )

    cruce["Codigo_SII"] = cruce["Tipo_Doc_SII"].fillna(cruce["Tipo_Doc_ERP"]).fillna("")
    cruce["Total_SII"] = cruce["Total_SII"].fillna(0)
    cruce["Total_ERP"] = cruce["Total_ERP"].fillna(0)

    es_nc = cruce["Codigo_SII"] == "61"
    monto_sii_cmp = cruce["Total_SII"].where(~es_nc, cruce["Total_SII"].abs())
    monto_erp_cmp = cruce["Total_ERP"].where(~es_nc, cruce["Total_ERP"].abs())
    cruce["Diferencia_Total"] = monto_sii_cmp - monto_erp_cmp

    def estado(row):
        if row["_merge"] == "left_only":
            return "FALTA EN SISTEMA CONTABLE (Solo en SII)"
        if row["_merge"] == "right_only":
            return "FALTA EN SII (Solo en Sistema Contable)"
        if abs(row["Diferencia_Total"]) > 1:
            return "DIFERENCIA EN MONTO"
        return "OK - CUADRADO"

    cruce["Estado_Cruce"] = cruce.apply(estado, axis=1)
    detalle_df = cruce.drop(columns=["_merge", "Llave", "Tipo_Doc_SII", "Tipo_Doc_ERP"])
    boletas_df = boletas_df.drop(columns=["Tipo_Doc_Limpio"], errors="ignore")
    return detalle_df, boletas_df


def generar_excel_multichoja(detalle_df, diferencias_df, boletas_df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        detalle_df.to_excel(writer, index=False, sheet_name="Detalle_General")
        diferencias_df.to_excel(writer, index=False, sheet_name="Diferencias_y_Faltantes")
        boletas_df.to_excel(writer, index=False, sheet_name="Boletas_ERP")
    return buffer.getvalue()


def _extraer_boletas_con_gemini(imagen_upload, categoria_esperada: str) -> tuple[list, str]:
    api_key = ""
    try:
        api_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        api_key = ""
    if not api_key:
        return [], "Falta GEMINI_API_KEY en Secrets."

    mime = imagen_upload.type or "image/png"
    b64 = base64.b64encode(imagen_upload.getvalue()).decode("ascii")

    lado_rut = "Receptor" if categoria_esperada == "BTE" else "Emisor"
    prompt = (
        f"Lee esta captura del SII ({categoria_esperada}). "
        f"Extrae SOLO las filas VIGENTES (ignora ANUL). Usa el RUT del {lado_rut} como 'rut' "
        "y el nombre correspondiente como 'nombre'. "
        "Responde ÚNICAMENTE un JSON array con objetos: "
        '[{"folio":"","fecha":"","rut":"","nombre":"","bruto":0,"retenido":0,"pagado":0}]. '
        "Montos enteros sin puntos."
    )
    payload = {
        "contents": [{
            "parts": [
                {"text": prompt},
                {"inline_data": {"mime_type": mime, "data": b64}},
            ]
        }]
    }
    url = (
        "https://generativelanguage.googleapis.com/v1beta/models/"
        f"gemini-2.5-flash:generateContent?key={api_key}"
    )
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except Exception as exc:
        return [], f"Error llamando a Gemini ({categoria_esperada}): {exc}"

    texto = (
        data.get("candidates", [{}])[0]
        .get("content", {})
        .get("parts", [{}])[0]
        .get("text", "")
    ).strip()
    if texto.startswith("```"):
        texto = texto.split("\n", 1)[-1].rsplit("```", 1)[0].strip()

    try:
        filas = json.loads(texto)
    except Exception as exc:
        return [], f"Respuesta JSON inválida en {categoria_esperada}: {exc}"

    resultado = []
    for f in filas:
        resultado.append({
            "Categoria": categoria_esperada,
            "Folio": limpiar_folio(f.get("folio", "")),
            "Fecha": str(f.get("fecha", "")).strip(),
            "RUT": limpiar_rut(f.get("rut", "")),
            "Nombre": str(f.get("nombre", "")).strip(),
            "Bruto": _a_numero_celda(f.get("bruto", 0)),
            "Retenido": _a_numero_celda(f.get("retenido", 0)),
            "Pagado": _a_numero_celda(f.get("pagado", 0)),
        })
    return resultado, ""


def _parsear_erp_honorarios(df_xls_raw):
    seccion_actual = "BHE"
    filas = []

    for _, row in df_xls_raw.iterrows():
        col0 = "" if pd.isna(row.get(0)) else str(row.get(0)).strip()
        col0_norm = _normalizar_texto(col0)

        if "SS TERCERO" in col0_norm or "SERVICIO" in col0_norm:
            seccion_actual = "BTE"
            continue
        if "HONORARIO" in col0_norm and "SUBTOTAL" not in col0_norm:
            seccion_actual = "BHE"
            continue

        folio_raw = row.get(4)
        rut_raw = row.get(6)
        if pd.isna(folio_raw) or pd.isna(rut_raw):
            continue
        folio_str = str(folio_raw).strip()
        if folio_str.endswith(".0"):
            folio_str = folio_str[:-2]
        if not folio_str.isdigit():
            continue

        tipo_doc_norm = _normalizar_texto(row.get(5))
        if "SS TERCERO" in tipo_doc_norm or "SERVICIO" in tipo_doc_norm:
            categoria = "BTE"
        elif "HONORARIO" in tipo_doc_norm:
            categoria = "BHE"
        else:
            categoria = seccion_actual

        filas.append({
            "Categoria": categoria,
            "Correlativo": "" if pd.isna(row.get(1)) else str(row.get(1)).strip(),
            "Folio": limpiar_folio(folio_str),
            "Fecha": col0,
            "RUT": limpiar_rut(rut_raw),
            "Nombre": "" if pd.isna(row.get(7)) else str(row.get(7)).strip(),
            "Bruto_ERP": _a_numero_celda(row.get(8)),
            "Retenido_ERP": _a_numero_celda(row.get(9)),
            "Pagado_ERP": _a_numero_celda(row.get(11)),
        })

    cols = [
        "Categoria", "Correlativo", "Folio", "Fecha", "RUT", "Nombre",
        "Bruto_ERP", "Retenido_ERP", "Pagado_ERP"
    ]
    return pd.DataFrame(filas, columns=cols) if filas else pd.DataFrame(columns=cols)


def _normalizar_tabla_sii_boletas(df_sii: pd.DataFrame) -> pd.DataFrame:
    cols = ["Categoria", "Folio", "Fecha", "RUT", "Nombre", "Bruto", "Retenido", "Pagado"]
    if df_sii is None or df_sii.empty:
        return pd.DataFrame(columns=cols)

    out = df_sii.copy()
    for c in cols:
        if c not in out.columns:
            out[c] = ""

    out["Categoria"] = out["Categoria"].fillna("BHE").astype(str).str.strip().str.upper()
    out.loc[out["Categoria"].str.contains("BTE|SERV|TERC", na=False), "Categoria"] = "BTE"
    out.loc[out["Categoria"].str.contains("BHE|HON", na=False), "Categoria"] = "BHE"

    out["Folio"] = out["Folio"].apply(limpiar_folio)
    out["RUT"] = out["RUT"].apply(limpiar_rut)
    out["Fecha"] = out["Fecha"].fillna("").astype(str).str.strip()
    out["Nombre"] = out["Nombre"].fillna("").astype(str).str.strip()
    for m in ("Bruto", "Retenido", "Pagado"):
        out[m] = out[m].apply(_a_numero_celda)

    return out[cols]


def _cruzar_boletas_honorarios(df_sii_img: pd.DataFrame, df_erp: pd.DataFrame) -> pd.DataFrame:
    sii = _normalizar_tabla_sii_boletas(df_sii_img)
    sii["Llave"] = sii["Categoria"] + "_" + sii["RUT"] + "_" + sii["Folio"]

    erp = df_erp.copy()
    if erp.empty:
        erp = pd.DataFrame(columns=[
            "Categoria", "Correlativo", "Folio", "Fecha", "RUT", "Nombre",
            "Bruto_ERP", "Retenido_ERP", "Pagado_ERP", "Llave"
        ])
    else:
        erp["Categoria"] = erp["Categoria"].fillna("BHE").astype(str).str.strip().str.upper()
        erp["Folio"] = erp["Folio"].apply(limpiar_folio)
        erp["RUT"] = erp["RUT"].apply(limpiar_rut)
        for m in ("Bruto_ERP", "Retenido_ERP", "Pagado_ERP"):
            erp[m] = erp[m].apply(_a_numero_celda)
        erp["Llave"] = erp["Categoria"] + "_" + erp["RUT"] + "_" + erp["Folio"]

    cruce = pd.merge(
        sii.rename(columns={
            "Categoria": "Categoria_SII",
            "Folio": "Folio_SII",
            "Fecha": "Fecha_SII",
            "RUT": "RUT_SII",
            "Nombre": "Nombre_SII",
            "Bruto": "Bruto_SII",
            "Retenido": "Retenido_SII",
            "Pagado": "Pagado_SII",
        }),
        erp.rename(columns={
            "Categoria": "Categoria_ERP",
            "Folio": "Folio_ERP",
            "Fecha": "Fecha_ERP",
            "RUT": "RUT_ERP",
            "Nombre": "Nombre_ERP",
        }),
        on="Llave",
        how="outer",
        indicator=True,
    )

    cruce["Categoria"] = cruce["Categoria_SII"].fillna(cruce["Categoria_ERP"]).fillna("")
    cruce["Folio"] = cruce["Folio_SII"].fillna(cruce["Folio_ERP"]).fillna("")
    cruce["RUT"] = cruce["RUT_SII"].fillna(cruce["RUT_ERP"]).fillna("")
    for col in (
        "Bruto_SII", "Retenido_SII", "Pagado_SII",
        "Bruto_ERP", "Retenido_ERP", "Pagado_ERP",
    ):
        if col not in cruce.columns:
            cruce[col] = 0.0
        cruce[col] = cruce[col].fillna(0.0)

    cruce["Dif_Bruto"] = cruce["Bruto_SII"] - cruce["Bruto_ERP"]
    cruce["Dif_Retenido"] = cruce["Retenido_SII"] - cruce["Retenido_ERP"]
    cruce["Dif_Pagado"] = cruce["Pagado_SII"] - cruce["Pagado_ERP"]

    def estado(row):
        if row["_merge"] == "left_only":
            return "FALTA EN ERP (Solo en Foto SII)"
        if row["_merge"] == "right_only":
            return "FALTA EN SII (Solo en Excel ERP)"
        if (
            abs(row["Dif_Bruto"]) > 1
            or abs(row["Dif_Retenido"]) > 1
            or abs(row["Dif_Pagado"]) > 1
        ):
            return "DIFERENCIA EN MONTO"
        return "OK - CUADRADO"

    cruce["Estado_Cruce"] = cruce.apply(estado, axis=1)
    return cruce.drop(columns=["_merge", "Llave"])


def generar_excel_boletas(cruce_df: pd.DataFrame, sii_df: pd.DataFrame, erp_df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        cruce_df.to_excel(writer, index=False, sheet_name="Cruce_Boletas")
        cruce_df[cruce_df["Categoria"] == "BHE"].to_excel(writer, index=False, sheet_name="Cruce_BHE")
        cruce_df[cruce_df["Categoria"] == "BTE"].to_excel(writer, index=False, sheet_name="Cruce_BTE")
        sii_df.to_excel(writer, index=False, sheet_name="SII_Fotos_BHE_BTE")
        erp_df.to_excel(writer, index=False, sheet_name="ERP_Honorarios")
    return buffer.getvalue()


def seccion_boletas_honorarios():
    st.subheader("Cruce de Boletas (Honorarios BHE + Servicios BTE)")
    st.caption(
        "Sube las 2 capturas del SII (Honorarios recibidos y Servicios/BTE emitidos) "
        "junto con el Excel del sistema contable."
    )

    c1, c2, c3 = st.columns(3)
    foto_bhe = c1.file_uploader("1. Foto SII — Honorarios (BHE)", type=["png", "jpg", "jpeg", "webp"])
    foto_bte = c2.file_uploader("2. Foto SII — Servicios (BTE)", type=["png", "jpg", "jpeg", "webp"])
    excel_hon = c3.file_uploader("3. Excel sistema contable", type=["xlsx", "xls", "ods"])

    if excel_hon is None:
        st.info("Sube el Excel de honorarios para comenzar.")
        return

    df_erp = _parsear_erp_honorarios(leer_planilla_erp(excel_hon))

    filas_fotos = []
    for upload, cat in ((foto_bhe, "BHE"), (foto_bte, "BTE")):
        if upload is not None:
            st.image(upload, caption=f"Foto {cat}: {upload.name}", width=420)
            filas, aviso = _extraer_boletas_con_gemini(upload, cat)
            filas_fotos.extend(filas)
            if aviso:
                st.warning(aviso)

    cols_sii = ["Categoria", "Folio", "Fecha", "RUT", "Nombre", "Bruto", "Retenido", "Pagado"]
    df_sii_base = (
        pd.DataFrame(filas_fotos, columns=cols_sii)
        if filas_fotos
        else pd.DataFrame(columns=cols_sii)
    )

    st.markdown("**Detalle SII extraído de las fotos (editable antes de cruzar):**")
    df_sii_edit = st.data_editor(df_sii_base, num_rows="dynamic", use_container_width=True)

    cruce_df = _cruzar_boletas_honorarios(df_sii_edit, df_erp)

    resumen_cuadratura = []
    for cat in ("BHE", "BTE"):
        sub = cruce_df[cruce_df["Categoria"] == cat]
        resumen_cuadratura.append({
            "Tipo": cat,
            "Bruto_SII": sub["Bruto_SII"].sum(),
            "Bruto_ERP": sub["Bruto_ERP"].sum(),
            "Dif_Bruto": sub["Bruto_SII"].sum() - sub["Bruto_ERP"].sum(),
            "Retenido_SII": sub["Retenido_SII"].sum(),
            "Retenido_ERP": sub["Retenido_ERP"].sum(),
            "Pagado_SII": sub["Pagado_SII"].sum(),
            "Pagado_ERP": sub["Pagado_ERP"].sum(),
        })
    st.subheader("Cuadratura resumida (como planilla)")
    st.dataframe(pd.DataFrame(resumen_cuadratura), use_container_width=True)

    t_all, t_bhe, t_bte = st.tabs(["Todo", "BHE (Honorarios)", "BTE (Servicios)"])
    with t_all:
        st.dataframe(cruce_df, use_container_width=True)
    with t_bhe:
        st.dataframe(cruce_df[cruce_df["Categoria"] == "BHE"], use_container_width=True)
    with t_bte:
        st.dataframe(cruce_df[cruce_df["Categoria"] == "BTE"], use_container_width=True)

    st.download_button(
        label="Descargar Excel Cruce Boletas",
        data=generar_excel_boletas(cruce_df, _normalizar_tabla_sii_boletas(df_sii_edit), df_erp),
        file_name=ARCHIVO_SALIDA_BOLETAS,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def main():
    if not pantalla_login():
        return

    st.title("Cruce de Libros (SII vs Sistema Contable)")
    modo_label = st.radio(
        "Tipo de libro a cruzar",
        ["Compras", "Ventas", "Boletas / Honorarios"],
        horizontal=True,
    )

    if modo_label == "Boletas / Honorarios":
        seccion_boletas_honorarios()
        return

    modo = "ventas" if modo_label == "Ventas" else "compras"

    incluir_comision_liq = True
    if modo == "ventas":
        incluir_comision_liq = st.checkbox(
            "Sumar comisión de Liquidación-Factura (43) al Total SII para cuadrar con ERP",
            value=True,
        )

    col1, col2 = st.columns(2)
    sii_upload = col1.file_uploader(f"1. Subir CSV del SII ({modo_label})", type=["csv"])
    excel_upload = col2.file_uploader(
        f"2. Subir planilla ERP ({modo_label})", type=["xlsx", "xls", "ods"]
    )

    if sii_upload is None or excel_upload is None:
        st.info("Selecciona el CSV del SII y la planilla del sistema contable.")
        return

    try:
        cruce, boletas_df = ejecutar_cruce(
            sii_upload, excel_upload, modo=modo, incluir_comision_liq=incluir_comision_liq
        )
    except Exception as exc:
        st.error(f"No se pudo completar el cruce: {exc}")
        st.code(traceback.format_exc())
        return

    diferencias = cruce[cruce["Estado_Cruce"] != "OK - CUADRADO"].copy()

    st.subheader("Resumen")
    c1, c2 = st.columns(2)
    c1.dataframe(cruce["Estado_Cruce"].value_counts().rename("Cantidad"))
    c2.metric("Boletas separadas a 3.ª hoja (ERP)", len(boletas_df))

    tab1, tab2 = st.tabs(["Detalle del cruce", "Boletas (3.ª hoja)"])

    with tab1:
        estados_disponibles = ["Todos"] + sorted(cruce["Estado_Cruce"].unique().tolist())
        filtro = st.selectbox("Filtrar por estado", estados_disponibles)
        tabla_mostrada = (
            cruce if filtro == "Todos" else cruce[cruce["Estado_Cruce"] == filtro]
        )
        st.dataframe(tabla_mostrada, use_container_width=True)

    with tab2:
        st.dataframe(boletas_df, use_container_width=True)

    archivo_salida = (
        ARCHIVO_SALIDA_VENTAS if modo == "ventas" else ARCHIVO_SALIDA_COMPRAS
    )
    st.download_button(
        label="Descargar Excel (Detalle + Diferencias + Boletas)",
        data=generar_excel_multichoja(cruce, diferencias, boletas_df),
        file_name=archivo_salida,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        st.error(f"Error crítico: {exc}")
        st.code(traceback.format_exc())
