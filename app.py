import hashlib
import hmac
import io
import traceback
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Cruce Libros SII vs ERP", layout="wide")

ARCHIVO_SALIDA_COMPRAS = "Cruce_Compras_Resultado.xlsx"
ARCHIVO_SALIDA_VENTAS = "Cruce_Ventas_Resultado.xlsx"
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
    texto = texto.replace(".", "").replace(",", ".") if "." in texto and "," in texto else texto.replace(",", ".")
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


def main():
    if not pantalla_login():
        return

    st.title("Cruce de Libros (SII vs Sistema Contable)")
    modo_label = st.radio("Tipo de libro a cruzar", ["Compras", "Ventas"], horizontal=True)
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
