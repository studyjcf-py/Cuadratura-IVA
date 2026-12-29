import hashlib
import hmac
import io
import pandas as pd
import streamlit as st

ARCHIVO_SALIDA = "Cruce_Compras_Resultado.xlsx"
PBKDF2_ITERATIONS = 100_000


def _obtener_cfg_usuario(usuario: str):
    auth_cfg = st.secrets.get("auth")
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
    st.caption("Cruce de Libro de Compras (SII vs Sistema Contable)")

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
    return str(rut).replace(".", "").strip().upper()


def limpiar_folio(folio):
    if pd.isna(folio):
        return ""
    texto = str(folio).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    return texto.lstrip("0")


def mapear_tipo_doc(texto):
    """
    Mapea los textos del ERP y del RCV del SII a los códigos numéricos SII:
    - 33: Factura Electrónica
    - 34: Factura no Afecta o Exenta Electrónica
    - 43: Liquidación-Factura Electrónica
    - 46: Factura de Compra Electrónica
    - 56: Nota de Débito Electrónica
    - 61: Nota de Crédito Electrónica
    """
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
    # Normalizar múltiples espacios a uno solo
    t = " ".join(t.split())

    # Si ya viene como código numérico exacto
    if t in {"33", "34", "43", "46", "56", "61"}:
        return t

    # Evaluar primero los tipos más específicos para evitar falsos positivos con "FACTURA" o "ELEC"
    if "43" in t or "LIQUIDACION" in t or "LIQ " in t:
        return "43"
    if "46" in t or ("COMPRA" in t and ("FACTURA" in t or "FACT" in t)):
        return "46"
    if "61" in t or "CREDITO" in t or "NCE" in t or t.startswith("N C"):
        return "61"
    if "56" in t or "DEBITO" in t or "NDE" in t or t.startswith("N D"):
        return "56"
    if "34" in t or "EXENTA" in t:
        return "34"
    if "33" in t or "ELEC" in t or "FACTURA" in t or "FACT" in t:
        return "33"
    return t


def leer_csv_sii(archivo_subido):
    raw_bytes = archivo_subido.getvalue()
    for encoding in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            return pd.read_csv(
                io.BytesIO(raw_bytes),
                sep=";",
                encoding=encoding,
                index_col=False,
                dtype=str,
            )
        except UnicodeDecodeError:
            continue
    return pd.read_csv(
        io.BytesIO(raw_bytes),
        sep=";",
        encoding="latin-1",
        errors="replace",
        index_col=False,
        dtype=str,
    )


def ejecutar_cruce(sii_upload, excel_upload):
    df_sii = leer_csv_sii(sii_upload)
    df_sii["RUT_Limpio"] = df_sii["RUT Proveedor"].apply(limpiar_rut)
    df_sii["Folio_Limpio"] = df_sii["Folio"].apply(limpiar_folio)
    df_sii["Tipo_Doc_Limpio"] = df_sii["Tipo Doc"].apply(mapear_tipo_doc)
    df_sii["Llave"] = (
        df_sii["RUT_Limpio"]
        + "_"
        + df_sii["Tipo_Doc_Limpio"]
        + "_"
        + df_sii["Folio_Limpio"]
    )

    for col in ["Monto Exento", "Monto Neto", "Monto IVA Recuperable", "Monto Total"]:
        if col in df_sii.columns:
            df_sii[col] = pd.to_numeric(df_sii[col], errors="coerce").fillna(0)

    df_xls_raw = pd.read_excel(io.BytesIO(excel_upload.getvalue()), header=None)
    # Filtrar solo filas de encabezado de documento (columna 0 numérica = Correlativo)
    df_xls_raw = df_xls_raw[
        pd.to_numeric(df_xls_raw[0], errors="coerce").notna()
    ].copy()

    df_erp = pd.DataFrame({
        "Correlativo": df_xls_raw[0],
        "Folio_ERP": df_xls_raw[1].apply(limpiar_folio),
        "Tipo_Doc_Texto": df_xls_raw[2].astype(str).str.strip(),
        "Fecha_ERP": df_xls_raw[3],
        "RUT_ERP": df_xls_raw[6].apply(limpiar_rut),
        "Proveedor_ERP": df_xls_raw[7],
        "Exento_ERP": pd.to_numeric(df_xls_raw[8], errors="coerce").fillna(0),
        "Neto_ERP": pd.to_numeric(df_xls_raw[9], errors="coerce").fillna(0),
        "IVA_ERP": pd.to_numeric(df_xls_raw[10], errors="coerce").fillna(0),
        "Total_ERP": pd.to_numeric(df_xls_raw[21], errors="coerce").fillna(0),
    })

    df_erp["Tipo_Doc_Limpio"] = df_erp["Tipo_Doc_Texto"].apply(mapear_tipo_doc)
    df_erp["Llave"] = (
        df_erp["RUT_ERP"]
        + "_"
        + df_erp["Tipo_Doc_Limpio"]
        + "_"
        + df_erp["Folio_ERP"]
    )

    sii_corto = df_sii[[
        "Llave",
        "Tipo_Doc_Limpio",
        "Tipo Doc",
        "RUT Proveedor",
        "Razon Social",
        "Folio",
        "Fecha Docto",
        "Monto Exento",
        "Monto Neto",
        "Monto IVA Recuperable",
        "Monto Total",
    ]].rename(columns={"Tipo_Doc_Limpio": "Tipo_Doc_SII"})

    cruce = pd.merge(
        sii_corto,
        df_erp[[
            "Llave",
            "Tipo_Doc_Limpio",
            "Correlativo",
            "Tipo_Doc_Texto",
            "RUT_ERP",
            "Proveedor_ERP",
            "Folio_ERP",
            "Exento_ERP",
            "Neto_ERP",
            "IVA_ERP",
            "Total_ERP",
        ]].rename(columns={"Tipo_Doc_Limpio": "Tipo_Doc_ERP"}),
        on="Llave",
        how="outer",
        indicator=True,
    )

    cruce["Codigo_SII"] = (
        cruce["Tipo_Doc_SII"].fillna(cruce["Tipo_Doc_ERP"]).fillna("")
    )
    cruce["Monto Total"] = cruce["Monto Total"].fillna(0)
    cruce["Total_ERP"] = cruce["Total_ERP"].fillna(0)

    # En el SII (RCV) las Notas de Crédito (61) vienen con valor positivo,
    # mientras que en el ERP vienen negativas. Se comparan en valor absoluto para cuadrar.
    es_nc = cruce["Codigo_SII"] == "61"
    monto_sii_comparar = cruce["Monto Total"].where(~es_nc, cruce["Monto Total"].abs())
    monto_erp_comparar = cruce["Total_ERP"].where(~es_nc, cruce["Total_ERP"].abs())

    cruce["Diferencia_Total"] = monto_sii_comparar - monto_erp_comparar

    def estado(row):
        if row["_merge"] == "left_only":
            return "FALTA EN SISTEMA CONTABLE (Solo en SII)"
        if row["_merge"] == "right_only":
            return "FALTA EN SII (Solo en Sistema Contable)"
        if abs(row["Diferencia_Total"]) > 1:
            return "DIFERENCIA EN MONTO"
        return "OK - CUADRADO"

    cruce["Estado_Cruce"] = cruce.apply(estado, axis=1)
    return cruce.drop(columns=["_merge", "Llave", "Tipo_Doc_SII", "Tipo_Doc_ERP"])


def generar_excel_multichoja(detalle_df, diferencias_df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        detalle_df.to_excel(writer, index=False, sheet_name="Detalle_General")
        diferencias_df.to_excel(
            writer, index=False, sheet_name="Diferencias_y_Faltantes"
        )
    return buffer.getvalue()


def main():
    st.set_page_config(page_title="Cruce Libro de Compras", layout="wide")

    if not pantalla_login():
        return

    st.title("Cruce de Libro de Compras (SII vs Sistema Contable)")
    st.caption("Sube ambos archivos desde cualquier carpeta de tu equipo.")

    col1, col2 = st.columns(2)
    sii_upload = col1.file_uploader("1. Subir CSV del SII (RCV)", type=["csv"])
    excel_upload = col2.file_uploader(
        "2. Subir Excel del sistema contable", type=["xlsx", "xls"]
    )

    if sii_upload is None or excel_upload is None:
        st.info(
            "Selecciona el archivo CSV del SII y el Excel contable para iniciar el cruce."
        )
        return

    try:
        cruce = ejecutar_cruce(sii_upload, excel_upload)
    except Exception as exc:
        st.error(f"No se pudo completar el cruce: {exc}")
        return

    diferencias = cruce[cruce["Estado_Cruce"] != "OK - CUADRADO"].copy()

    st.subheader("Resumen")
    resumen = cruce["Estado_Cruce"].value_counts().rename("Cantidad")
    st.dataframe(resumen)

    estados_disponibles = ["Todos"] + sorted(cruce["Estado_Cruce"].unique().tolist())
    filtro = st.selectbox("Filtrar por estado", estados_disponibles)
    tabla_mostrada = (
        cruce if filtro == "Todos" else cruce[cruce["Estado_Cruce"] == filtro]
    )

    st.subheader("Detalle del cruce")
    st.dataframe(tabla_mostrada, use_container_width=True)

    excel_bytes = generar_excel_multichoja(cruce, diferencias)
    st.download_button(
        label="Descargar Excel (Detalle + Diferencias)",
        data=excel_bytes,
        file_name=ARCHIVO_SALIDA,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    main()
