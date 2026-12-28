import hashlib
import hmac
import io
import os
import pandas as pd
import streamlit as st

ARCHIVO_SALIDA = "Cruce_Compras_Resultado.xlsx"


def _hash_password(password: str, salt: str) -> str:
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt.encode("utf-8"), 100_000
    ).hex()


def verificar_credenciales(usuario: str, password: str) -> bool:
    usuarios = st.secrets.get("auth", {}).get("users", {})
    if usuarios and usuario in usuarios:
        cfg = usuarios[usuario]
        expected_hash = cfg.get("password_hash", "")
        salt = cfg.get("salt", "")
        if expected_hash and salt:
            actual_hash = _hash_password(password, salt)
            return hmac.compare_digest(actual_hash, expected_hash)

    # Respaldo local en desarrollo (si no configuraste secrets.toml)
    env_user = os.getenv("APP_USER")
    env_pass = os.getenv("APP_PASSWORD")
    if env_user and env_pass:
        return hmac.compare_digest(usuario, env_user) and hmac.compare_digest(
            password, env_pass
        )
    return False


def pantalla_login() -> bool:
    if st.session_state.get("autenticado"):
        return True

    st.set_page_config(page_title="Acceso - Cruce Compras", layout="centered")
    st.title("Iniciar sesión")
    st.caption("Cruce de Libro de Compras (SII vs Sistema Contable)")

    with st.form("login_form"):
        usuario = st.text_input("Usuario").strip()
        password = st.text_input("Contraseña", type="password")
        entrar = st.form_submit_button("Entrar")

    if entrar:
        if verificar_credenciales(usuario, password):
            st.session_state["autenticado"] = True
            st.session_state["usuario"] = usuario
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
    t = str(texto).upper().replace(".", " ").strip()
    if "EXENTA" in t:
        return "34"
    if "ELEC" in t or "FACTURA" in t or "COMPRA" in t:
        return "33"
    if "CREDITO" in t or "CRÉDITO" in t or "NCE" in t:
        return "61"
    if "DEBITO" in t or "DÉBITO" in t or "NDE" in t:
        return "56"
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
        "Tipo Doc",
        "RUT Proveedor",
        "Razon Social",
        "Folio",
        "Fecha Docto",
        "Monto Exento",
        "Monto Neto",
        "Monto IVA Recuperable",
        "Monto Total",
    ]]

    cruce = pd.merge(
        sii_corto,
        df_erp[[
            "Llave",
            "Correlativo",
            "Tipo_Doc_Texto",
            "RUT_ERP",
            "Proveedor_ERP",
            "Folio_ERP",
            "Exento_ERP",
            "Neto_ERP",
            "IVA_ERP",
            "Total_ERP",
        ]],
        on="Llave",
        how="outer",
        indicator=True,
    )

    cruce["Monto Total"] = cruce["Monto Total"].fillna(0)
    cruce["Total_ERP"] = cruce["Total_ERP"].fillna(0)
    cruce["Diferencia_Total"] = cruce["Monto Total"] - cruce["Total_ERP"]

    def estado(row):
        if row["_merge"] == "left_only":
            return "FALTA EN SISTEMA CONTABLE (Solo en SII)"
        if row["_merge"] == "right_only":
            return "FALTA EN SII (Solo en Sistema Contable)"
        if abs(row["Diferencia_Total"]) > 1:
            return "DIFERENCIA EN MONTO"
        return "OK - CUADRADO"

    cruce["Estado_Cruce"] = cruce.apply(estado, axis=1)
    return cruce.drop(columns=["_merge", "Llave"])


def generar_excel_multichoja(detalle_df, diferencias_df):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        detalle_df.to_excel(writer, index=False, sheet_name="Detalle_General")
        diferencias_df.to_excel(
            writer, index=False, sheet_name="Diferencias_y_Faltantes"
        )
    return buffer.getvalue()


def main():
    if not pantalla_login():
        return

    st.set_page_config(page_title="Cruce Libro de Compras", layout="wide")
    top_izq, top_der = st.columns([5, 1])
    top_izq.title("Cruce de Libro de Compras (SII vs Sistema Contable)")
    if top_der.button("Cerrar sesión"):
        st.session_state.clear()
        st.rerun()

    st.caption(f"Sesión iniciada como: {st.session_state.get('usuario', '')}")

    col1, col2 = st.columns(2)
    sii_upload = col1.file_uploader("1. Subir CSV del SII", type=["csv"])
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
    st.dataframe(cruce["Estado_Cruce"].value_counts().rename("Cantidad"))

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