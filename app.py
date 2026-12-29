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
            "Pagado_ERP": _a_numero_celda(row.get(12)),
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

    out["Categoria"] = (
        out["Categoria"].fillna("BHE").astype(str).str.strip().str.upper()
    )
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
    cruce["Bruto_SII"] = cruce["Bruto_SII"].fillna(0.0)
    cruce["Bruto_ERP"] = cruce["Bruto_ERP"].fillna(0.0)
    cruce["Diferencia_Bruto"] = cruce["Bruto_SII"] - cruce["Bruto_ERP"]

    def estado(row):
        if row["_merge"] == "left_only":
            return "FALTA EN SISTEMA CONTABLE (Solo en Foto SII)"
        if row["_merge"] == "right_only":
            return "FALTA EN SII (Solo en Excel ERP)"
        if abs(row["Diferencia_Bruto"]) > 1:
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
            try:
                filas_fotos.extend(_extraer_boletas_con_gemini(upload, cat))
            except Exception as exc:
                st.warning(f"No se pudo leer automáticamente {cat} ({exc}). Puedes cargar/editar abajo.")

    cols_sii = ["Categoria", "Folio", "Fecha", "RUT", "Nombre", "Bruto", "Retenido", "Pagado"]
    df_sii_base = (
        pd.DataFrame(filas_fotos, columns=cols_sii)
        if filas_fotos
        else pd.DataFrame(columns=cols_sii)
    )

    st.markdown("**Detalle SII extraído de las fotos (editable antes de cruzar):**")
    df_sii_edit = st.data_editor(df_sii_base, num_rows="dynamic", use_container_width=True)

    cruce_df = _cruzar_boletas_honorarios(df_sii_edit, df_erp)

    st.subheader("Resumen cruce boletas")
    m1, m2, m3 = st.columns(3)
    m1.metric("BHE (SII vs ERP)", f"{cruce_df[cruce_df['Categoria']=='BHE']['Bruto_SII'].sum():,.0f} vs {cruce_df[cruce_df['Categoria']=='BHE']['Bruto_ERP'].sum():,.0f}")
    m2.metric("BTE (SII vs ERP)", f"{cruce_df[cruce_df['Categoria']=='BTE']['Bruto_SII'].sum():,.0f} vs {cruce_df[cruce_df['Categoria']=='BTE']['Bruto_ERP'].sum():,.0f}")
    m3.dataframe(cruce_df["Estado_Cruce"].value_counts().rename("Cantidad"))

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
