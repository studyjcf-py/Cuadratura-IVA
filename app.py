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
    df_sii["Llave"] = (
        df_sii["RUT_Limpio"]
        + "_"
        + df_sii["Tipo_Doc_Limpio"]
        + "_"
        + df_sii["Folio_Limpio"]
    )

    df_sii["Exento_SII"] = _a_numero_sii(df_sii[col_exento]) if col_exento else 0.0
    df_sii["Neto_SII"] = _a_numero_sii(df_sii[col_neto]) if col_neto else 0.0
    df_sii["IVA_SII"] = _a_numero_sii(df_sii[col_iva_sii]) if col_iva_sii else 0.0
    df_sii["Total_SII_Base"] = (
        _a_numero_sii(df_sii[col_total_sii]) if col_total_sii else 0.0
    )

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

    df_erp["Tipo_Doc_Limpio"] = df_erp["Tipo_Doc_Texto"].apply(mapear_tipo_doc)
    df_erp["Llave"] = (
        df_erp["RUT_ERP"]
        + "_"
        + df_erp["Tipo_Doc_Limpio"]
        + "_"
        + df_erp["Folio_ERP"]
    )

    cols_sii = [
        "Llave",
        "Tipo_Doc_Limpio",
        col_tipo,
        col_rut_sii,
    ]
    if col_razon_sii:
        cols_sii.append(col_razon_sii)
    if col_fecha:
        cols_sii.append(col_fecha)
    cols_sii.extend([
        col_folio,
        "Exento_SII",
        "Neto_SII",
        "IVA_SII",
        "Comision_Liq_SII",
        "Total_SII_Base",
        "Total_SII",
    ])

    sii_corto = df_sii[cols_sii].rename(columns={"Tipo_Doc_Limpio": "Tipo_Doc_SII"})

    cruce = pd.merge(
        sii_corto,
        df_erp[[
            "Llave",
            "Tipo_Doc_Limpio",
            "Correlativo",
            "Tipo_Doc_Texto",
            "RUT_ERP",
            "Contraparte_ERP",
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
    return cruce.drop(columns=["_merge", "Llave", "Tipo_Doc_SII", "Tipo_Doc_ERP"])
