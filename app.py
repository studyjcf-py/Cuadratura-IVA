def _a_numero_celda(valor) -> float:
    if valor is None or pd.isna(valor):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).strip().replace(" ", "").replace(",", ".")
    if not texto or texto == "-":
        return 0.0
    num = pd.to_numeric(texto, errors="coerce")
    return 0.0 if pd.isna(num) else float(num)


def _parsear_erp_ventas(df_xls_raw):
    seccion_actual = ""
    filas = []

    for _, row in df_xls_raw.iterrows():
        col0 = "" if pd.isna(row.get(0)) else str(row.get(0)).strip()
        col0_norm = _normalizar_texto(col0)

        if col0_norm in ENCABEZADOS_SECCION_VENTAS:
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

        filas.append({
            "Correlativo": "",
            "Folio_ERP": limpiar_folio(folio_str),
            "Tipo_Doc_Texto": seccion_actual or "FACTURA ELECTRONICA DE VENTAS",
            "Fecha_ERP": col0,
            "RUT_ERP": limpiar_rut(rut_raw),
            "Contraparte_ERP": row.get(6),
            "Exento_ERP": _a_numero_celda(row.get(7)),
            "Neto_ERP": _a_numero_celda(row.get(8)),
            "IVA_ERP": _a_numero_celda(row.get(9)),
            "Total_ERP": _a_numero_celda(row.get(20)),
        })

    if not filas:
        return pd.DataFrame(columns=[
            "Correlativo", "Folio_ERP", "Tipo_Doc_Texto", "Fecha_ERP",
            "RUT_ERP", "Contraparte_ERP", "Exento_ERP", "Neto_ERP", "IVA_ERP", "Total_ERP"
        ])
    return pd.DataFrame(filas)
