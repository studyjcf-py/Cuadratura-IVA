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
}


def _es_encabezado_seccion_ventas(col0_norm: str) -> bool:
    if not col0_norm or col0_norm.startswith("SUBTOTAL") or col0_norm.startswith("TOTAL"):
        return False
    if col0_norm in ENCABEZADOS_SECCION_VENTAS:
        return True
    prefijos = (
        "NOTA DE CREDITO",
        "NOTA DE DEBITO",
        "LIQUIDACION",
        "FACTURA",
        "BOLETA",
    )
    return col0_norm.startswith(prefijos)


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

        tipo_mapeado = mapear_tipo_doc(seccion_actual)
        filas.append({
            "Correlativo": "",
            "Folio_ERP": limpiar_folio(folio_str),
            "Tipo_Doc_Texto": seccion_actual or "FACTURA ELECTRONICA DE VENTAS",
            "Tipo_Doc_Limpio": tipo_mapeado,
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
