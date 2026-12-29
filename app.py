def _extraer_boletas_con_gemini(imagen_upload, categoria_esperada: str) -> list:
    api_key = ""
    try:
        api_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    except Exception:
        api_key = ""
    if not api_key:
        return []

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
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    texto = (
        data.get("candidates", [{}])[0]
        .get("content", {})
        .get("parts", [{}])[0]
        .get("text", "")
    ).strip()
    if texto.startswith("```"):
        texto = texto.split("\n", 1)[-1].rsplit("```", 1)[0].strip()

    filas = json.loads(texto)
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
    return resultado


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
    for col in ("Bruto_SII", "Retenido_SII", "Pagado_SII", "Bruto_ERP", "Retenido_ERP", "Pagado_ERP"):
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
        if abs(row["Dif_Bruto"]) > 1 or abs(row["Dif_Retenido"]) > 1 or
