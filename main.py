import os
from datetime import datetime
import pandas as pd
import requests
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

# Configuración (MLV = Mercado Libre Venezuela)
SITE_ID = os.getenv("ML_SITE_ID", "MLV")
QUERY = os.getenv("ML_QUERY", "freidora de aire")
LIMIT = int(os.getenv("ML_LIMIT", "30"))
TOKEN = os.getenv("MERCADOLIBRE_TOKEN", "").strip()


def fetch_items(site_id: str, query: str, limit: int, token: str = "") -> list[dict]:
    url = f"https://api.mercadolibre.com/sites/{site_id}/search"
    params = {"q": query, "limit": limit}
    headers = {"Accept": "application/json"}
    if token:
        headers["Authorization"] = f"Bearer {token}"

    resp = requests.get(url, params=params, headers=headers, timeout=20)
    resp.raise_for_status()
    data = resp.json()

    rows = []
    for item in data.get("results", []):
        shipping = item.get("shipping", {}) or {}
        seller = item.get("seller", {}) or {}
        rows.append(
            {
                "id": item.get("id"),
                "titulo": item.get("title"),
                "precio": item.get("price"),
                "moneda": item.get("currency_id"),
                "condicion": item.get("condition"),
                "envio_gratis": shipping.get("free_shipping", False),
                "vendedor_id": seller.get("id"),
                "permalink": item.get("permalink"),
            }
        )
    return rows


def build_dataframe(rows: list[dict]) -> pd.DataFrame:
    if not rows:
        return pd.DataFrame(
            columns=[
                "id",
                "titulo",
                "precio",
                "moneda",
                "condicion",
                "envio_gratis",
                "vendedor_id",
                "permalink",
                "oportunidad_score",
            ]
        )

    df = pd.DataFrame(rows)
    df["precio"] = pd.to_numeric(df["precio"], errors="coerce")
    df = df.dropna(subset=["precio"]).copy()

    if df.empty:
        df["oportunidad_score"] = []
        return df

    mediana = df["precio"].median()
    # Puntaje simple: más alto si está por debajo de la mediana y tiene envío gratis
    descuento_rel = ((mediana - df["precio"]) / mediana).clip(-1, 1)
    bonus_envio = df["envio_gratis"].astype(float) * 0.25
    df["oportunidad_score"] = (descuento_rel + bonus_envio).round(3)

    return df.sort_values(by="oportunidad_score", ascending=False).reset_index(drop=True)


def export_excel(df: pd.DataFrame, output_path: str) -> None:
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Oportunidades")


def export_pdf(df: pd.DataFrame, output_path: str, query: str) -> None:
    c = canvas.Canvas(output_path, pagesize=letter)
    width, height = letter
    y = height - 50

    c.setFont("Helvetica-Bold", 14)
    c.drawString(40, y, f"Reporte Mercado Libre ({SITE_ID}) - {query}")
    y -= 20

    c.setFont("Helvetica", 9)
    c.drawString(40, y, f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Items: {len(df)}")
    y -= 25

    c.setFont("Helvetica", 8)
    for _, row in df.head(35).iterrows():
        if y < 60:
            c.showPage()
            c.setFont("Helvetica", 8)
            y = height - 50

        titulo = str(row.get("titulo", ""))[:58]
        precio = row.get("precio", "")
        moneda = row.get("moneda", "")
        score = row.get("oportunidad_score", "")
        line = f"{precio} {moneda} | score {score} | {titulo}"
        c.drawString(40, y, line)
        y -= 14

    c.save()


def main() -> None:
    rows = fetch_items(SITE_ID, QUERY, LIMIT, TOKEN)
    df = build_dataframe(rows)

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    excel_file = f"reporte_ml_{stamp}.xlsx"
    pdf_file = f"reporte_ml_{stamp}.pdf"

    export_excel(df, excel_file)
    export_pdf(df, pdf_file, QUERY)

    print(f"Listo: {excel_file} y {pdf_file} ({len(df)} registros)")


if __name__ == "__main__":
    main()
