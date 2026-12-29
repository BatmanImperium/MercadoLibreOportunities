import os
from datetime import datetime
import pandas as pd
import requests
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

SITE_ID = os.getenv("ML_SITE_ID", "MLV")
QUERY = "docena"
LIMIT = 50
TOKEN = os.getenv("MERCADOLIBRE_TOKEN", "").strip()
#h

def fetch_cheapest_items(site_id: str, query: str, limit: int, token: str = "") -> list[dict]:
    url = f"https://api.mercadolibre.com/sites/{site_id}/search"
    params = {"q": query, "sort": "price_asc", "limit": limit}
    headers = {"Accept": "application/json", "User-Agent": "Mozilla/5.0"}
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

    df = pd.DataFrame(rows)
    if df.empty:
        return []

    df["precio"] = pd.to_numeric(df["precio"], errors="coerce")
    df = df.dropna(subset=["precio"]).sort_values(by="precio", ascending=True).head(limit)
    return df.to_dict(orient="records")


def export_excel(rows: list[dict], output_path: str) -> None:
    cols = ["id", "titulo", "precio", "moneda", "condicion", "envio_gratis", "vendedor_id", "permalink"]
    df = pd.DataFrame(rows, columns=cols)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Docena_Mas_Baratos")


def export_pdf(rows: list[dict], output_path: str) -> None:
    c = canvas.Canvas(output_path, pagesize=letter)
    _, height = letter
    y = height - 50

    c.setFont("Helvetica-Bold", 14)
    c.drawString(40, y, f"Top 50 mas baratos ({SITE_ID}) - {QUERY}")
    y -= 20

    c.setFont("Helvetica", 9)
    c.drawString(40, y, f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Items: {len(rows)}")
    y -= 25

    c.setFont("Helvetica", 8)
    for idx, row in enumerate(rows, start=1):
        if y < 55:
            c.showPage()
            c.setFont("Helvetica", 8)
            y = height - 50

        titulo = str(row.get("titulo", ""))[:62]
        precio = row.get("precio", "")
        moneda = row.get("moneda", "")
        line = f"{idx:02d}. {precio} {moneda} | {titulo}"
        c.drawString(40, y, line)
        y -= 13

    c.save()


def main() -> None:
    rows = fetch_cheapest_items(SITE_ID, QUERY, LIMIT, TOKEN)

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    excel_file = f"reporte_docena_{stamp}.xlsx"
    pdf_file = f"reporte_docena_{stamp}.pdf"

    export_excel(rows, excel_file)
    export_pdf(rows, pdf_file)

    print(f"Listo: {excel_file} y {pdf_file} ({len(rows)} registros)")


if __name__ == "__main__":
    main()

