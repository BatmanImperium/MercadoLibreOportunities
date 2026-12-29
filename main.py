import os
import time
from datetime import datetime
import pandas as pd
import requests
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas

SITE_ID = os.getenv("ML_SITE_ID", "MLV").strip() or "MLV"
QUERY = os.getenv("ML_QUERY", "docena").strip() or "docena"
LIMIT = int(os.getenv("ML_LIMIT", "50"))
TOKEN = os.getenv("MERCADOLIBRE_TOKEN", "").strip()
ALLOW_EMPTY = os.getenv("ML_ALLOW_EMPTY", "0").strip().lower() in {"1", "true", "yes"}


def fetch_cheapest_items(site_id: str, query: str, limit: int, token: str = "") -> list[dict]:
    url = f"https://api.mercadolibre.com/sites/{site_id}/search"
    params = {"q": query, "sort": "price_asc", "limit": limit}
    headers = {
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "es-VE,es;q=0.9,en;q=0.8",
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/131.0.0.0 Safari/537.36"
        ),
        "Referer": "https://www.mercadolibre.com/",
        "Connection": "keep-alive",
    }
    if token:
        headers["Authorization"] = f"Bearer {token}"

    resp = None
    for attempt in range(1, 4):
        resp = requests.get(url, params=params, headers=headers, timeout=25)
        if resp.status_code == 200:
            break
        if resp.status_code in (403, 429, 500, 502, 503, 504) and attempt < 3:
            time.sleep(2 * attempt)
            continue
        break

    if resp is None:
        raise RuntimeError("No se recibió respuesta de Mercado Libre.")

    if resp.status_code == 403:
        snippet = resp.text[:300].replace("\n", " ")
        msg = (
            f"403 Forbidden en Mercado Libre ({url}). "
            f"TOKEN_CONFIGURADO={'SI' if token else 'NO'}. "
            f"Respuesta: {snippet}"
        )
        if ALLOW_EMPTY:
            print(f"AVISO: {msg} -> Se generará reporte vacío por ML_ALLOW_EMPTY=1.")
            return []
        raise requests.HTTPError(msg, response=resp)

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
    if not rows:
        c.drawString(40, y, "Sin resultados (posible bloqueo 403 desde runner de GitHub Actions).")
        c.save()
        return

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


