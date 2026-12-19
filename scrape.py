"""Scrape books.toscrape.com (a public sandbox built for scraping practice) into a clean Excel report."""
import time
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

BASE = "https://books.toscrape.com/"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
session = requests.Session()
session.headers["User-Agent"] = "portfolio-demo-scraper"


def get(url):
    time.sleep(0.2)  # be polite to the server
    r = session.get(url, timeout=20)
    r.raise_for_status()
    r.encoding = "utf-8"
    return BeautifulSoup(r.text, "html.parser")


def parse_books(soup, category, page_url):
    rows = []
    for art in soup.select("article.product_pod"):
        rows.append({
            "Title": art.h3.a["title"],
            "Category": category,
            "Price (GBP)": float(art.select_one(".price_color").text.strip().lstrip("Â£")),
            "Rating": RATINGS[art.select_one(".star-rating")["class"][1]],
            "In Stock": "In stock" in art.select_one(".availability").text,
            "URL": urljoin(page_url, art.h3.a["href"]),
        })
    return rows


def scrape():
    home = get(BASE)
    rows = []
    for link in home.select(".side_categories ul ul a"):
        category, url = link.text.strip(), urljoin(BASE, link["href"])
        while url:
            soup = get(url)
            rows += parse_books(soup, category, url)
            nxt = soup.select_one("li.next a")
            url = urljoin(url, nxt["href"]) if nxt else None
        print(f"{category}: done ({len(rows)} books so far)")
    return pd.DataFrame(rows).drop_duplicates("URL")


def write_report(df, path):
    summary = (df.groupby("Category")
                 .agg(Books=("Title", "count"), **{"Avg Price (GBP)": ("Price (GBP)", "mean")},
                      **{"Avg Rating": ("Rating", "mean")})
                 .round(2).sort_values("Books", ascending=False).reset_index())
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        summary.to_excel(xw, sheet_name="Summary", index=False)
        df.sort_values(["Category", "Title"]).to_excel(xw, sheet_name="Books", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                width = min(max(len(str(c.value or "")) for c in col) + 5, 60)  # +5 leaves room for the filter arrow
                ws.column_dimensions[get_column_letter(col[0].column)].width = width
        ws = xw.book["Summary"]
        chart = BarChart()
        chart.title = "Top 10 categories by number of books"
        chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=11), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=11))
        chart.width, chart.height = 22, 10
        chart.legend = None
        chart.x_axis.delete = chart.y_axis.delete = False  # newer Excel hides axes otherwise
        ws.add_chart(chart, "F2")


if __name__ == "__main__":
    df = scrape()
    # self-check: the sandbox holds exactly 1000 books
    assert len(df) == 1000, len(df)
    assert df["Price (GBP)"].gt(0).all() and df["Rating"].between(1, 5).all()
    write_report(df, "books_report.xlsx")
    print(f"Saved books_report.xlsx with {len(df)} books in {df['Category'].nunique()} categories")
