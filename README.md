# Web Scraping → Clean Excel Report

![Summary sheet](screenshot.png)

Scrapes all 1,000 books from [books.toscrape.com](https://books.toscrape.com) (a public sandbox made for scraping practice) and turns them into a ready-to-use Excel report.

**What it does**
- Crawls all 50 categories, following pagination automatically
- Cleans the data: prices as numbers, star ratings as 1–5, stock status as True/False
- Removes duplicates and validates the result (exactly 1,000 books, no invalid prices or ratings)
- Writes an Excel file with two sheets:
  - **Summary**: books, average price and average rating per category, plus a bar chart
  - **Books**: the full clean dataset with filters and frozen headers

**Run it**
```
pip install requests beautifulsoup4 pandas openpyxl
python scrape.py
```
Output: `books_report.xlsx` (about 1 minute).

The same approach works for product catalogs, directories, real-estate listings or price monitoring. Swap the selectors, keep the cleaning and reporting.
