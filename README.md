# 📚 Book Price Scraper

A Python web scraper that collects all 1,000 books from [books.toscrape.com](https://books.toscrape.com) across 50 pages and exports them to a clean, sorted Excel file.

## What it collects
- Title
- Price
- Star rating (1–5)
- Stock availability
- Product link

## Features
- Automatically follows pagination through all pages
- Cleans and converts prices and ratings into numbers
- Exports to Excel with sorted results, sized columns and a frozen header
- Prints a quick summary (average price, number of 5-star books)

## Tech
Python · Requests · BeautifulSoup · pandas · openpyxl

## Run it
1. `pip install -r requirements.txt`
2. `python scraper.py`
3. Open `books.xlsx`