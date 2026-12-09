import re
import requests
import pandas as pd
from bs4 import BeautifulSoup
from urllib.parse import urljoin

START_URL = "https://books.toscrape.com/catalogue/page-1.html"
RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}


def scrape_books():
    books = []
    url = START_URL
    page = 1

    while url:
        print(f"Scraping page {page}...")
        response = requests.get(url, timeout=10)
        soup = BeautifulSoup(response.content, "html.parser")

        for item in soup.select("article.product_pod"):
            title = item.h3.a["title"]
            price_text = item.select_one(".price_color").text
            price = float(re.sub(r"[^\d.]", "", price_text))
            rating = RATINGS[item.select_one(".star-rating")["class"][1]]
            in_stock = "In stock" in item.select_one(".availability").text
            link = urljoin(url, item.h3.a["href"])

            books.append({
                "Title": title,
                "Price (£)": price,
                "Rating (1-5)": rating,
                "In stock": "Yes" if in_stock else "No",
                "Link": link,
            })

        next_button = soup.select_one("li.next a")
        url = urljoin(url, next_button["href"]) if next_button else None
        page += 1

    return books


def save_to_excel(books, filename="books.xlsx"):
    df = pd.DataFrame(books)
    df = df.sort_values(by=["Rating (1-5)", "Price (£)"], ascending=[False, True])

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Books")
        sheet = writer.sheets["Books"]
        widths = {"A": 60, "B": 12, "C": 14, "D": 10, "E": 70}
        for col, width in widths.items():
            sheet.column_dimensions[col].width = width
        sheet.freeze_panes = "A2"

    print(f"\n✅ Saved {len(df)} books to {filename}")
    print(f"Average price: £{df['Price (£)'].mean():.2f}")
    print(f"5-star books: {(df['Rating (1-5)'] == 5).sum()}")


if __name__ == "__main__":
    data = scrape_books()
    save_to_excel(data)