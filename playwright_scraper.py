from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
import pandas as pd
import re
import json
from datetime import datetime
import os

def extract_product_info(html):
    soup = BeautifulSoup(html, "html.parser")

    def txt(sel):
        el = soup.select_one(sel)
        return el.get_text(strip=True) if el else None

    title = txt("h1.pdp-mod-product-badge-title")
    price_raw = txt(".pdp-price")
    rating_raw = txt("span.score")
    review_count_raw = txt("a.pdp-review-summary__link--strong")
    seller = txt(".seller-name__detail-name")

    price = None
    if price_raw:
        num = re.findall(r"[\d,.]+", price_raw)
        if num:
            price = float(num[0].replace(",", ""))

    rating = float(rating_raw) if rating_raw else None

    review_count = None
    if review_count_raw:
        rc = re.findall(r"\d+", review_count_raw)
        if rc:
            review_count = int(rc[0])

    return {
        "title": title,
        "price": price,
        "rating": rating,
        "review_count": review_count,
        "seller": seller
    }

def fetch_reviews(page, item_id):
    all_reviews = []
    page_no = 1

    while True:
        api_url = f"https://my.daraz.com.bd/pdp/review/getReviewList?itemId={item_id}&pageSize=10&pageNo={page_no}"

        try:
            resp = page.request.get(api_url)
            data = resp.json()

            if "model" not in data or "items" not in data["model"]:
                break

            items = data["model"]["items"]
            if not items:
                break

            for r in items:
                all_reviews.append({
                    "rating": r.get("rating"),
                    "reviewer": r.get("buyerName"),
                    "review_text": r.get("reviewContent"),
                    "review_date": r.get("reviewTime"),
                    "review_images": len(r.get("images", [])),
                    "color": r.get("skuInfo", "").strip(),
                    "is_anonymous": r.get("anonymous")
                })

            page_no += 1

        except Exception as e:
            break

    return all_reviews

def scrape_single_product(url):
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        print(f"\nLoading: {url}")
        page.goto(url, wait_until="networkidle")

        html = page.content()

        match = re.search(r'"itemId"\s*:\s*"(\d+)"', html)
        if not match:
            print("Cannot find item ID!")
            return None

        item_id = match.group(1)

        product_info = extract_product_info(html)
        product_info["product_url"] = url
        product_info["item_id"] = item_id
        product_info["scraped_at"] = datetime.utcnow().isoformat()

        print("✓ Product info extracted.")


        print("Fetching reviews…")
        reviews = fetch_reviews(page, item_id)
        print(f"{len(reviews)} reviews extracted.")

        browser.close()

    return product_info, reviews


def save_to_excel(product_info, reviews):

    file_path = "dataset.xlsx"

    if os.path.exists(file_path):
        with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="overlay") as writer:
            pd.DataFrame([product_info]).to_excel(writer, sheet_name="products", index=False, header=False, startrow=writer.sheets["products"].max_row)
            if reviews:
                pd.DataFrame(reviews).to_excel(writer, sheet_name="reviews", index=False, header=False, startrow=writer.sheets["reviews"].max_row)
    else:
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            pd.DataFrame([product_info]).to_excel(writer, sheet_name="products", index=False)
            pd.DataFrame(reviews).to_excel(writer, sheet_name="reviews", index=False)

    print("📁 Saved to dataset.xlsx")



if __name__ == "__main__":
    urls = [
        "https://www.daraz.com.bd/products/-i296487282-s1312098634.html",
    ]

    for url in urls:
        result = scrape_single_product(url)
        if result:
            product_info, reviews = result
            save_to_excel(product_info, reviews)

    print("\nScraping complete!")
