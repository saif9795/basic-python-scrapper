
import json
import time
import random
import re
from datetime import datetime
from urllib.parse import urljoin, urlparse
import requests
from bs4 import BeautifulSoup
import pandas as pd

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0 Safari/537.36"
}

def fetch_url(url, session=None, timeout=20):
    s = session or requests.Session()
    for attempt in range(3):
        try:
            resp = s.get(url, headers=HEADERS, timeout=timeout)
            if resp.status_code == 200:
                return resp.text
            else:
                print(f"Non-200 {resp.status_code} for {url}")
        except Exception as e:
            print("Fetch error", e)
        time.sleep(1 + random.random()*2)
    return None

def parse_product_page(html, url):
    soup = BeautifulSoup(html, "html.parser")
    data = {}

    try:
        data["product_url"] = url
        title = soup.select_one("h1") or soup.select_one(".pdp-mod-product-badge-title")
        data["title"] = title.get_text(strip=True) if title else None
        price_sel = soup.select_one(".pdp-price") or soup.select_one(".p-price")
        if price_sel:
            price_text = price_sel.get_text()
            nums = re.findall(r"[\d,.]+", price_text)
            if nums:
                data["price_low"] = float(nums[0].replace(",", ""))
                if len(nums) > 1:
                    data["price_high"] = float(nums[1].replace(",", ""))
                else:
                    data["price_high"] = data["price_low"]

        rating_sel = soup.select_one(".score") or soup.select_one(".product-rating-value")
        if rating_sel:
            try:
                data["average_rating"] = float(rating_sel.get_text().strip())
            except:
                pass
        desc = soup.select_one("#module_product_description") or soup.select_one(".pdp-product-description")
        data["description"] = desc.get_text(" ", strip=True) if desc else None
        imgs = soup.select("img")
        data["images_count"] = len(imgs)
    except Exception as e:
        print("parse error", e)
    return data

def parse_reviews_from_html(html, product_id):
    soup = BeautifulSoup(html, "html.parser")
    reviews = []
    review_elems = soup.select(".review-item") or soup.select(".feedback-item")
    for ri in review_elems:
        text = ri.get_text(" ", strip=True)
        rating = None
        rdate = None
        reviewer = None
        try:
            rtext = ri.select_one(".review-content") or ri
            text = rtext.get_text(" ", strip=True)
            reviewer = ri.select_one(".user-name").get_text(strip=True) if ri.select_one(".user-name") else None
            stars = ri.select_one(".stars")
            if stars:
                rating = int(len(stars.select(".star-full")))
            date_elem = ri.select_one(".review-date")
            rdate = date_elem.get_text(strip=True) if date_elem else None
        except Exception:
            pass
        reviews.append({
            "review_id": f"{product_id}_{len(reviews)+1}",
            "product_id": product_id,
            "reviewer_name": reviewer,
            "rating": rating,
            "review_text": text,
            "review_date": rdate,
            "verified_purchase": None,
            "images_count": 0,
            "helpful_votes": 0,
            "platform": "daraz",
            "scraped_at": datetime.utcnow().isoformat()
        })
    return reviews

def scrape_products_from_category(category_url, limit=50):
    html = fetch_url(category_url)
    if not html:
        return []
    soup = BeautifulSoup(html, "html.parser")
    product_links = []
    for a in soup.select("a[href]"):
        href = a.get("href")
        if href and "/product" in href:
            full = href if href.startswith("http") else urljoin(category_url, href)
            product_links.append(full)
    seen = set()
    plinks = []
    for p in product_links:
        if p not in seen:
            seen.add(p); plinks.append(p)
    return plinks[:limit]

def save_excel(products, reviews, sellers, path="/mnt/data/daraz_dataset.xlsx"):
    dfp = pd.DataFrame(products)
    dfr = pd.DataFrame(reviews)
    dfs = pd.DataFrame(sellers)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        dfp.to_excel(writer, sheet_name="products", index=False)
        dfr.to_excel(writer, sheet_name="reviews", index=False)
        dfs.to_excel(writer, sheet_name="sellers", index=False)
    print("Saved Excel to", path)

def main_example():
    category = "https://www.daraz.com.bd/smartphones/"  
    plinks = scrape_products_from_category(category, limit=10)
    products = []
    reviews = []
    sellers = []
    session = requests.Session()
    for i, url in enumerate(plinks):
        html = fetch_url(url, session=session)
        if not html:
            continue
        pid = f"D{1000+i}"
        p = parse_product_page(html, url)
        p["product_id"] = pid
        p["platform"] = "daraz"
        p["seller_id"] = p.get("seller_id") or f"S{100+i}"
        p["seller_name"] = p.get("seller_name") or "unknown"
        p["total_reviews"] = p.get("total_reviews") or 0
        p["total_orders"] = p.get("total_orders") or None
        p["created_at"] = p.get("created_at") or None
        p["scraped_at"] = datetime.utcnow().isoformat()
        products.append(p)
        rlist = parse_reviews_from_html(html, pid)
        reviews.extend(rlist)
        sellers.append({
            "seller_id": p["seller_id"],
            "platform": "daraz",
            "seller_name": p["seller_name"],
            "seller_rating": None,
            "years_active": None,
            "total_products": None,
            "total_reviews": None,
            "location": None,
            "verified_seller": None,
            "response_rate": None,
            "scraped_at": datetime.utcnow().isoformat()
        })
        time.sleep(1 + random.random()*2)
    save_excel(products, reviews, sellers)

if __name__ == "__main__":
    main_example()
