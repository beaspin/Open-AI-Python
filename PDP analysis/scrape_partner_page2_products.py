import argparse
import csv
import re
from dataclasses import dataclass
from typing import List, Optional
from urllib.parse import parse_qs, urlencode, urljoin, urlparse, urlunparse

import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook


DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}


@dataclass
class PartnerLink:
    partner_name: str
    base_url: str


def normalize_url(raw: str) -> str:
    raw = (raw or "").strip()
    if not raw:
        return ""
    if raw.startswith("//"):
        return f"https:{raw}"
    parsed = urlparse(raw)
    if not parsed.scheme:
        return f"https://{raw}"
    return raw


def extract_partner_links_from_excel(excel_path: str, sheet_name: Optional[str] = None) -> List[PartnerLink]:
    wb = load_workbook(excel_path, data_only=True)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]

    partner_links: List[PartnerLink] = []
    for row in ws.iter_rows(min_row=2):
        if len(row) < 2:
            continue

        partner_cell = row[0]
        link_cell = row[1]

        partner_name = (partner_cell.value or "").strip() if isinstance(partner_cell.value, str) else str(partner_cell.value or "").strip()
        if not partner_name:
            continue

        url = ""
        if link_cell.hyperlink and link_cell.hyperlink.target:
            url = normalize_url(link_cell.hyperlink.target)
        elif isinstance(link_cell.value, str) and link_cell.value.strip().lower().startswith(("http://", "https://", "www.")):
            url = normalize_url(link_cell.value)

        if url:
            partner_links.append(PartnerLink(partner_name=partner_name, base_url=url))

    return partner_links


def _set_query_param(url: str, key: str, value: str) -> str:
    parsed = urlparse(url)
    qs = parse_qs(parsed.query, keep_blank_values=True)
    qs[key] = [value]
    new_query = urlencode(qs, doseq=True)
    return urlunparse((parsed.scheme, parsed.netloc, parsed.path, parsed.params, new_query, parsed.fragment))


def candidate_page2_urls(base_url: str) -> List[str]:
    parsed = urlparse(base_url)
    path = parsed.path or "/"

    candidates = []

    for page_key in ("page", "p", "pg", "pagina"):
        candidates.append(_set_query_param(base_url, page_key, "2"))

    if not re.search(r"/page/\d+/?$", path):
        page_path = path.rstrip("/") + "/page/2"
        candidates.append(urlunparse((parsed.scheme, parsed.netloc, page_path, parsed.params, parsed.query, parsed.fragment)))

    # Fallback for sites using index-style pagination offset.
    candidates.append(_set_query_param(base_url, "start", "24"))

    seen = set()
    unique = []
    for c in candidates:
        if c not in seen:
            unique.append(c)
            seen.add(c)
    return unique


def _looks_like_product_anchor(href: str, text: str, classes: str) -> bool:
    href_l = href.lower()
    text_l = text.lower().strip()
    classes_l = classes.lower()

    if href_l.startswith(("javascript:", "mailto:", "tel:")):
        return False
    if len(text_l) < 3:
        return False

    # Common e-commerce product URL or card signals.
    href_signals = (
        "/product",
        "/products",
        "/p/",
        "/dp/",
        "/pd/",
        "/item",
        "sku",
    )
    class_signals = ("product", "item", "tile", "card")

    return any(s in href_l for s in href_signals) or any(s in classes_l for s in class_signals)


def extract_product_anchors(html: str, base_url: str) -> List[tuple[str, str]]:
    soup = BeautifulSoup(html, "html.parser")

    results: List[tuple[str, str]] = []
    seen = set()

    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href:
            continue

        full_href = urljoin(base_url, href)
        classes = " ".join(a.get("class", []))
        text = " ".join(a.stripped_strings)

        if not _looks_like_product_anchor(full_href, text, classes):
            continue

        key = full_href.split("#", 1)[0]
        if key in seen:
            continue
        seen.add(key)
        results.append((text, key))

    return results


def fetch_html(session: requests.Session, url: str, timeout: int) -> Optional[str]:
    try:
        resp = session.get(url, timeout=timeout, headers=DEFAULT_HEADERS)
        if resp.status_code >= 400:
            return None
        return resp.text
    except requests.RequestException:
        return None


def scrape_page2_products(session: requests.Session, base_url: str, timeout: int = 25) -> tuple[Optional[str], List[tuple[str, str]]]:
    for candidate in candidate_page2_urls(base_url):
        html = fetch_html(session, candidate, timeout=timeout)
        if not html:
            continue

        products = extract_product_anchors(html, candidate)
        if products:
            return candidate, products

    return None, []


def write_outputs(links: List[PartnerLink], output_links_csv: str, output_products_csv: str) -> None:
    with open(output_links_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["partner_name", "partner_url"])
        for item in links:
            w.writerow([item.partner_name, item.base_url])

    with requests.Session() as session, open(output_products_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["partner_name", "base_url", "page2_url", "product_title", "product_url"])

        for item in links:
            page2_url, products = scrape_page2_products(session, item.base_url)
            if not products:
                w.writerow([item.partner_name, item.base_url, page2_url or "", "", ""])
                continue
            for title, product_url in products:
                w.writerow([item.partner_name, item.base_url, page2_url or "", title, product_url])


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract partner links from Excel and scrape product links from page 2."
    )
    parser.add_argument("--excel", required=True, help="Path to the .xlsx file with partner links")
    parser.add_argument("--sheet", default=None, help="Optional sheet name (defaults to first sheet)")
    parser.add_argument(
        "--output-links",
        default="partner_links_extracted.csv",
        help="CSV output path for extracted partner links",
    )
    parser.add_argument(
        "--output-products",
        default="page2_products_scraped.csv",
        help="CSV output path for scraped products",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    partner_links = extract_partner_links_from_excel(args.excel, args.sheet)
    if not partner_links:
        raise SystemExit("No partner links found. Check if the Excel contains hyperlink targets in column B.")

    write_outputs(partner_links, args.output_links, args.output_products)
    print(f"Extracted links: {len(partner_links)}")
    print(f"Saved: {args.output_links}")
    print(f"Saved: {args.output_products}")


if __name__ == "__main__":
    main()
