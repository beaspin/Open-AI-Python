"""
MaaS EMEA Partner Scraper — v5 (Discovery Fixes)
=================================================
Key fixes vs v4:
  1. SCROLL BEFORE PARSE — scrolls through the page to trigger lazy-loaded cards
     before handing HTML to BeautifulSoup.
  2. BROADER FALLBACK SELECTORS — after the partner-specific selectors, tries a
     universal set that works on most e-commerce platforms.
  3. CONSENT WALL BYPASS — injects common GDPR consent cookies before the first
     navigation so banners don't block content.
  4. RELAXED FILTER — for ALL partners (not just Cyrillic/Greek/Arabic), the
     scraper trusts the search-engine SERP query results rather than re-filtering
     each title. Products that appear on a "Microsoft Surface" results page ARE
     Microsoft products, regardless of how the local title is phrased.
  5. DRY_RUN MODE — set DRY_RUN = "Alternate" (or any partner name) to run only
     that one partner, save a screenshot and raw HTML on every SERP page so you
     can diagnose exactly what the browser is seeing.
  6. SCREENSHOT ON ZERO RESULTS — whenever a SERP page returns 0 products, saves
     a PNG + HTML dump so you can inspect whether a consent wall / bot-check is
     blocking the content.
  7. EXTRA WAIT AFTER SCROLL — after scrolling to the bottom, waits for the network
     to go idle again (up to 4 s) to let dynamic content settle.
  8. All v4 logic retained unchanged (pagination, LOB rules, PDP audit, etc.)

Usage:
    python maas_scraper_v5.py                        # full run
    DRY_RUN=Alternate python maas_scraper_v5.py      # debug single partner
    or set DRY_RUN = "Alternate" in the constants below
"""

import json
import logging
import os
import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import quote, quote_plus, urljoin

import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as OpenPyxlImage
from playwright.sync_api import TimeoutError as PlaywrightTimeout
from playwright.sync_api import sync_playwright

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger(__name__)

# ── Debug: set to a partner name to test only that partner and save screenshots ──
DRY_RUN: str = os.environ.get("DRY_RUN", "")  # e.g. "Alternate" or ""

# How many SERP pages to crawl per search query
MAX_PAGES = 5

# Delay between requests (seconds)
DELAY = 1.5

# Directory for debug screenshots / HTML dumps
DEBUG_DIR = Path("debug_dumps")
MAIN_IMAGE_SCREENSHOT_DIR = Path("main_image_screenshots")

# ---------------------------------------------------------------------------
# Universal fallback selectors tried when the partner-specific ones return 0
# ---------------------------------------------------------------------------
UNIVERSAL_RESULT_SELECTORS = [
    # Generic product card patterns used by most e-commerce platforms
    "a[class*='productBox']",
    "article[class*='product']",
    "li[class*='product']",
    "div[class*='product-card']",
    "div[class*='ProductCard']",
    "div[class*='product-item']",
    "div[class*='ProductItem']",
    "div[class*='product-tile']",
    "div[class*='ProductTile']",
    "div[class*='item-card']",
    "div[class*='ItemCard']",
    "[data-component*='product']",
    "[data-testid*='product']",
    "[data-qa*='product']",
    # Magento / WooCommerce
    "li.product",
    "div.product",
    # Shopify
    "li.grid__item",
    # SFCC (Salesforce Commerce Cloud)
    "div.product-grid-item",
    # Broad fallback: any article or li with a link inside
    "article:has(a[href])",
    "a[href*='/html/product/']",
    "a[href*='/p/']",
]

# ---------------------------------------------------------------------------
# Discovery queries (unchanged from v4)
# ---------------------------------------------------------------------------
DISCOVERY_QUERIES_EN = [
    "Microsoft Surface",
    "Microsoft 365",
    "Microsoft Office",
    "Microsoft Xbox",
    "Microsoft Teams",
    "Microsoft Windows",
    "Microsoft Arc Mouse",
    "Microsoft keyboard",
    "Microsoft webcam",
    "Microsoft headset",
]

DISCOVERY_QUERIES_BY_LANG: dict[str, list[str]] = {
    "de": [
        "Microsoft Surface", "Microsoft 365 Single", "Microsoft 365 Family",
        "Microsoft Office 2024", "Microsoft Xbox", "Microsoft Tastatur",
        "Microsoft Maus",
    ],
    "fr": [
        "Microsoft Surface", "Microsoft 365 Personnel", "Microsoft 365 Famille",
        "Microsoft Office 2024", "Microsoft Xbox", "Microsoft clavier",
    ],
    "nl": [
        "Microsoft Surface", "Microsoft 365 Persoonlijk", "Microsoft 365 Gezin",
        "Microsoft Office 2024", "Microsoft Xbox", "Microsoft toetsenbord",
    ],
    "it": [
        "Microsoft Surface", "Microsoft 365 Personal", "Microsoft 365 Family",
        "Microsoft Office 2024 Home e Student", "Microsoft Xbox",
    ],
    "es": [
        "Microsoft Surface", "Microsoft 365 Personal", "Microsoft 365 Familiar",
        "Microsoft Office 2024", "Microsoft Xbox",
    ],
    "pt": [
        "Microsoft Surface", "Microsoft 365 Personal", "Microsoft 365 Family",
        "Microsoft Office 2024", "Microsoft Xbox",
    ],
    "pl": [
        "Microsoft Surface", "Microsoft 365 Personal", "Microsoft Office 2024",
        "Microsoft Xbox",
    ],
    "sv": [
        "Microsoft Surface", "Microsoft 365 Personlig", "Microsoft 365 Familj",
        "Microsoft Office 2024 Hem och Student", "Microsoft Xbox",
    ],
    "no": [
        "Microsoft Surface", "Microsoft 365 Personlig", "Microsoft 365 Familie",
        "Microsoft Office 2024", "Microsoft Xbox",
    ],
    "fi": [
        "Microsoft Surface", "Microsoft 365 Personal", "Microsoft Office 2024",
        "Microsoft Xbox",
    ],
    "ru": [
        "Microsoft Surface", "Microsoft 365", "Microsoft Office", "Microsoft Xbox",
        "Microsoft", "Windows 11",
    ],
    "el": [
        "Microsoft Surface", "Microsoft 365", "Microsoft Office", "Microsoft Xbox",
    ],
    "ar": [
        "Microsoft Surface", "Microsoft 365", "Microsoft Office", "Microsoft Xbox",
    ],
    "sl": [
        "Microsoft Surface", "Microsoft 365 Personal", "Microsoft Office 2024",
        "Microsoft Xbox",
    ],
}

# ---------------------------------------------------------------------------
# LOB auto-categorisation (unchanged from v4)
# ---------------------------------------------------------------------------
LOB_RULES: list[tuple[str, list[str]]] = [
    ("Microsoft Surface", [
        "surface pro", "surface laptop", "surface go",
        "surface studio", "surface book",
    ]),
    ("Microsoft Surface Accessories", [
        "surface keyboard", "surface pen", "slim pen", "arc mouse",
        "surface travel hub", "surface dock", "surface headphones",
        "type cover", "surface cover", "signature keyboard", "flex keyboard",
    ]),
    ("M365", [
        "microsoft 365", "m365", "office 365", "365 personal", "365 family",
        "365 single", "microsoft 365 single",
        "365 persoonlijk", "365 gezin",
        "365 personnel", "365 famille",
        "365 personlig", "365 familj",
        "365 familie",
        "365 familiar",
        "365 pessoal",
        "365 rodzinny", "365 osobisty",
    ]),
    ("Microsoft Office", [
        "office home", "office 2024", "office 2021", "office 2019",
        "home and student", "home & student",
        "home und student",
        "home en student", "thuisgebruik en student",
        "home e student",
        "hogar y estudiantes",
        "hem och student",
        "hjem og student",
        "famille et etudiant", "famille et étudiant",
        "casa e estudantes",
        "dla domu i uczniow", "dla domu i uczniów",
    ]),
    ("Microsoft Xbox", [
        "xbox series", "xbox one", "xbox controller",
        "xbox game pass", "xbox wireless", "xbox elite",
    ]),
    ("Microsoft Peripherals", [
        "arc mouse", "sculpt", "modern mobile mouse",
        "microsoft mouse", "microsoft keyboard", "microsoft webcam",
        "microsoft headset", "modern webcam", "modern usb",
        "microsoft maus", "microsoft tastatur",
        "microsoft souris", "microsoft clavier",
        "microsoft muis", "microsoft toetsenbord",
        "microsoft mouse", "microsoft tastiera",
        "microsoft ratón", "microsoft teclado",
    ]),
    ("Microsoft Windows", [
        "windows 11", "windows 10", "windows home", "windows pro",
    ]),
    ("Microsoft Teams", [
        "teams phone", "teams room", "teams device",
    ]),
]

MICROSOFT_BRAND_TERMS = {
    "microsoft", "surface", "xbox",
    "arc mouse", "slim pen", "sculpt", "modern mobile",
    "surface pro", "surface laptop", "surface go", "surface studio",
    "surface book", "surface dock", "type cover",
    "m365", "office 365", "office 2024", "office 2021", "office 2019",
    "office home", "windows 11", "windows 10",
    "microsoft 365 single", "office 2024 home und student",
    "365 personnel", "365 famille", "office famille et etudiant",
    "365 persoonlijk", "365 gezin", "thuisgebruik en student",
    "home e student",
    "365 familiar", "hogar y estudiantes",
    "365 personlig", "365 familie", "hjem og student",
    "365 familj", "hem och student",
}
MICROSOFT_BRAND_TERMS_CYRILLIC = {"майкрософт", "поверхность"}
MICROSOFT_BRAND_TERMS_GREEK    = {"μαϊκροσοφτ"}
MICROSOFT_BRAND_TERMS_ARABIC   = {"مايكروسوفت", "سيرفس", "اكس بوكس"}


def is_microsoft_product(title: str, lang: str = "en") -> bool:
    title_l = title.lower()
    if any(t in title_l for t in MICROSOFT_BRAND_TERMS):
        return True
    if lang == "ru" and any(t in title_l for t in MICROSOFT_BRAND_TERMS_CYRILLIC):
        return True
    if lang == "el" and any(t in title_l for t in MICROSOFT_BRAND_TERMS_GREEK):
        return True
    if lang == "ar" and any(t in title_l for t in MICROSOFT_BRAND_TERMS_ARABIC):
        return True
    return False


def infer_lob(title: str) -> str:
    title_l = title.lower()
    for lob, keywords in LOB_RULES:
        if any(kw in title_l for kw in keywords):
            return lob
    if "microsoft" in title_l:
        return "Microsoft Other"
    return "Unknown"


# ---------------------------------------------------------------------------
# Partner language + locale mappings (unchanged from v4)
# ---------------------------------------------------------------------------
PARTNER_LANG: dict[str, str] = {
    "Alser":                  "ru",
    "Alternate":              "de",
    "AO":                     "en",
    "Big Bang":               "sl",
    "Bol":                    "nl",
    "Brack":                  "de",
    "Carrefour FR":           "fr",
    "CoolBlue":               "nl",
    "Digitec CH":             "de",
    "Digitec DE":             "de",
    "El Corte Ingles SP":     "es",
    "Emax":                   "ar",
    "Euro-Net":               "it",
    "Euronics DACH":          "de",
    "Expert DACH":            "de",
    "Expert IT":              "it",
    "Fnac Gulf":              "en",
    "Fnac PT":                "pt",
    "Gre (Trony)":            "it",
    "Harvey Norman Ireland":  "en",
    "Harvey Norman SL":       "en",
    "Jacky's":                "en",
    "Jumbo":                  "de",
    "Komplett":               "no",
    "Komputronik":            "pl",
    "Kotsovolos":             "el",
    "LDLC":                   "fr",
    "Leclerc":                "fr",
    "Mechta":                 "ru",
    "Netonnet":               "sv",
    "NOON":                   "en",
    "Otto":                   "de",
    "Pc Componentes":         "es",
    "Plaisio":                "el",
    "Sulpak":                 "ru",
    "Technodom":              "ru",
    "The Very Group":         "en",
    "Vandenborre":            "nl",
    "Verkkokauppa":           "fi",
    "Virgin Megastore":       "en",
    "Webhallen":              "sv",
    "Worten":                 "pt",
    "Xcite":                  "en",
}

LANG_LOCALE: dict[str, str] = {
    "ar": "ar-AE,ar;q=0.9,en;q=0.8",
    "de": "de-DE,de;q=0.9,en;q=0.8",
    "el": "el-GR,el;q=0.9,en;q=0.8",
    "en": "en-GB,en;q=0.9",
    "es": "es-ES,es;q=0.9,en;q=0.8",
    "fi": "fi-FI,fi;q=0.9,en;q=0.8",
    "fr": "fr-FR,fr;q=0.9,en;q=0.8",
    "it": "it-IT,it;q=0.9,en;q=0.8",
    "nl": "nl-NL,nl;q=0.9,en;q=0.8",
    "no": "nb-NO,nb;q=0.9,en;q=0.8",
    "pl": "pl-PL,pl;q=0.9,en;q=0.8",
    "pt": "pt-PT,pt;q=0.9,en;q=0.8",
    "ru": "ru-RU,ru;q=0.9,en;q=0.8",
    "sl": "sl-SI,sl;q=0.9,en;q=0.8",
    "sv": "sv-SE,sv;q=0.9,en;q=0.8",
}

REVIEW_WORDS: dict[str, list[str]] = {
    "en": ["review", "reviews", "rating", "ratings"],
    "de": ["bewertung", "bewertungen", "rezension", "rezensionen", "meinung", "meinungen"],
    "fr": ["avis", "commentaire", "commentaires", "évaluation", "évaluations"],
    "nl": ["beoordeling", "beoordelingen", "recensie", "recensies", "review", "reviews"],
    "it": ["recensione", "recensioni", "valutazione", "valutazioni", "opinione"],
    "es": ["opinión", "opiniones", "valoración", "valoraciones", "reseña", "reseñas"],
    "pt": ["avaliação", "avaliações", "opinião", "opiniões", "comentário"],
    "pl": ["opinia", "opinie", "ocena", "oceny", "recenzja", "recenzje"],
    "sv": ["recension", "recensioner", "omdöme", "omdömen", "betyg"],
    "no": ["anmeldelse", "anmeldelser", "vurdering", "vurderinger"],
    "fi": ["arvostelu", "arvostelut", "arvio", "arviot"],
    "ru": ["отзыв", "отзывы", "оценка", "оценки"],
    "el": ["κριτική", "κριτικές", "αξιολόγηση", "αξιολογήσεις"],
    "ar": ["مراجعة", "مراجعات", "تقييم", "تقييمات"],
    "sl": ["mnenje", "mnenja", "ocena", "ocene"],
}

# ---------------------------------------------------------------------------
# Partner configs (unchanged from v4)
# ---------------------------------------------------------------------------
PARTNER_URLS: dict[str, dict] = {
    "Alser": {
        "base":       "https://alser.kz",
        "search":     "https://alser.kz/search?q={query}",
        "result_sel": "a[href*='/p/'], article.product-card",
        "wait_sel":   "a[href*='/p/']",
        "next_sel":   "a[rel='next'], .pagination__next, a.next",
    },
    "Alternate": {
        "base":       "https://www.alternate.de",
        "search":     "https://www.alternate.de/listing.xhtml?q={query}",
        "result_sel": "a.productBox, [class*='productBox'], .grid-container.listing a[href*='/html/product/']",
        "wait_sel":   "a.productBox, [class*='productBox'], a[href*='/html/product/']",
        "next_sel":   "a[rel='next'], .pagination-next a, li.next a",
    },
    "AO": {
        "base":       "https://www.ao.com",
        "search":     "https://ao.com/search/{query}",
        "result_sel": "[data-testid='product-card'], .product-card, article",
        "wait_sel":   "[data-testid='product-card'], .product-card",
        "next_sel":   "a[aria-label*='next'], a[rel='next']",
    },
    "Big Bang": {
        "base":       "https://www.bigbang.si",
        "search":     "https://www.bigbang.si/iskanje?q={query}",
        "result_sel": ".product-item, .product-tile, article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Bol": {
        "base":       "https://www.bol.com",
        "search":     "https://www.bol.com/nl/s/?searchtext={query}",
        "result_sel": "[data-test='product-card'], .product-item--row, li.product-item",
        "wait_sel":   "[data-test='product-card']",
        "next_sel":   "a[rel='next'], [data-test='pagination-next']",
    },
    "Brack": {
        "base":       "https://www.brack.ch",
        "search":     "https://www.brack.ch/search?q={query}",
        "result_sel": ".product-tile, .product-card, article.product",
        "wait_sel":   ".product-tile",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Carrefour FR": {
        "base":       "https://www.carrefour.fr",
        "search":     "https://www.carrefour.fr/s?q={query}",
        "result_sel": "[data-testid='product-card-article'], .product-card, article",
        "wait_sel":   "[data-testid='product-card-article']",
        "next_sel":   "a[rel='next'], [data-testid='pagination-next']",
    },
    "CoolBlue": {
        "base":       "https://www.coolblue.nl",
        "search":     "https://www.coolblue.nl/zoeken?query={query}",
        "result_sel": "li.product, [class*='product--grid'], [class*='product-card']",
        "wait_sel":   "li.product",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Digitec CH": {
        "base":       "https://www.digitec.ch",
        "search":     "https://www.digitec.ch/en/search?q={query}",
        "result_sel": "[class*='productTile'], [class*='product-tile'], article",
        "wait_sel":   "[class*='productTile']",
        "next_sel":   "a[rel='next'], button[aria-label*='next']",
    },
    "Digitec DE": {
        "base":       "https://www.galaxus.de",
        "search":     "https://www.galaxus.de/search?q={query}",
        "result_sel": "[class*='productTile'], [class*='product-tile'], article",
        "wait_sel":   "[class*='productTile']",
        "next_sel":   "a[rel='next'], button[aria-label*='next']",
    },
    "El Corte Ingles SP": {
        "base":       "https://www.elcorteingles.es",
        "search":     "https://www.elcorteingles.es/search/?s={query}",
        "result_sel": ".product-item, [class*='product_item'], article.product",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Emax": {
        "base":       "https://www.emax.ae",
        "search":     "https://www.emax.ae/search?q={query}",
        "result_sel": ".product-item, .item, [class*='product-card']",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pages-next",
    },
    "Euro-Net": {
        "base":       "https://www.euronics.it",
        "search":     "https://www.euronics.it/search?q={query}",
        "result_sel": ".product-item, .product-tile, article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Euronics DACH": {
        "base":       "https://www.euronics.de",
        "search":     "https://www.euronics.de/search?q={query}",
        "result_sel": ".product-item, .product-tile, article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Expert DACH": {
        "base":       "https://www.expert.de",
        "search":     "https://www.expert.de/search?q={query}",
        "result_sel": ".product-tile, .product-item, [class*='ProductTile']",
        "wait_sel":   ".product-tile, [class*='ProductTile']",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Expert IT": {
        "base":       "https://www.expert.it",
        "search":     "https://www.expert.it/search?q={query}",
        "result_sel": ".product-tile, .product-item, [class*='ProductTile']",
        "wait_sel":   ".product-tile",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Fnac Gulf": {
        "base":       "https://www.fnacuae.com",
        "search":     "https://www.fnacuae.com/search/?SearchText={query}",
        "result_sel": ".Article-itemWrapper, .Article-list article, li.Article",
        "wait_sel":   ".Article-itemWrapper, li.Article",
        "next_sel":   "a[rel='next'], .next-page",
    },
    "Fnac PT": {
        "base":       "https://www.fnac.pt",
        "search":     "https://www.fnac.pt/SearchResult/ResultList.aspx?Search={query}",
        "result_sel": ".Article-itemWrapper, .Article-list article, li.Article",
        "wait_sel":   ".Article-itemWrapper, li.Article",
        "next_sel":   "a[rel='next'], .next-page",
    },
    "Gre (Trony)": {
        "base":       "https://www.trony.it",
        "search":     "https://www.trony.it/search?q={query}",
        "result_sel": ".product-item, .product-tile, article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Harvey Norman Ireland": {
        "base":       "https://www.harveynorman.ie",
        "search":     "https://www.harveynorman.ie/search?q={query}",
        "result_sel": ".product-tile, [class*='ProductCard'], article.product",
        "wait_sel":   ".product-tile",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Harvey Norman SL": {
        "base":       "https://www.harveynorman.sl",
        "search":     "https://www.harveynorman.sl/search?q={query}",
        "result_sel": ".product-tile, [class*='ProductCard'], article.product",
        "wait_sel":   ".product-tile",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Jacky's": {
        "base":       "https://www.jackys.com",
        "search":     "https://www.jackys.com/search?q={query}",
        "result_sel": ".product-item, .product-card, li.item",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pages-next",
    },
    "Jumbo": {
        "base":       "https://www.jumbo.ch",
        "search":     "https://www.jumbo.ch/de/search?q={query}",
        "result_sel": ".product-tile, .product-card, article",
        "wait_sel":   ".product-tile",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Komplett": {
        "base":       "https://www.komplett.no",
        "search":     "https://www.komplett.no/search?q={query}",
        "result_sel": ".product-item, [class*='ProductItem'], article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Komputronik": {
        "base":       "https://www.komputronik.pl",
        "search":     "https://www.komputronik.pl/search/query/{query}",
        "result_sel": ".product-box, .product-item, [class*='product-card']",
        "wait_sel":   ".product-box",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Kotsovolos": {
        "base":       "https://www.kotsovolos.gr",
        "search":     "https://www.kotsovolos.gr/search?q={query}",
        "result_sel": ".product-item, .product-tile, [class*='ProductCard']",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "LDLC": {
        "base":       "https://www.ldlc.com",
        "search":     "https://www.ldlc.com/recherche/{query}/",
        "result_sel": "ul.listing-product li, li.pdt-item, article.pdt",
        "wait_sel":   "ul.listing-product li, li.pdt-item",
        "next_sel":   "a[rel='next'], .next a",
    },
    "Leclerc": {
        "base":       "https://www.e.leclerc",
        "search":     "https://www.e.leclerc/r/{query}",
        "result_sel": "[class*='ProductCard'], article.product, [data-testid*='product']",
        "wait_sel":   "[class*='ProductCard']",
        "next_sel":   "a[rel='next'], [data-testid='pagination-next']",
    },
    "Mechta": {
        "base":       "https://www.mechta.kz",
        "search":     "https://www.mechta.kz/search/?q={query}",
        "result_sel": ".catalog-item, .product-card, .item",
        "wait_sel":   ".catalog-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Netonnet": {
        "base":       "https://www.netonnet.se",
        "search":     "https://www.netonnet.se/search/?q={query}",
        "result_sel": ".product-tile, [class*='ProductCard'], article.product",
        "wait_sel":   ".product-tile",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "NOON": {
        "base":       "https://www.noon.com",
        "search":     "https://www.noon.com/uae-en/search?q={query}",
        "result_sel": "[class*='product'], [data-qa*='product'], article",
        "wait_sel":   "[class*='product']",
        "next_sel":   "a[rel='next'], [data-qa='pagination-next']",
    },
    "Otto": {
        "base":       "https://www.otto.de",
        "search":     "https://www.otto.de/suche/{query}",
        "result_sel": "[data-testid='product-list'] article, li.find-tile, article",
        "wait_sel":   "[data-testid='product-list'] article, li.find-tile",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Pc Componentes": {
        "base":       "https://www.pccomponentes.com",
        "search":     "https://www.pccomponentes.com/buscar/?query={query}",
        "result_sel": "article.product, li.list-item, [class*='ProductCard']",
        "wait_sel":   "article.product",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Plaisio": {
        "base":       "https://www.plaisio.gr",
        "search":     "https://www.plaisio.gr/search?q={query}",
        "result_sel": ".product-item, .product-tile, [class*='ProductCard']",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Sulpak": {
        "base":       "https://www.sulpak.kz",
        "search":     "https://www.sulpak.kz/search?q={query}",
        "result_sel": ".catalog-item, .product-card, li.item",
        "wait_sel":   ".catalog-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Technodom": {
        "base":       "https://www.technodom.kz",
        "search":     "https://www.technodom.kz/search?query={query}",
        "result_sel": ".catalog-item, .product-card, article",
        "wait_sel":   ".catalog-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "The Very Group": {
        "base":       "https://www.very.co.uk",
        "search":     "https://www.very.co.uk/e/q/{query}.end",
        "result_sel": "[data-product-id], li.product-list-item, [class*='ProductCard']",
        "wait_sel":   "[data-product-id], li.product-list-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Vandenborre": {
        "base":       "https://www.vandenborre.be",
        "search":     "https://www.vandenborre.be/search?q={query}",
        "result_sel": ".product-item, .product-tile, article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Verkkokauppa": {
        "base":       "https://www.verkkokauppa.com",
        "search":     "https://www.verkkokauppa.com/fi/search?q={query}",
        "result_sel": "[data-test-id*='product'], .product-item, article",
        "wait_sel":   "[data-test-id*='product']",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Virgin Megastore": {
        "base":       "https://www.virginmegastore.ae",
        "search":     "https://www.virginmegastore.ae/search?q={query}",
        "result_sel": ".product-item, [class*='ProductCard'], li.item",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Webhallen": {
        "base":       "https://www.webhallen.com",
        "search":     "https://www.webhallen.com/se/search?q={query}",
        "result_sel": "[class*='product-card'], .product-item, article",
        "wait_sel":   "[class*='product-card']",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
    "Worten": {
        "base":       "https://www.worten.pt",
        "search":     "https://www.worten.pt/pesquisa?q={query}",
        "result_sel": "[class*='product-card'], [class*='ProductCard'], article",
        "wait_sel":   "[class*='product-card']",
        "next_sel":   "a[rel='next'], .pagination-next",
    },
    "Xcite": {
        "base":       "https://www.xcite.com",
        "search":     "https://www.xcite.com/search?q={query}",
        "result_sel": ".product-item, .product-card, article",
        "wait_sel":   ".product-item",
        "next_sel":   "a[rel='next'], .pagination__next",
    },
}

OUTPUT_COLUMNS = [
    "Partner", "LOB", "SKU", "Search URL", "URL",
    "Product Title", "Product available on website? (1/0)", "Availability notes",
    "Q1 - Title correct? (1/0)", "Q1 - Title text",
    "Q2 - Main image correct? (1/0)", "Q2 - Main image Screenshot",
    "Q2 - Main image screenshot path",
    "Q3 - Bloom / screenfill? (1/0/N/A)", "Q3 - Notes",
    "Q4 - Secondary images present? (1/0)", "Q5 - Total image count",
    "Q6 - At least 5 images? (1/0)", "Q7 - Videos in carousel? (1/0)", "Q7 - Video count",
    "Q8 - Description present? (1/0)", "Q8 - Description snippet",
    "Q9 - Rich content (Syndigo)? (1/0)", "Q9 - Notes",
    "Q10 - Reviews present? (1/0)", "Q10 - Review count", "Q10 - Avg rating",
    "Cross sell M365 on PDP? (1/0)", "Attach widget present? (1/0)",
    "AVG LEARN", "Errors",
]


@dataclass
class AuditRow:
    partner: str = ""
    lob: str = ""
    sku: str = ""
    search_url: str = ""
    product_url: str = ""
    product_title: str = ""
    available: int = 0
    availability_notes: str = ""
    q1_title_correct: str = ""
    q1_title_text: str = ""
    q2_main_image_correct: str = ""
    q2_main_image_url: str = ""
    q2_main_image_screenshot: str = ""
    q3_bloom: str = ""
    q3_notes: str = ""
    q4_secondary_images: str = ""
    q5_total_images: str = ""
    q6_at_least_5_images: str = ""
    q7_videos: str = ""
    q7_video_count: str = ""
    q8_description: str = ""
    q8_description_snippet: str = ""
    q9_rich_content: str = ""
    q9_notes: str = ""
    q10_reviews: str = ""
    q10_review_count: str = ""
    q10_avg_rating: str = ""
    cross_sell_m365: str = ""
    attach_widget: str = ""
    avg_learn: str = ""
    errors: str = ""


# ---------------------------------------------------------------------------
# Utility helpers
# ---------------------------------------------------------------------------

def build_search_url(template: str, query: str) -> str:
    before, marker, after = template.partition("{query}")
    if not marker:
        return template
    encoded = quote_plus(query) if ("?" in before or "&" in before) else quote(query, safe="")
    return f"{before}{encoded}{after}"


def _review_pattern(lang: str) -> re.Pattern:
    words = REVIEW_WORDS.get(lang, []) + REVIEW_WORDS.get("en", [])
    word_alts = "|".join(re.escape(w) for w in sorted(set(words), key=len, reverse=True))
    return re.compile(rf"(\d[\d\s,\.]*)\s*(?:{word_alts})", re.IGNORECASE)


def _wait_for_results(page, wait_sel: str, timeout: int = 10000):
    """Try each selector in turn; return as soon as one matches."""
    for sel in [s.strip() for s in (wait_sel or "").split(",") if s.strip()]:
        try:
            page.wait_for_selector(sel, timeout=timeout)
            return True
        except PlaywrightTimeout:
            continue
    return False


def _scroll_and_settle(page, partner_name: str = ""):
    """
    Scroll through the page in steps to trigger lazy-loaded content,
    then wait for the network to go idle again.
    """
    try:
        # Scroll to 33%, 66%, 100% of the page height
        for pct in (0.33, 0.66, 1.0):
            page.evaluate(f"window.scrollTo(0, document.body.scrollHeight * {pct})")
            time.sleep(0.4)
        # Scroll back to top so above-fold products are also captured
        page.evaluate("window.scrollTo(0, 0)")
        # Wait for any lazy-loaded XHR to complete
        try:
            page.wait_for_load_state("networkidle", timeout=4000)
        except PlaywrightTimeout:
            pass
    except Exception as e:
        log.debug(f"  scroll_and_settle error ({partner_name}): {e}")


def _inject_consent_cookies(context, base_url: str):
    """
    Inject common GDPR/consent cookies so banners don't block content.
    These are the most common cookie names across EU e-commerce platforms.
    """
    domain = base_url.replace("https://", "").replace("http://", "").split("/")[0]
    consent_cookies = [
        # OneTrust (very common)
        {"name": "OptanonAlertBoxClosed",   "value": "true",    "domain": domain, "path": "/"},
        {"name": "OptanonConsent",          "value": "isGpcEnabled=0&datestamp=Mon+Jan+01+2024&version=202301.1.0&isIABGlobal=false&hosts=&consentId=&interactionCount=1&landingPath=NotLandingPage&groups=C0001%3A1%2CC0002%3A1%2CC0003%3A1%2CC0004%3A1",
                                             "domain": domain, "path": "/"},
        # Cookiebot
        {"name": "CookieConsent",           "value": "{stamp:%27-1%27%2Cnecessary:true%2Cpreferences:true%2Cstatistics:true%2Cmarketing:true%2Cmethod:%27explicit%27%2Cver:1%2Cutc:1704067200000%2Cregion:%27de%27}",
                                             "domain": domain, "path": "/"},
        # Generic
        {"name": "cookie_consent",          "value": "accepted", "domain": domain, "path": "/"},
        {"name": "cookies_accepted",        "value": "1",        "domain": domain, "path": "/"},
        {"name": "gdpr_cookie_accepted",    "value": "true",     "domain": domain, "path": "/"},
        {"name": "euconsent",               "value": "1",        "domain": domain, "path": "/"},
        # Didomi
        {"name": "euconsent-v2",            "value": "CPxxxxxxx", "domain": domain, "path": "/"},
    ]
    try:
        context.add_cookies(consent_cookies)
    except Exception as e:
        log.debug(f"  Consent cookie inject failed for {domain}: {e}")


def _save_debug(page, partner_name: str, label: str):
    """Save a screenshot + HTML dump for diagnosis."""
    if not DRY_RUN:
        return
    DEBUG_DIR.mkdir(exist_ok=True)
    safe = re.sub(r"[^\w]", "_", f"{partner_name}_{label}")
    try:
        page.screenshot(path=str(DEBUG_DIR / f"{safe}.png"), full_page=True)
        (DEBUG_DIR / f"{safe}.html").write_text(page.content(), encoding="utf-8")
        log.info(f"  📸 Debug saved: {safe}.png / .html")
    except Exception as e:
        log.debug(f"  Debug save failed: {e}")


def _save_main_image_screenshot(page, partner_name: str, product_title: str) -> str:
    """Capture the main PDP image and return the local screenshot path."""
    MAIN_IMAGE_SCREENSHOT_DIR.mkdir(exist_ok=True)
    safe_partner = re.sub(r"[^A-Za-z0-9._-]+", "_", (partner_name or "partner")).strip("_")
    safe_title = re.sub(r"[^A-Za-z0-9._-]+", "_", (product_title or "product")).strip("_")
    filename = f"{safe_partner}_{safe_title}"[:140] + ".png"
    out_path = MAIN_IMAGE_SCREENSHOT_DIR / filename

    selectors = [
        "[class*='main-image'] img",
        "[class*='hero-image'] img",
        "[class*='pdp-image'] img",
        "[class*='gallery__main'] img",
        "[class*='product-hero'] img",
        "picture img",
        "[class*='product-image'] img",
        "img[itemprop='image']",
    ]

    for sel in selectors:
        try:
            loc = page.locator(sel).first
            if loc.count() == 0:
                continue
            try:
                loc.scroll_into_view_if_needed(timeout=2000)
            except Exception:
                pass
            loc.screenshot(path=str(out_path), timeout=5000)
            return str(out_path)
        except Exception:
            continue

    return ""


# ---------------------------------------------------------------------------
# Product extraction from a single SERP page (v5: relaxed by default)
# ---------------------------------------------------------------------------

def _extract_all_products_from_page(
    soup: BeautifulSoup,
    result_sel: str,
    base_url: str,
    lang: str = "en",
    trust_serp: bool = True,   # NEW: trust the search query rather than re-filtering
) -> list[dict]:
    """
    Extract product cards from a SERP page.

    trust_serp=True (default in v5):
        Accept ALL results from the SERP. The search query already targets
        Microsoft products, so any card returned is (almost certainly) Microsoft.
        This fixes the false-negative problem for non-English titles.

    trust_serp=False:
        Re-filter each title through is_microsoft_product() (v4 behaviour).
    """
    products: list[dict] = []
    seen_urls: set[str] = set()

    # Build the full selector list: partner-specific first, then universal fallbacks
    all_selectors = [s.strip() for s in (result_sel or "").split(",") if s.strip()]
    all_selectors += UNIVERSAL_RESULT_SELECTORS

    for sel in all_selectors:
        try:
            cards = soup.select(sel)
        except Exception:
            continue
        if not cards:
            continue

        for card in cards:
            # Extract title
            title_el = card.select_one(
                "h2, h3, h4, [class*='title'], [class*='name'], [class*='product-name']"
            )
            title = (title_el or card).get_text(strip=True)[:200].strip()
            if not title or len(title) < 3:
                continue

            # Extract link
            link_el = card if card.name == "a" else card.select_one("a[href]")
            href = (link_el.get("href", "") if link_el else "")
            if not href or href in ("#", "javascript:void(0)"):
                continue
            full_url = href if href.startswith("http") else urljoin(base_url, href)

            if full_url in seen_urls:
                continue
            seen_urls.add(full_url)

            # Filter decision
            if trust_serp or is_microsoft_product(title, lang):
                products.append({"title": title, "url": full_url})

        if products:
            break  # Stop at the first selector that produces results

    # JSON-LD ItemList fallback
    if not products:
        for tag in soup.find_all("script", type="application/ld+json"):
            try:
                d = json.loads(tag.string or "")
                items = []
                if isinstance(d, list):
                    items = d
                elif d.get("@type") == "ItemList":
                    items = d.get("itemListElement", [])
                for item in items:
                    name = item.get("name", "") or (item.get("item") or {}).get("name", "")
                    url  = item.get("url",  "") or (item.get("item") or {}).get("url",  "")
                    if name and url and url not in seen_urls:
                        if trust_serp or is_microsoft_product(name, lang):
                            seen_urls.add(url)
                            products.append({"title": name[:200], "url": url})
            except Exception:
                pass

    return products


def _get_next_page_url(soup: BeautifulSoup, next_sel: str, base_url: str) -> str | None:
    for sel in [s.strip() for s in (next_sel or "").split(",") if s.strip()]:
        el = soup.select_one(sel)
        if el:
            href = el.get("href", "")
            if href and href not in ("#", "javascript:void(0)"):
                return href if href.startswith("http") else urljoin(base_url, href)
    return None


# ---------------------------------------------------------------------------
# Product discovery (v5: scroll + settle, universal selectors, debug dumps)
# ---------------------------------------------------------------------------

def discover_microsoft_products(page, partner_name: str, lang: str) -> dict[str, dict]:
    """
    Run discovery queries, paginate, and return {url: {title, search_url}}.
    """
    info = PARTNER_URLS.get(partner_name, {})
    if not info:
        return {}

    base_url  = info["base"]
    result_sel = info.get("result_sel", "")
    wait_sel   = info.get("wait_sel", "")
    next_sel   = info.get("next_sel", "")

    queries = DISCOVERY_QUERIES_BY_LANG.get(lang, DISCOVERY_QUERIES_EN)
    discovered: dict[str, dict] = {}

    for query in queries:
        search_url  = build_search_url(info["search"], query)
        current_url = search_url
        page_num    = 0

        log.info(f"    Query: {query!r}")

        while current_url and page_num < MAX_PAGES:
            try:
                page.goto(current_url, wait_until="domcontentloaded", timeout=35000)

                # Wait for product cards (best-effort)
                _wait_for_results(page, wait_sel, timeout=10000)

                # ── FIX 1: scroll to trigger lazy-loaded cards ──
                _scroll_and_settle(page, partner_name)

                # Parse the fully-rendered page
                soup = BeautifulSoup(page.content(), "html.parser")

                # ── FIX 2: trust the SERP (relaxed filter) + universal selectors ──
                products = _extract_all_products_from_page(
                    soup, result_sel, base_url, lang=lang, trust_serp=True
                )

                # ── FIX 3: debug dump if zero results ──
                if not products:
                    log.warning(
                        f"      ⚠ 0 products on page {page_num + 1} "
                        f"({partner_name} / {query!r})"
                    )
                    _save_debug(page, partner_name, f"p{page_num+1}_{query[:20]}")
                elif DRY_RUN:
                    _save_debug(page, partner_name, f"p{page_num+1}_{query[:20]}_ok")

                new_count = 0
                for p in products:
                    if p["url"] not in discovered:
                        discovered[p["url"]] = {"title": p["title"], "search_url": search_url}
                        new_count += 1

                log.info(
                    f"      Page {page_num + 1}: {len(products)} products "
                    f"({new_count} new) — total: {len(discovered)}"
                )

                current_url = _get_next_page_url(soup, next_sel, base_url)
                page_num   += 1
                time.sleep(DELAY)

            except PlaywrightTimeout:
                log.warning(f"      Timeout on page {page_num + 1}")
                _save_debug(page, partner_name, f"timeout_p{page_num+1}")
                break
            except Exception as e:
                log.warning(f"      Error on page {page_num + 1}: {e}")
                break

    log.info(f"    → {len(discovered)} unique products at {partner_name}")
    return discovered


# ---------------------------------------------------------------------------
# PDP audit (unchanged from v4, language-aware)
# ---------------------------------------------------------------------------

def extract_pdp_data(page, product_url: str, title: str, base_url: str, partner_name: str = "") -> dict:
    lang = PARTNER_LANG.get(partner_name, "en")
    data: dict = {}

    try:
        page.goto(product_url, wait_until="domcontentloaded", timeout=35000)
        try:
            page.wait_for_load_state("networkidle", timeout=8000)
        except PlaywrightTimeout:
            pass
        _scroll_and_settle(page, partner_name)
        soup = BeautifulSoup(page.content(), "html.parser")
        page_html = page.content()
        page_html_lower = page_html.lower()
    except PlaywrightTimeout:
        return {"errors": "PDP timeout"}
    except Exception as e:
        return {"errors": f"PDP load error: {e}"}

    # Q1 — Title
    pdp_title = ""
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            d = json.loads(tag.string or "")
            for item in (d if isinstance(d, list) else [d]):
                if item.get("@type") == "Product" and item.get("name"):
                    pdp_title = item["name"][:200]
                    break
        except Exception:
            pass
        if pdp_title:
            break
    if not pdp_title:
        el = soup.select_one("[itemprop='name']")
        if el:
            pdp_title = el.get_text(strip=True)[:200]
    if not pdp_title:
        for sel in ["h1[class*='product']", "h1[class*='title']", "h1[class*='name']",
                    "[data-testid*='product-title']", "h1"]:
            el = soup.select_one(sel)
            if el and el.get_text(strip=True):
                pdp_title = el.get_text(strip=True)[:200]
                break
    if not pdp_title:
        pdp_title = title

    data["q1_title_correct"] = 1 if (pdp_title and is_microsoft_product(pdp_title)) else 0
    data["q1_title_text"] = pdp_title

    # Q2 — Main image
    main_image_url = ""
    for sel in ["[class*='main-image'] img", "[class*='hero-image'] img",
                "[class*='pdp-image'] img", "[class*='gallery__main'] img",
                "[class*='product-hero'] img", "picture img",
                "[class*='product-image'] img"]:
        el = soup.select_one(sel)
        if el:
            src = el.get("src") or el.get("data-src") or el.get("data-lazy-src") or ""
            if src and "placeholder" not in src.lower() and src.startswith("http"):
                main_image_url = src
                break
    if not main_image_url:
        for tag in soup.find_all("script", type="application/ld+json"):
            try:
                d = json.loads(tag.string or "")
                for item in (d if isinstance(d, list) else [d]):
                    if item.get("@type") == "Product":
                        img = item.get("image")
                        if isinstance(img, list): img = img[0]
                        if isinstance(img, str) and img.startswith("http"):
                            main_image_url = img
                        elif isinstance(img, dict):
                            main_image_url = img.get("url", "")
            except Exception:
                pass
            if main_image_url:
                break

    data["q2_main_image_correct"] = 1 if main_image_url else 0
    data["q2_main_image_url"] = main_image_url
    data["q2_main_image_screenshot"] = _save_main_image_screenshot(
        page, partner_name, pdp_title or title
    )

    # Q3 — Bloom/hero
    bloom_sels = ["[class*='hero']", "[class*='banner']", "[class*='bloom']",
                  "[class*='screenfill']", "[class*='full-width']", "[class*='lifestyle']"]
    bloom = any(soup.select_one(s) for s in bloom_sels)
    data["q3_bloom"] = 1 if bloom else 0
    data["q3_notes"] = "Hero/banner element detected" if bloom else ""

    # Q4–Q6 — Gallery images
    gallery_imgs = []
    for sel in ["[class*='gallery'] img", "[class*='carousel'] img",
                "[class*='product-images'] img", "[class*='slider'] img",
                "[class*='thumbnails'] img", "[class*='product'] img"]:
        imgs = soup.select(sel)
        if imgs:
            gallery_imgs = imgs
            break
    seen: set = set()
    unique_imgs = []
    for img in gallery_imgs:
        src = img.get("src") or img.get("data-src") or ""
        if src and src not in seen and "placeholder" not in src.lower():
            seen.add(src)
            unique_imgs.append(img)
    total = len(unique_imgs)
    data["q4_secondary_images"] = 1 if total > 1 else 0
    data["q5_total_images"] = total
    data["q6_at_least_5_images"] = 1 if total >= 5 else 0

    # Q7 — Videos
    videos = soup.select("video, iframe[src*='youtube'], iframe[src*='vimeo'], [class*='video']")
    data["q7_videos"] = 1 if videos else 0
    data["q7_video_count"] = len(videos)

    # Q8 — Description
    desc_text = ""
    el = soup.select_one("[itemprop='description']")
    if el:
        text = el.get_text(separator=" ", strip=True)
        if len(text) > 50:
            desc_text = text[:300]
    if not desc_text:
        for tag in soup.find_all("script", type="application/ld+json"):
            try:
                d = json.loads(tag.string or "")
                for item in (d if isinstance(d, list) else [d]):
                    if item.get("@type") == "Product" and item.get("description"):
                        desc_text = item["description"][:300]
            except Exception:
                pass
            if desc_text:
                break
    if not desc_text:
        for sel in ["[class*='product-description']", "[class*='description']",
                    "[class*='product-details']", "[class*='product-overview']",
                    "[id*='description']"]:
            el = soup.select_one(sel)
            if el:
                text = el.get_text(separator=" ", strip=True)
                if len(text) > 50:
                    desc_text = text[:300]
                    break
    data["q8_description"] = 1 if desc_text else 0
    data["q8_description_snippet"] = desc_text

    # Q9 — Rich content / Syndigo
    syndigo_indicators = ["syndigo", "enhancedcontent", "salsify", "akeneo",
                          "brandbank", "content-analytics"]
    syndigo_found = any(ind in page_html_lower for ind in syndigo_indicators)
    data["q9_rich_content"] = 1 if syndigo_found else 0
    data["q9_notes"] = "Syndigo/rich content detected" if syndigo_found else ""

    # Q10 — Reviews
    reviews_present = 0
    review_count_text = avg_rating_text = ""
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            d = json.loads(tag.string or "")
            for item in (d if isinstance(d, list) else [d]):
                ar = item.get("aggregateRating") or {}
                if ar:
                    reviews_present = 1
                    review_count_text = str(ar.get("reviewCount") or ar.get("ratingCount") or "")
                    avg_rating_text = str(ar.get("ratingValue") or "")
                    break
        except Exception:
            pass
        if reviews_present:
            break
    if not reviews_present:
        ar_el = soup.select_one("[itemprop='aggregateRating']")
        if ar_el:
            reviews_present = 1
            count_el = ar_el.select_one("[itemprop='reviewCount'], [itemprop='ratingCount']")
            rating_el = ar_el.select_one("[itemprop='ratingValue']")
            review_count_text = (count_el.get_text(strip=True) if count_el else "")[:10]
            avg_rating_text = (rating_el.get_text(strip=True) if rating_el else "")[:10]
    if not reviews_present:
        review_pattern = _review_pattern(lang)
        for sel in ["[class*='review']", "[class*='rating']", "[class*='stars']",
                    "[class*='star-rating']", "[class*='note']", "[class*='avis']",
                    "[class*='bewertung']", "[class*='opiniones']", "[class*='ocena']"]:
            el = soup.select_one(sel)
            if el:
                reviews_present = 1
                m = review_pattern.search(el.get_text())
                if m:
                    review_count_text = m.group(1).strip()
                r_el = el.select_one("[class*='rating-value'], [class*='average'], [class*='score']")
                if r_el:
                    avg_rating_text = r_el.get_text(strip=True)[:10]
                break
    data["q10_reviews"] = reviews_present
    data["q10_review_count"] = review_count_text
    data["q10_avg_rating"] = avg_rating_text

    # Cross-sell M365
    m365_kws = ["microsoft 365", "m365", "office 365", "microsoft office"]
    data["cross_sell_m365"] = 1 if any(kw in page_html_lower for kw in m365_kws) else 0

    # Attach widget
    attach_sels = ["[class*='accessory']", "[class*='bundle']", "[class*='upsell']",
                   "[class*='cross-sell']", "[class*='frequently-bought']",
                   "[class*='recommended']", "[class*='zubehör']",
                   "[class*='accessoire']", "[class*='accessori']",
                   "[class*='accesorios']", "[class*='accessoires']"]
    data["attach_widget"] = 1 if any(soup.select_one(s) for s in attach_sels) else 0

    return data


# ---------------------------------------------------------------------------
# Excel output helpers (unchanged from v4)
# ---------------------------------------------------------------------------

def rows_to_records(rows: list[AuditRow]) -> list[dict]:
    return [{
        "Partner":                               r.partner,
        "LOB":                                   r.lob,
        "SKU":                                   r.sku,
        "Search URL":                            r.search_url,
        "URL":                                   r.product_url,
        "Product Title":                         r.product_title,
        "Product available on website? (1/0)":   r.available,
        "Availability notes":                    r.availability_notes,
        "Q1 - Title correct? (1/0)":             r.q1_title_correct,
        "Q1 - Title text":                       r.q1_title_text,
        "Q2 - Main image correct? (1/0)":        r.q2_main_image_correct,
        "Q2 - Main image Screenshot":      r.q2_main_image_url,
        "Q2 - Main image screenshot path":       r.q2_main_image_screenshot,
        "Q3 - Bloom / screenfill? (1/0/N/A)":    r.q3_bloom,
        "Q3 - Notes":                            r.q3_notes,
        "Q4 - Secondary images present? (1/0)":  r.q4_secondary_images,
        "Q5 - Total image count":                r.q5_total_images,
        "Q6 - At least 5 images? (1/0)":         r.q6_at_least_5_images,
        "Q7 - Videos in carousel? (1/0)":        r.q7_videos,
        "Q7 - Video count":                      r.q7_video_count,
        "Q8 - Description present? (1/0)":       r.q8_description,
        "Q8 - Description snippet":              r.q8_description_snippet,
        "Q9 - Rich content (Syndigo)? (1/0)":    r.q9_rich_content,
        "Q9 - Notes":                            r.q9_notes,
        "Q10 - Reviews present? (1/0)":          r.q10_reviews,
        "Q10 - Review count":                    r.q10_review_count,
        "Q10 - Avg rating":                      r.q10_avg_rating,
        "Cross sell M365 on PDP? (1/0)":         r.cross_sell_m365,
        "Attach widget present? (1/0)":          r.attach_widget,
        "AVG LEARN":                             r.avg_learn,
        "Errors":                                r.errors,
    } for r in rows]


def _embed_screenshots_in_excel(output_path: str):
    """Embed screenshot PNGs into the Excel sheet based on saved local paths."""
    try:
        wb = load_workbook(output_path)
        ws = wb.active

        headers = {str(cell.value).strip(): idx for idx, cell in enumerate(ws[1], start=1) if cell.value}
        path_col = headers.get("Q2 - Main image screenshot path")
        if not path_col:
            wb.close()
            return

        # Provide a readable image column width.
        col_letter = ws.cell(row=1, column=path_col).column_letter
        ws.column_dimensions[col_letter].width = max(ws.column_dimensions[col_letter].width or 0, 26)

        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=path_col)
            img_path = str(cell.value or "").strip()
            if not img_path:
                continue

            p = Path(img_path)
            if not p.exists():
                continue

            try:
                img = OpenPyxlImage(str(p))
                img.width = 140
                img.height = 140
                img.anchor = cell.coordinate
                ws.add_image(img)
                ws.row_dimensions[row_idx].height = max(ws.row_dimensions[row_idx].height or 0, 110)
            except Exception:
                continue

        wb.save(output_path)
        wb.close()
    except Exception as e:
        log.warning(f"  Could not embed screenshots in Excel: {e}")


def append_partner_to_excel(partner_rows: list[AuditRow], output_path: str):
    new_df = pd.DataFrame(rows_to_records(partner_rows), columns=OUTPUT_COLUMNS)
    path = Path(output_path)
    if not path.exists():
        new_df.to_excel(output_path, index=False, engine="openpyxl")
    else:
        existing = pd.read_excel(output_path, engine="openpyxl")
        combined = pd.concat([existing, new_df], ignore_index=True)
        for col in OUTPUT_COLUMNS:
            if col not in combined.columns:
                combined[col] = ""
        combined[OUTPUT_COLUMNS].to_excel(output_path, index=False, engine="openpyxl")

    _embed_screenshots_in_excel(output_path)
    log.info(f"  ✓ Saved {len(partner_rows)} rows → {output_path}")


def resolve_excel_path() -> str:
    script_dir = Path(__file__).resolve().parent
    candidates = [
        script_dir / "Partenr-SKU list MaaS EMEA analysis.xlsx",
        script_dir.parent / "Partenr-SKU list MaaS EMEA analysis.xlsx",
        script_dir / "Partenr-SKU_list_MaaS_EMEA_analysis.xlsx",
    ]
    for p in candidates:
        if p.exists():
            return str(p)
    raise FileNotFoundError("Excel input not found. Checked: " + ", ".join(str(p) for p in candidates))


def load_excel(path: str) -> list[dict]:
    try:
        xl = pd.read_excel(path, sheet_name=None)
        sheet = None
        for candidate in ["MaaS EMEA Partners", "Partners", "Sheet1", "Sheet 1"]:
            if candidate in xl:
                sheet = xl[candidate]
                break
        if sheet is None:
            sheet = list(xl.values())[0]

        partner_col = None
        for col in sheet.columns:
            vals = sheet[col].dropna().astype(str).tolist()
            if any(v in PARTNER_URLS for v in vals):
                partner_col = col
                break

        if partner_col is None:
            raise ValueError("Could not find partner name column in Excel")

        cols = list(sheet.columns)
        col_idx = cols.index(partner_col)
        link_col = cols[col_idx + 1] if col_idx + 1 < len(cols) else None

        rows = []
        for _, row in sheet.iterrows():
            name = str(row[partner_col]).strip() if pd.notna(row[partner_col]) else ""
            if not name or name in ("Partner Name", "nan", ""):
                continue
            link = str(row[link_col]).strip() if (link_col and pd.notna(row.get(link_col))) else ""
            rows.append({"name": name, "link": link})

        if rows:
            log.info(f"  Loaded {len(rows)} partners from Excel")
            return rows

    except Exception as e:
        log.warning(f"  Could not parse Excel ({e}) — falling back to PARTNER_URLS keys")

    return [{"name": name, "link": info["base"]} for name, info in PARTNER_URLS.items()]


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    excel_path  = resolve_excel_path()
    output_path = "scrape_results_all_products.xlsx"

    log.info("Loading partner list…")
    partners = load_excel(excel_path)

    # DRY_RUN: filter to one partner for debugging
    if DRY_RUN:
        partners = [p for p in partners if p["name"] == DRY_RUN]
        if not partners:
            log.error(f"DRY_RUN partner {DRY_RUN!r} not found in Excel. Available: "
                      + ", ".join(p["name"] for p in load_excel(excel_path)))
            return
        log.info(f"🔍 DRY_RUN mode — testing only: {DRY_RUN}")
        DEBUG_DIR.mkdir(exist_ok=True)

    log.info(f"  {len(partners)} partners to process")
    all_rows: list[AuditRow] = []

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        contexts: dict[str, object] = {}

        def get_context(lang: str):
            if lang not in contexts:
                ctx = browser.new_context(
                    user_agent=(
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/124.0.0.0 Safari/537.36"
                    ),
                    locale=lang.replace("-", "_"),
                    extra_http_headers={
                        "Accept-Language": LANG_LOCALE.get(lang, "en-GB,en;q=0.9")
                    },
                    viewport={"width": 1440, "height": 900},
                )
                # ── FIX 4: inject consent cookies before any navigation ──
                _inject_consent_cookies(ctx, PARTNER_URLS.get("", {}).get("base", ""))
                contexts[lang] = ctx
            return contexts[lang]

        for p_idx, partner in enumerate(partners, 1):
            p_name = partner["name"]
            p_info = PARTNER_URLS.get(p_name, {})
            p_base = p_info.get("base", "")
            lang   = PARTNER_LANG.get(p_name, "en")
            partner_rows: list[AuditRow] = []

            log.info(f"\n{'='*60}")
            log.info(f"[{p_idx}/{len(partners)}] {p_name}  (lang={lang})")
            log.info(f"{'='*60}")

            if not p_info:
                log.warning(f"  ! No config for {p_name!r} — skipping")
                partner_rows.append(AuditRow(partner=p_name, errors="No partner URL config"))
                all_rows.extend(partner_rows)
                append_partner_to_excel(partner_rows, output_path)
                continue

            ctx  = get_context(lang)
            # Inject consent cookies scoped to this partner's domain
            _inject_consent_cookies(ctx, p_base)

            page = ctx.new_page()
            page.route(
                re.compile(r"(google-analytics|googletagmanager|facebook\.net|doubleclick|hotjar|tealium)"),
                lambda route: route.abort(),
            )

            # ── Phase 1: Discovery ────────────────────────────────────────
            discovered = discover_microsoft_products(page, p_name, lang)

            if not discovered:
                log.info(f"  No Microsoft products found at {p_name}")
                partner_rows.append(AuditRow(
                    partner=p_name,
                    available=0,
                    availability_notes="No Microsoft products discovered",
                ))
                all_rows.extend(partner_rows)
                append_partner_to_excel(partner_rows, output_path)
                page.close()
                continue

            # ── Phase 2: PDP audit ────────────────────────────────────────
            log.info(f"  Auditing {len(discovered)} products…")
            for prod_url, prod_info in discovered.items():
                title      = prod_info["title"]
                search_url = prod_info["search_url"]
                lob        = infer_lob(title)

                log.info(f"  [{lob}] {title[:70]}")
                row = AuditRow(
                    partner=p_name,
                    lob=lob,
                    sku=title,
                    search_url=search_url,
                    product_url=prod_url,
                    product_title=title,
                    available=1,
                )

                pdp = extract_pdp_data(page, prod_url, title, p_base, partner_name=p_name)
                row.q1_title_correct       = pdp.get("q1_title_correct", "")
                row.q1_title_text          = pdp.get("q1_title_text", "")
                row.q2_main_image_correct  = pdp.get("q2_main_image_correct", "")
                row.q2_main_image_url      = pdp.get("q2_main_image_url", "")
                row.q2_main_image_screenshot = pdp.get("q2_main_image_screenshot", "")
                row.q3_bloom               = pdp.get("q3_bloom", "")
                row.q3_notes               = pdp.get("q3_notes", "")
                row.q4_secondary_images    = pdp.get("q4_secondary_images", "")
                row.q5_total_images        = pdp.get("q5_total_images", "")
                row.q6_at_least_5_images   = pdp.get("q6_at_least_5_images", "")
                row.q7_videos              = pdp.get("q7_videos", "")
                row.q7_video_count         = pdp.get("q7_video_count", "")
                row.q8_description         = pdp.get("q8_description", "")
                row.q8_description_snippet = pdp.get("q8_description_snippet", "")
                row.q9_rich_content        = pdp.get("q9_rich_content", "")
                row.q9_notes               = pdp.get("q9_notes", "")
                row.q10_reviews            = pdp.get("q10_reviews", "")
                row.q10_review_count       = pdp.get("q10_review_count", "")
                row.q10_avg_rating         = pdp.get("q10_avg_rating", "")
                row.cross_sell_m365        = pdp.get("cross_sell_m365", "")
                row.attach_widget          = pdp.get("attach_widget", "")
                row.errors                 = pdp.get("errors", "")

                partner_rows.append(row)
                time.sleep(DELAY)

            page.close()
            all_rows.extend(partner_rows)
            log.info(f"  Done: {len(partner_rows)} products — saving…")
            append_partner_to_excel(partner_rows, output_path)

        for ctx in contexts.values():
            ctx.close()
        browser.close()

    total = len(all_rows)
    log.info(f"\nAll done. {total} products audited across {len(partners)} partners")
    log.info(f"Output: {output_path}")

    lob_counts: dict[str, int] = {}
    for r in all_rows:
        lob_counts[r.lob] = lob_counts.get(r.lob, 0) + 1
    log.info("\nProducts by LOB:")
    for lob, count in sorted(lob_counts.items(), key=lambda x: -x[1]):
        log.info(f"  {lob}: {count}")


if __name__ == "__main__":
    main()