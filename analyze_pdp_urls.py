"""
analyze_pdp_urls.py
-------------------
Legge il file Excel, prende le URL dalla colonna 'PDP LINK' e analizza
automaticamente 17 domande di audit PDP per ogni pagina.

Strategia anti-bot:
  1. Playwright stealth con profilo persistente (browser reale)
  2. cloudscraper / requests come fallback

Dipendenze:
    pip install playwright
    python -m playwright install chromium

Utilizzo:
    python analyze_pdp_urls.py
    python analyze_pdp_urls.py --file "Maas April Analysis.xlsx" --output risultati.xlsx
    python analyze_pdp_urls.py --headless
    python analyze_pdp_urls.py --no-playwright
    python analyze_pdp_urls.py --max-urls 10   # test su prime 10
"""

import re, time, random, argparse, warnings
from pathlib import Path
from urllib.parse import urlparse
import pandas as pd
import requests
import cloudscraper
from bs4 import BeautifulSoup

warnings.filterwarnings("ignore")

TIMEOUT  = 25
DELAY_MIN = 1.5
DELAY_MAX = 3.5
URL_COL  = "PDP LINK"

HEADERS = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                   "AppleWebKit/537.36 (KHTML, like Gecko) "
                   "Chrome/124.0.0.0 Safari/537.36"),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "none",
    "Cache-Control": "max-age=0",
}

STEALTH_JS = """() => {
    Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
    Object.defineProperty(navigator, 'plugins', {get: () => [
        {name:'Chrome PDF Plugin'},{name:'Chrome PDF Viewer'},{name:'Native Client'}]});
    Object.defineProperty(navigator, 'languages', {get: () => ['en-US','en']});
    window.chrome = {runtime:{}, loadTimes:function(){}, csi:function(){}, app:{}};
    const oq = window.navigator.permissions.query;
    window.navigator.permissions.query = (p) =>
        p.name==='notifications' ? Promise.resolve({state:Notification.permission}) : oq(p);
    delete window.__playwright; delete window.__pw_manual; delete window.playwright;
    Object.defineProperty(screen,'width',{get:()=>1920});
    Object.defineProperty(screen,'height',{get:()=>1080});
}"""

_scraper    = cloudscraper.create_scraper(browser={"browser":"chrome","platform":"windows","mobile":False})
_pw_context = None   # impostato in main()

MEDIA_BLOCK = "**/*.{png,jpg,jpeg,gif,svg,webp,woff,woff2,ttf,mp4,mp3}"
MAIN_IMAGE_SCREENSHOT_DIR = Path("PDP analysis") / "main_image_screenshots"


# ── Pre-check URL ──────────────────────────────────────────────────────────

def check_url_status(url: str) -> tuple:
    """
    Verifica il codice HTTP reale usando Playwright (browser vero, bypassa anti-bot).
    Restituisce (status_code, final_url).
    """
    # 1) Playwright — metodo primario, unico affidabile contro Cloudflare/Akamai
    if _pw_context is not None:
        page = None
        try:
            page = _pw_context.new_page()
            try:
                resp = page.goto(url, wait_until="domcontentloaded", timeout=60000)
            except Exception as e:
                err = str(e)
                if "Timeout" in err:
                    # Aspetta che la navigazione si stabilizzi prima di leggere l'URL
                    try:
                        page.wait_for_load_state("domcontentloaded", timeout=15000)
                    except Exception:
                        pass
                    try:
                        page.wait_for_load_state("networkidle", timeout=10000)
                    except Exception:
                        pass
                    page.wait_for_timeout(2000)
                    final_url = page.url
                    print(f"         ⏱  Timeout parziale — uso URL corrente: {final_url[:60]}")
                    page.close()
                    return 200, final_url
                raise
            code      = resp.status if resp else 0
            final_url = page.url
            page.close()
            return code, final_url
        except KeyboardInterrupt:
            if page:
                try: page.close()
                except: pass
            raise
        except Exception as e:
            print(f"         ⚠️  playwright error: {e}")
            if page:
                try: page.close()
                except: pass

    # 2) cloudscraper (fallback senza Playwright)
    try:
        r = _scraper.get(url, headers=HEADERS, timeout=10, stream=True)
        u = r.url; r.close()
        return r.status_code, u
    except Exception:
        pass

    # 3) requests puro
    try:
        r = requests.get(url, headers=HEADERS, timeout=10, allow_redirects=True, stream=True)
        u = r.url; r.close()
        return r.status_code, u
    except Exception:
        return 0, url


# ── Fetch completo per analisi ─────────────────────────────────────────────

def fetch_page(url: str) -> tuple:
    """Scarica l'HTML completo. Restituisce (BeautifulSoup|None, status_str)."""
    global _pw_context

    # 1) Playwright — riusa il contesto persistente, già su URL corretta
    if _pw_context is not None:
        page = None
        try:
            page = _pw_context.new_page()
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=60000)
            except Exception as e:
                if "Timeout" not in str(e):
                    raise
                print(f"         ⏱  Timeout goto — tento lettura HTML parziale")
            # Scroll per triggerare lazy load
            try:
                page.evaluate("window.scrollTo(0, document.body.scrollHeight / 3)")
                page.wait_for_timeout(random.randint(1200, 2500))
                page.evaluate("window.scrollTo(0, document.body.scrollHeight * 2 / 3)")
                page.wait_for_timeout(random.randint(600, 1200))
            except Exception:
                pass
            # Retry page.content() — la pagina potrebbe essere ancora in navigazione
            html = None
            for attempt in range(5):
                try:
                    html = page.content()
                    break
                except Exception as ce:
                    if attempt < 4:
                        page.wait_for_timeout(2000)  # aspetta 2s e riprova
                    else:
                        raise ce
            if html is None:
                raise RuntimeError("page.content() fallito dopo 5 tentativi")
            page.close()
            page = None
            if len(html) > 1000:
                return BeautifulSoup(html, "html.parser"), "ok (playwright)"
        except KeyboardInterrupt:
            if page:
                try: page.close()
                except: pass
            raise
        except Exception as e:
            err = str(e)
            print(f"         ⚠️  playwright fetch error: {e}")
            if page:
                try: page.close()
                except: pass
            # Browser chiuso inaspettatamente — disabilita Playwright per le prossime URL
            if "closed" in err.lower() or "browser" in err.lower() or "context" in err.lower():
                print("         🔴 Browser Playwright chiuso — passo a cloudscraper per le URL rimanenti")
                _pw_context = None

    # 2) cloudscraper
    try:
        r = _scraper.get(url, headers=HEADERS, timeout=TIMEOUT, allow_redirects=True)
        if r.status_code == 200 and len(r.text) > 500:
            return BeautifulSoup(r.text, "html.parser"), "ok (cloudscraper)"
    except Exception:
        pass

    # 3) requests
    try:
        s = requests.Session(); s.headers.update(HEADERS)
        r = s.get(url, timeout=TIMEOUT, allow_redirects=True)
        if r.status_code == 200 and len(r.text) > 500:
            return BeautifulSoup(r.text, "html.parser"), "ok (requests)"
        return None, f"blocked ({r.status_code})"
    except Exception:
        return None, "error"


def _sanitize_filename(value: str, fallback: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", (value or fallback)).strip("_")
    return cleaned or fallback


def _capture_main_image_screenshot(page, partner_name: str, product_title: str) -> str:
    """Capture a visible main product image using generic selectors (no ABT-specific selector)."""
    try:
        MAIN_IMAGE_SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    except Exception:
        return ""

    safe_partner = _sanitize_filename(partner_name, "partner")
    safe_title = _sanitize_filename(product_title, "product")
    filename = f"{safe_partner}_{safe_title}"[:140] + ".png"
    out_path = MAIN_IMAGE_SCREENSHOT_DIR / filename

    selectors = [
        ".product-images-wrapper img",
        ".gallery-large-image img",
        "[class*='main-image'] img",
        "[class*='hero-image'] img",
        "[class*='pdp-image'] img",
        "[class*='gallery__main'] img",
        "[class*='product-hero'] img",
        "[class*='product-image'] img",
        "img[itemprop='image']",
        "picture img",
    ]

    for sel in selectors:
        try:
            loc = page.locator(sel)
            count = loc.count()
            if count == 0:
                continue

            for i in range(min(count, 6)):
                candidate = loc.nth(i)
                try:
                    if not candidate.is_visible():
                        continue
                    candidate.scroll_into_view_if_needed(timeout=2000)
                    page.wait_for_timeout(150)
                    candidate.screenshot(path=str(out_path), timeout=5000)
                    return str(out_path)
                except Exception:
                    continue
        except Exception:
            continue

    return ""


def _domain_from_url(page_url: str) -> str:
    try:
        return (urlparse(page_url).netloc or "").lower()
    except Exception:
        return ""


def _keyword_set_for_domain(page_url: str) -> tuple:
    """Return (buy_keywords, unavailable_keywords) tuned by site language/domain."""
    domain = _domain_from_url(page_url)

    buy_common = ["add to cart", "add to basket", "buy now", "order now", "shop now"]
    unavail_common = ["out of stock", "unavailable", "sold out", "coming soon", "pre-order", "preorder"]

    lang_buy = {
        "de": ["in den warenkorb", "in den warenkorb legen", "kaufen", "jetzt kaufen", "bestellen"],
        "it": ["aggiungi al carrello", "compra ora", "acquista", "acquista ora"],
        "fr": ["ajouter au panier", "acheter", "acheter maintenant"],
        "es": ["anadir al carrito", "comprar ahora", "comprar"],
        "pt": ["adicionar ao carrinho", "comprar agora", "comprar"],
        "nl": ["in winkelwagen", "toevoegen", "bestellen", "nu kopen"],
        "fi": ["lisaa koriin", "lisaa ostoskoriin", "osta heti"],
        "no": ["legg i handlekurv", "legg til i handlekurv", "kjop na"],
        "sv": ["lagg i varukorg", "kop nu"],
        "da": ["tilfoj til kurv", "kob nu"],
        "pl": ["dodaj do koszyka", "kup teraz"],
    }
    lang_unavail = {
        "de": ["ausverkauft", "nicht verfugbar", "nicht lieferbar"],
        "it": ["non disponibile", "esaurito"],
        "fr": ["epuise", "indisponible", "rupture de stock"],
        "es": ["no disponible", "agotado", "sin stock"],
        "pt": ["indisponivel", "esgotado", "sem estoque"],
        "nl": ["niet beschikbaar", "uitverkocht"],
        "fi": ["loppuunmyyty", "ei saatavilla"],
        "no": ["utsolgt", "ikke tilgjengelig", "ikke pa lager"],
        "sv": ["slutsald", "inte tillganglig"],
        "da": ["udsolgt", "ikke tilgaengelig"],
        "pl": ["niedostepny", "wyprzedany", "brak w magazynie"],
    }

    lang = ""
    if domain.endswith(".de"):
        lang = "de"
    elif domain.endswith(".it"):
        lang = "it"
    elif domain.endswith(".fr"):
        lang = "fr"
    elif domain.endswith(".es"):
        lang = "es"
    elif domain.endswith(".pt") or domain.endswith(".br"):
        lang = "pt"
    elif domain.endswith(".nl"):
        lang = "nl"
    elif domain.endswith(".fi"):
        lang = "fi"
    elif domain.endswith(".no"):
        lang = "no"
    elif domain.endswith(".se"):
        lang = "sv"
    elif domain.endswith(".dk"):
        lang = "da"
    elif domain.endswith(".pl"):
        lang = "pl"

    buy_kws = list(buy_common)
    unavail_kws = list(unavail_common)

    if lang:
        buy_kws.extend(lang_buy.get(lang, []))
        unavail_kws.extend(lang_unavail.get(lang, []))
    else:
        # Unknown TLD: use a broad multilingual fallback.
        for values in lang_buy.values():
            buy_kws.extend(values)
        for values in lang_unavail.values():
            unavail_kws.extend(values)

    # Normalize accents for robust matching against plain-ascii HTML text.
    def _norm_items(items):
        out = []
        for item in items:
            low = item.lower()
            low = low.replace("\u00e4", "a").replace("\u00f6", "o").replace("\u00fc", "u")
            low = low.replace("\u00e0", "a").replace("\u00e1", "a").replace("\u00e2", "a")
            low = low.replace("\u00e8", "e").replace("\u00e9", "e").replace("\u00ea", "e")
            low = low.replace("\u00ec", "i").replace("\u00ed", "i")
            low = low.replace("\u00f2", "o").replace("\u00f3", "o")
            low = low.replace("\u00f9", "u").replace("\u00fa", "u")
            out.append(low)
        return out

    return _norm_items(buy_kws), _norm_items(unavail_kws)


# ── Funzioni di analisi ────────────────────────────────────────────────────

def q_mobile_friendly(soup):
    if soup.find("meta", attrs={"name": re.compile("viewport", re.I)}): return "Y"
    return "Y" if any("@media" in s.get_text() for s in soup.find_all("style")) else "N"

def q_product_title(soup, product_title: str = "") -> str:
    """
    Per prodotti Surface: H1 deve contenere un titolo Microsoft Copilot+PC richiesto.
    Per prodotti M365 / Office 2024: H1 è corretto se contiene M365 Personal,
    M365 Family o Office 2024.
    Altrimenti: H1 deve contenere almeno metà delle keyword significative del Product Title.
    """
    h1 = soup.find("h1")
    if not h1:
        return "N"
    h1_text = h1.get_text(strip=True).lower()
    if not h1_text:
        return "N"

    def _norm(s: str) -> str:
        # Normalizza: lowercase, rimuove simboli/punteggiatura e compatta spazi
        s = s.lower().replace("+", " plus ")
        s = re.sub(r"[^a-z0-9\s]", " ", s)
        return " ".join(s.split())

    h1_norm = _norm(h1_text)

    # Regola speciale Surface: solo per PC (non accessori)
    # Gli accessori Surface (tastiere, mouse, penne, dock, ecc.) non richiedono il pattern Copilot+PC
    SURFACE_ACCESSORY_KWS = [
        "keyboard", "mouse", "pen", "dock", "headphone", "earbud",
        "stand", "cover", "case", "sleeve", "charger", "adapter", "hub",
        "signature", "arc", "type cover",
        # Finnish / Nordic
        "näppäimistö", "hiiri", "laturi", "kotelo",
    ]
    pt_lower = (product_title or "").lower()
    is_surface = "surface" in pt_lower
    is_surface_accessory = is_surface and any(k in pt_lower for k in SURFACE_ACCESSORY_KWS)
    if is_surface and not is_surface_accessory:
        h1_tokens = set(re.findall(r"[a-z0-9]+", h1_norm))
        required_token_sets = [
            {"microsoft", "surface", "copilot", "plus", "pc"},
            {"microsoft", "pro", "copilot", "plus", "pc"},
        ]
        return "Y" if any(req <= h1_tokens for req in required_token_sets) else "N"

    if any(k in pt_lower for k in ["m365", "microsoft 365", "office 2024"]):
        allowed_phrases = [
            "m365 personal",
            "microsoft 365 personal",
            "m365 family",
            "microsoft 365 family",
            "office 2024",
        ]
        return "Y" if any(phrase in h1_norm for phrase in allowed_phrases) else "N"

    if not product_title:
        return "Y" if len(h1_text) > 5 else "N"
    STOPWORDS = {"the","and","for","with","per","von","und","les","los","las",
                 "con","pro","pc","gb","plus","microsoft","surface"}
    words = [w for w in re.findall(r"[a-z0-9]+", product_title.lower())
             if len(w) > 2 and w not in STOPWORDS]
    if not words:
        return "Y" if len(h1_text) > 5 else "N"
    matched = sum(1 for w in words if w in h1_text)
    return "Y" if matched >= max(1, len(words) // 2) else "N"

def _is_software_product(product_title: str) -> bool:
    pt = product_title.lower()
    return any(k in pt for k in ["m365", "microsoft 365", "office", "windows"])


def q_main_image(soup, product_title: str = "") -> str:
    """
    Per i prodotti hardware Surface: Y se l'immagine principale mostra il
    Microsoft Bloom / visual Copilot+ aggiornato.
    Per software (M365, Office, Windows): Y se esiste un'immagine prodotto principale.
    """
    if _is_software_product(product_title):
        # Software: controlla solo che esista un'immagine prodotto
        kws = ["product","main","hero","primary","pdp","gallery","photo","packshot"]
        for img in soup.find_all("img"):
            txt = " ".join([" ".join(img.get("class",[])), img.get("id",""),
                            img.get("alt",""), img.get("src",""),
                            img.get("data-src",""), img.get("data-lazy-src","")]).lower()
            if any(k in txt for k in kws): return "Y"
        # Also check <picture> / <source> elements (some sites use no bare <img>)
        if soup.find("picture"): return "Y"
        for src_tag in soup.find_all("source"):
            srcset = (src_tag.get("srcset","") or src_tag.get("data-srcset","")).lower()
            if any(ext in srcset for ext in [".jpg",".jpeg",".png",".webp"]): return "Y"
        # Check div/span with product-image class/id patterns
        IMG_CLS = ["product-image","product-photo","product-media","packshot","product-img"]
        for tag in soup.find_all(["div","span","figure"]):
            cls_id = (" ".join(tag.get("class",[])) + " " + tag.get("id","")).lower()
            if any(k in cls_id for k in IMG_CLS): return "Y"
        return "Y" if soup.find_all("img") else "N"
    else:
        # Hardware Surface PC: Y se esiste un'immagine prodotto principale.
        # La presenza del visual Copilot+ è desumibile dal contesto della pagina;
        # non richiediamo che il filename/alt dell'img contenga esplicitamente "bloom".
        BLOOM_KWS = ["bloom","copilot","copilot-plus","copilot plus",
                     "surface-pro-11","surface-laptop-7",
                     "surface pro 11","surface laptop 7"]
        MAIN_KWS  = ["product","main","hero","primary","pdp",
                     "gallery","photo","packshot","featured"]
        # Passaggio 1: img con keyword bloom nell'src/alt → Y certo
        for img in soup.find_all("img"):
            src = (img.get("src","") or img.get("data-src","") or img.get("data-lazy-src","")).lower()
            alt = img.get("alt","").lower()
            if any(k in (src + alt) for k in BLOOM_KWS):
                return "Y"
        # Passaggio 2: <source> srcset con keyword bloom
        for src_tag in soup.find_all("source"):
            srcset = (src_tag.get("srcset","") or src_tag.get("data-srcset","")).lower()
            if any(k in srcset for k in BLOOM_KWS): return "Y"
        # Passaggio 3: immagine principale presente + pagina menziona Copilot/bloom
        page_text = soup.get_text().lower()
        has_img = bool(soup.find("img") or soup.find("picture"))
        if has_img and any(k in page_text for k in ["copilot","bloom","copilot plus","copilot+"]):
            # Verifica che esista almeno un img con keyword prodotto (non solo nav/logo)
            for img in soup.find_all("img"):
                src = (img.get("src","") or img.get("data-src","") or "").lower()
                alt = img.get("alt","").lower()
                cls = " ".join(img.get("class",[])).lower()
                if any(k in (src + alt + cls) for k in MAIN_KWS):
                    if not any(bad in (src + cls) for bad in ["logo","icon","sprite","banner"]):
                        return "Y"
            # Se c'è una <picture> e la pagina menziona Copilot → Y
            if soup.find("picture"): return "Y"
        return "N"

def q_main_image_highres(soup):
    for img in soup.find_all("img"):
        if any(int(w) >= 800 for w in re.findall(r"(\d+)w", img.get("srcset",""))): return "Y"
        if any(int(d) >= 800 for d in re.findall(r"[/_=](\d{3,4})[/_x?&]", img.get("src",""))): return "Y"
    return "N"

def q_secondary_images(soup):
    """
    Conta immagini secondarie solo quando c'e evidenza concreta di gallery PDP.
    Evita falsi positivi da immagini decorative/related products.
    """
    # Container di SOLI thumbnail
    THUMB_ONLY_KWS = ["thumb", "fotorama__nav", "carousel-indicators",
                      "slick-dots", "gallery-nav", "gallery-thumbs",
                      "alt-images", "product-thumbnails", "more-views",
                      "image-list", "additional-images", "product-image-thumb",
                      "swiper-pagination", "thumbnails-list", "pdp-thumbnails"]
    # Container gallery che include il main hero
    GALLERY_ALL_KWS = ["gallery", "carousel", "swiper", "fotorama", "slider",
                       "product-images", "pdp-gallery", "media-gallery",
                       "product-media", "product-photo", "image-gallery",
                       "photo-gallery", "images-container", "product__images",
                       "product_images", "alternate-image"]

    def _img_srcs(imgs):
        """Raccoglie src univoci (src o data-src), senza query string."""
        seen, out = set(), []
        for img in imgs:
            src = (img.get("src") or img.get("data-src") or
                   img.get("data-lazy") or img.get("data-original") or "")
            src = src.split("?")[0].strip()
            if not src:
                continue
            low = src.lower()
            if any(k in low for k in ["logo", "icon", "sprite", "banner", "placeholder"]):
                continue
            if src not in seen:
                seen.add(src)
                out.append(img)
        return out

    # Keyword che indicano sezioni di prodotti correlati/raccomandati (da escludere).
    EXCLUDE_KWS = ["related","recommend","upsell","cross-sell","crosssell",
                   "similar","also-bought","you-may","customers-also",
                   "accessories","bundle","suggestion","promoted"]

    def _is_excluded(tag):
        cls_id = (" ".join(tag.get("class", [])) + " " + tag.get("id", "")).lower()
        return any(kw in cls_id for kw in EXCLUDE_KWS)

    def _has_excluded_ancestor(tag):
        for parent in tag.parents:
            if _is_excluded(parent): return True
        return False

    # 1) Cerca container di soli thumbnail
    for tag in soup.find_all(True):
        if _is_excluded(tag) or _has_excluded_ancestor(tag): continue
        cls_id = (" ".join(tag.get("class", [])) + " " + tag.get("id", "")).lower()
        if any(kw in cls_id for kw in THUMB_ONLY_KWS):
            imgs = _img_srcs(tag.find_all("img"))
            if imgs:
                return ("Y" if imgs else "N"), len(imgs)

    # 2) Cerca container gallery completo
    for tag in soup.find_all(True):
        if _is_excluded(tag) or _has_excluded_ancestor(tag): continue
        cls_id = (" ".join(tag.get("class", [])) + " " + tag.get("id", "")).lower()
        if any(kw in cls_id for kw in GALLERY_ALL_KWS):
            imgs = _img_srcs(tag.find_all("img"))
            if len(imgs) >= 2:
                count = len(imgs) - 1  # escludi main image
                return "Y", count

    # 3) Fallback conservativo: cerca ruoli/dataset tipici di gallery PDP
    role_containers = soup.find_all(
        lambda t: t.has_attr("data-gallery-role") or t.has_attr("data-role")
    )
    for tag in role_containers:
        if _is_excluded(tag) or _has_excluded_ancestor(tag): continue
        attrs_text = " ".join([str(v) for v in tag.attrs.values()]).lower()
        if any(k in attrs_text for k in ["gallery", "thumbnail", "thumb", "media"]):
            imgs = _img_srcs(tag.find_all("img"))
            if len(imgs) >= 2:
                return "Y", len(imgs) - 1

    return "N", 0


def q_360_image(soup):
    t = soup.get_text().lower()
    # Check for 360-degree view indicators, but avoid false positives from "365" (Microsoft 365)
    if any(k in t for k in ["360 degree", "360-degree", "360° view", "spin view", "360 spin", "rotate product", "rotazione prodotto"]):
        return "Y"
    # Fallback: "360" only if NOT followed by "5" (to exclude "365")
    import re
    if re.search(r"360(?!5)", t):
        return "Y"
    return "N"

def q_videos(soup):
    # Only unambiguous video hosting domains (removed "msn", "akamaized" — too generic for CDN images)
    VIDEO_DOMAINS = ["youtube.com","youtu.be","vimeo.com",
                     "microsoft.com/en-us/videoplayer",
                     "dailymotion.com","brightcove.net","jwplatform.com","jwplayer.com",
                     "vidyard.com","wistia.com","kaltura.com",
                     "cloudflare-stream.com","limelight.com"]
    VIDEO_EXTS    = [".mp4",".webm",".ogg",".m3u8",".flv",".mov"]
    # Only multi-word / specific class tokens — "video" alone is too common on product pages
    VIDEO_CLS     = ["video-player","video-wrapper","product-video",
                     "pdp-video","js-video","brightcove-player","jwplayer",
                     "video-container","video-embed","video-module","video-block",
                     "video-section","media-player"]

    def _has_video_source(tag):
        """True only if there is a <source type='video/...'> inside tag (not from <picture>)."""
        for s in tag.find_all("source"):
            if s.parent and s.parent.name == "picture":
                continue   # <picture> sources are images, not video
            t = (s.get("type","") or "").lower()
            if t.startswith("video/"): return True
        return False

    # 1. <video> tag
    if soup.find("video"): return "Y"
    # 2. <source type="video/..."> not inside <picture>
    if _has_video_source(soup): return "Y"
    # 3. iframes pointing to known video domains
    for iframe in soup.find_all("iframe"):
        for attr in ("src", "data-src", "data-lazy-src", "data-video-src"):
            val = iframe.get(attr, "").lower()
            if any(d in val for d in VIDEO_DOMAINS): return "Y"
    # 4. Specific video container class/id + concrete nested video/iframe (NOT <source> alone)
    for tag in soup.find_all(True):
        cls_id = (" ".join(tag.get("class", [])) + " " + tag.get("id", "")).lower()
        if any(k in cls_id for k in VIDEO_CLS):
            has_nested = bool(tag.find("video") or tag.find("iframe"))
            has_data   = bool(tag.get("data-video-id") or tag.get("data-video-src") or
                              tag.get("data-video-url"))
            if has_nested or has_data: return "Y"
    # 5. JSON-LD VideoObject
    for script in soup.find_all("script", attrs={"type": re.compile(r"ld\+json", re.I)}):
        if "videoobject" in script.get_text(" ", strip=True).lower(): return "Y"
    # 6. data-* attributes with video domain or extension (skip image/picture attributes)
    for tag in soup.find_all(True):
        for attr_name in tag.attrs:
            if attr_name.startswith("data-") and "src" not in attr_name and "image" not in attr_name:
                val = (tag.get(attr_name) or "").lower()
                if any(d in val for d in VIDEO_DOMAINS): return "Y"
                if any(val.endswith(ext) for ext in VIDEO_EXTS): return "Y"
    # 7. href/onclick with video file extension or domain (NOT src — too many image src hits)
    for tag in soup.find_all(True):
        for attr_name in ("href", "onclick"):
            val = (tag.get(attr_name) or "").lower()
            if any(val.endswith(ext) for ext in VIDEO_EXTS): return "Y"
            if any(d in val for d in VIDEO_DOMAINS): return "Y"

    return "N"

def q_bullet_points(soup):
    return "Y" if any(len(l.find_all("li")) >= 3 for l in soup.find_all(["ul","ol"])) else "N"

def q_description(soup):
    kws = ["description","overview","about","details","beschreibung","summary","info"]
    for kw in kws:
        el = soup.find(lambda t: t.name in ["div","section","p"]
                       and kw in " ".join(t.get("class",[])).lower())
        if el and len(el.get_text(strip=True)) > 50: return "Y"
    return "Y" if any(len(p.get_text(strip=True)) > 100 for p in soup.find_all("p")) else "N"

def q_specs(soup):
    if soup.find("table"): return "Y"
    kws = ["spec","technical","feature","characteristic","spezifikation","attribut"]
    return "Y" if any(soup.find(lambda t: t.name in ["div","section","dl","table"]
                                and kw in " ".join(t.get("class",[])).lower())
                      for kw in kws) else "N"

def q_rich_content(soup):
    kws = ["rich-content","a-plus","aplus","enhanced","brand-story","ebc","richcontent","brandcontent"]
    for t in soup.find_all(True):
        if any(kw in (" ".join(t.get("class",[])) + t.get("id","")).lower() for kw in kws): return "Y"
    return "Y" if any(d in iframe.get("src","").lower()
                      for iframe in soup.find_all("iframe")
                      for d in ["alchemy","salsify","syndigo","bazaarvoice"]) else "N"

def q_reviews(soup):
    t = soup.get_text().lower()
    if any(k in t for k in ["review","rating","stars","recensione","bewertung","avis"]): return "Y"
    return "Y" if soup.find_all(attrs={"itemprop": re.compile("rating|review", re.I)}) else "N"

def q_ms_branding(soup):
    return "Y" if "microsoft" in soup.get_text().lower() else "N"

def q_add_to_cart(soup, page_url: str = ""):
    buy_kws, unavail_kws = _keyword_set_for_domain(page_url)

    page_text = soup.get_text(" ", strip=True).lower()
    page_text = page_text.replace("ä", "a").replace("ö", "o").replace("ü", "u")
    page_text = page_text.replace("à", "a").replace("á", "a").replace("â", "a")
    page_text = page_text.replace("è", "e").replace("é", "e").replace("ê", "e")
    page_text = page_text.replace("ì", "i").replace("í", "i")
    page_text = page_text.replace("ò", "o").replace("ó", "o")
    page_text = page_text.replace("ù", "u").replace("ú", "u")

    # Availability negatives have precedence over generic buy phrases.
    if any(k in page_text for k in unavail_kws):
        return "N"

    # Strong signal: localized buy CTA exists in visible text.
    if any(k in page_text for k in buy_kws):
        return "Y"

    CART_CLS = ["add-to-cart", "addtocart", "cart-button", "buy-button", "basket-button",
                "add-cart", "shop-button", "order-button", "purchase-button", "warenkorb"]
    for tag in soup.find_all(["button", "a", "input"]):
        cls_id = (" ".join(tag.get("class", [])) + " " + tag.get("id", "")).lower()
        if any(k in cls_id for k in CART_CLS):
            return "Y"

        attrs_text = " ".join([
            tag.get_text(" ", strip=True),
            str(tag.get("value", "")),
            str(tag.get("aria-label", "")),
            str(tag.get("title", "")),
        ]).lower()
        attrs_text = attrs_text.replace("ä", "a").replace("ö", "o").replace("ü", "u")
        attrs_text = attrs_text.replace("à", "a").replace("á", "a").replace("â", "a")
        attrs_text = attrs_text.replace("è", "e").replace("é", "e").replace("ê", "e")
        attrs_text = attrs_text.replace("ì", "i").replace("í", "i")
        attrs_text = attrs_text.replace("ò", "o").replace("ó", "o")
        attrs_text = attrs_text.replace("ù", "u").replace("ú", "u")

        if any(k in attrs_text for k in unavail_kws):
            return "N"
        if any(k in attrs_text for k in buy_kws):
            return "Y"

    return "N"

def q_crosssell(soup):
    kws = ["related","recommended","you may also","customers also","upsell","similar",
           "accessories","empfehlung","ähnliche","correlati","du kanske","liknande",
           "tilleggsprodukter","andere kunden","frequently bought","bundle"]
    return "Y" if any(k in soup.get_text().lower() for k in kws) else "N"


def q_main_image_url(soup, product_title: str = "") -> str:
    """
    Restituisce l'URL assoluto (o src) dell'immagine principale del prodotto,
    oppure una stringa vuota se non trovata.
    """
    MAIN_KWS  = ["product","main","hero","primary","pdp",
                 "gallery","photo","packshot","featured"]
    SKIP_KWS  = ["logo","icon","sprite","banner","placeholder",
                 "swatch","thumbnail","thumb","badge","flag"]
    EXCLUDE_ANCESTORS = ["related","recommend","upsell","cross-sell","crosssell",
                         "similar","also-bought","accessories","bundle","suggestion"]

    def _ancestor_excluded(tag):
        for p in tag.parents:
            cls_id = (" ".join(p.get("class",[])) + " " + p.get("id","")).lower()
            if any(k in cls_id for k in EXCLUDE_ANCESTORS): return True
        return False

    def _best_src(img):
        """Picks the highest-resolution src available on an <img> tag."""
        # Prefer srcset largest entry
        srcset = img.get("srcset","") or img.get("data-srcset","")
        if srcset:
            parts = [p.strip().split() for p in srcset.split(",") if p.strip()]
            # parts is list of [url, descriptor?]
            try:
                best = max(parts, key=lambda p: int(p[1].rstrip("wx")) if len(p)>1 else 0)
                if best: return best[0]
            except (ValueError, IndexError):
                pass
        for attr in ("src","data-src","data-lazy","data-original","data-zoom-image"):
            v = img.get(attr,"")
            if v and not v.startswith("data:"): return v
        return ""

    # 1) img with MAIN_KWS in class/id/alt/src, no SKIP_KWS
    for img in soup.find_all("img"):
        if _ancestor_excluded(img): continue
        src = _best_src(img)
        if not src: continue
        alt = img.get("alt","").lower()
        cls = " ".join(img.get("class",[])).lower()
        combined = (src.lower() + " " + alt + " " + cls)
        if any(k in combined for k in SKIP_KWS): continue
        if any(k in combined for k in MAIN_KWS): return src

    # 2) <picture> with <source> — return the first valid non-skipped src
    for pic in soup.find_all("picture"):
        if _ancestor_excluded(pic): continue
        for src_tag in pic.find_all("source"):
            srcset = src_tag.get("srcset","") or src_tag.get("data-srcset","")
            if not srcset: continue
            url = srcset.split(",")[0].strip().split()[0]
            if url and not any(k in url.lower() for k in SKIP_KWS): return url

    # 3) Fallback: largest img on page by pixel dimensions or order
    best_img, best_area = None, 0
    for img in soup.find_all("img"):
        if _ancestor_excluded(img): continue
        src = _best_src(img)
        if not src: continue
        if any(k in src.lower() for k in SKIP_KWS): continue
        try:
            w = int(img.get("width",0) or 0)
            h = int(img.get("height",0) or 0)
        except ValueError:
            w = h = 0
        area = w * h
        if area > best_area:
            best_area = area
            best_img = src
    return best_img or ""


# ── Analisi singola URL ────────────────────────────────────────────────────

BLOCKED = "BLOCKED"

def analyze_url(url: str, product_title: str = "", partner_name: str = "") -> dict:
    soup, status = fetch_page(url)
    time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))
    screenshot_path = ""
    if _pw_context is not None and status.startswith("ok (playwright)"):
        page = None
        try:
            page = _pw_context.new_page()
            page.goto(url, wait_until="domcontentloaded", timeout=45000)
            page.wait_for_timeout(random.randint(700, 1500))
            screenshot_path = _capture_main_image_screenshot(page, partner_name, product_title)
        except Exception:
            screenshot_path = ""
        finally:
            if page:
                try:
                    page.close()
                except Exception:
                    pass

    if soup is None:
        return {"Fetch status": status,
                "Prodotto ordinabile?": BLOCKED, "Titolo prodotto (H1)?": BLOCKED,
                "Immagine principale?": BLOCKED, "URL immagine principale": "",
                "Immagine alta risoluzione?": BLOCKED,
                "Immagini secondarie?": BLOCKED, "N. immagini secondarie": 0,
                "Immagine 360°?": BLOCKED, "Video prodotto?": BLOCKED,
                "Bullet points?": BLOCKED, "Descrizione prodotto?": BLOCKED,
                "Specifiche tecniche?": BLOCKED, "Rich Content?": BLOCKED,
                "Recensioni / Rating?": BLOCKED, "Branding Microsoft?": BLOCKED,
                "Mobile ottimizzato?": BLOCKED, "Cross-sell?": BLOCKED}
    sec_yn, sec_count = q_secondary_images(soup)
    return {"Fetch status": status,
            "Prodotto ordinabile?": q_add_to_cart(soup, url),
            "Titolo prodotto (H1)?": q_product_title(soup, product_title),
            "Immagine principale?": q_main_image(soup, product_title),
            "URL immagine principale": screenshot_path,
            "Immagine alta risoluzione?": q_main_image_highres(soup),
            "Immagini secondarie?": sec_yn, "N. immagini secondarie": sec_count,
            "Immagine 360°?": q_360_image(soup), "Video prodotto?": q_videos(soup),
            "Bullet points?": q_bullet_points(soup),
            "Descrizione prodotto?": q_description(soup),
            "Specifiche tecniche?": q_specs(soup), "Rich Content?": q_rich_content(soup),
            "Recensioni / Rating?": q_reviews(soup), "Branding Microsoft?": q_ms_branding(soup),
            "Mobile ottimizzato?": q_mobile_friendly(soup), "Cross-sell?": q_crosssell(soup)}


# ── Export Excel ───────────────────────────────────────────────────────────

def save_excel(results_df: pd.DataFrame, path: str) -> None:
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as OpenPyxlImage
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        results_df.to_excel(writer, sheet_name="Analisi PDP", index=False)
        ws = writer.sheets["Analisi PDP"]
        hf = PatternFill("solid", start_color="0078D4")
        for cell in ws[1]:
            cell.fill = hf
            cell.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
        g = PatternFill("solid", start_color="C6EFCE")
        r = PatternFill("solid", start_color="FFC7CE")
        o = PatternFill("solid", start_color="FFEB9C")
        y = PatternFill("solid", start_color="FFF2CC")
        # Find the column index for "URL immagine principale" to skip Y/N coloring
        url_col_idx = None
        for cell in ws[1]:
            if cell.value == "URL immagine principale":
                url_col_idx = cell.column
                break
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font = Font(name="Calibri", size=10)
                if cell.column == url_col_idx:
                    cell.alignment = Alignment(horizontal="left", wrap_text=False)
                    continue
                cell.alignment = Alignment(horizontal="center")
                v = str(cell.value).upper() if cell.value is not None else ""
                if v == "Y":           cell.fill = g
                elif v == "N":         cell.fill = r
                elif v == "BLOCKED":   cell.fill = o
                elif "404" in v or "NOT_FOUND" in v: cell.fill = y
        for i, cols in enumerate(ws.columns, 1):
            col_header = ws.cell(row=1, column=i).value or ""
            if col_header == "URL immagine principale":
                ws.column_dimensions[get_column_letter(i)].width = 26
            else:
                ws.column_dimensions[get_column_letter(i)].width = min(
                    max(len(str(c.value or "")) for c in cols) + 3, 45)

        # Embed real screenshot PNGs for main image column when local path exists.
        if url_col_idx is not None:
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=url_col_idx)
                raw = str(cell.value or "").strip()
                if not raw:
                    continue

                img_path = Path(raw)
                if not img_path.is_absolute():
                    img_path = Path(__file__).resolve().parent / img_path
                if not img_path.exists():
                    continue

                try:
                    img = OpenPyxlImage(str(img_path))
                    img.width = 120
                    img.height = 120
                    img.anchor = cell.coordinate
                    ws.add_image(img)
                    ws.row_dimensions[row_idx].height = max(ws.row_dimensions[row_idx].height or 0, 92)
                    cell.value = ""
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                except Exception:
                    continue
        ws.freeze_panes = "H2"


# ── Main ───────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Analizza URL PDP da file Excel")
    parser.add_argument("--file",          default="May Availability Maas EMEA.xlsx")
    parser.add_argument("--output",        default="PDP_URL_Analysis_Results.xlsx")
    parser.add_argument("--no-playwright", action="store_true")
    parser.add_argument("--headless",      action="store_true")
    parser.add_argument("--checkpoint",    type=int, default=5,
                        help="Salva ogni N URL (default: 5)")
    parser.add_argument("--max-urls",      type=int, default=0,
                        help="Limita a N URL per test (0 = tutte)")
    parser.add_argument("--user-data-dir", default="",
                        help="Percorso profilo Chrome (rilevato automaticamente se vuoto)")
    parser.add_argument("--browser-channel", default="chrome",
                        choices=["chrome","msedge","chromium"])
    parser.add_argument("--chrome-profile", default="Default",
                        help="Nome profilo Chrome: 'Default', 'Profile 1', ecc.")
    args = parser.parse_args()

    # ── Rileva automaticamente il profilo Chrome dell'utente ─────────────
    import os, platform
    if not args.user_data_dir:
        sys_name = platform.system()
        if sys_name == "Windows":
            base = os.path.join(os.environ.get("LOCALAPPDATA",""), "Google","Chrome","User Data")
        elif sys_name == "Darwin":
            base = os.path.expanduser("~/Library/Application Support/Google/Chrome")
        else:
            base = os.path.expanduser("~/.config/google-chrome")
        args.user_data_dir = base
        print(f"📁 Profilo Chrome rilevato: {base} (profilo: {args.chrome_profile})")
    else:
        print(f"📁 Profilo Chrome: {args.user_data_dir} (profilo: {args.chrome_profile})")

    print(f"\n📂 Lettura file: {args.file}")
    df = pd.read_excel(args.file)
    if URL_COL not in df.columns:
        raise ValueError(f"Colonna '{URL_COL}' non trovata. Disponibili: {list(df.columns)}")

    url_mask = df[URL_COL].astype(str).str.startswith("http", na=False)
    df_urls  = df[url_mask].copy()
    if args.max_urls > 0:
        df_urls = df_urls.head(args.max_urls)
    total = len(df_urls)
    print(f"✅ {total} URL da analizzare | checkpoint ogni {args.checkpoint} URL\n")

    results = []
    global _pw_context

    def _run():
        for i, (idx, row) in enumerate(df_urls.iterrows(), 1):
            orig_url = row[URL_COL]
            partner  = str(row.get("Partner Name", "?"))
            title    = str(row.get("Product Title", "?"))[:45]
            print(f"[{i:03d}/{total}] {partner} | {title}")

            if partner.strip().upper() == "NOON":
                print(f"         ⏭️  Skip — Partner NOON")
                continue

            # ── Pre-check con Playwright ──────────────────────────────────
            http_code, final_url = check_url_status(orig_url)
            redirected = final_url not in ("", orig_url)

            if http_code == 200:
                note = f" → {final_url[:55]}" if redirected else ""
                print(f"         🔍 {http_code} OK{note}")
            elif http_code == 404:
                print(f"         ❌ {http_code} NOT FOUND — skip")
                blank = {k: "URL_NOT_FOUND" for k in [
                    "Fetch status","Prodotto ordinabile?","Titolo prodotto (H1)?",
                    "Immagine principale?","Immagine alta risoluzione?","Immagini secondarie?",
                    "Immagine 360°?","Video prodotto?","Bullet points?","Descrizione prodotto?",
                    "Specifiche tecniche?","Rich Content?","Recensioni / Rating?",
                    "Branding Microsoft?","Mobile ottimizzato?","Cross-sell?"]}
                blank.update({"Fetch status": "404 not found", "N. immagini secondarie": 0})
                results.append({"CDS Region": row.get("CDS Region"),
                                 "Country": row.get("Country"),
                                 "Partner Name": row.get("Partner Name"),
                                 "Product Category": row.get("Product Category"),
                                 "Product Title": row.get("Product Title"),
                                 "URL originale": orig_url,
                                 "URL finale": final_url,
                                 "HTTP pre-check": http_code, **blank})
                time.sleep(random.uniform(0.3, 0.8))
                if i % args.checkpoint == 0:
                    print(f"  💾 Checkpoint {i}/{total}")
                    save_excel(pd.DataFrame(results), args.output)
                continue
            elif http_code in (301,302,303,307,308):
                print(f"         ↪️  {http_code} redirect → {final_url[:55]}")
            elif http_code in (403,429,503):
                print(f"         🚫 {http_code} — sito blocca i bot (Playwright tenterà l'analisi)")
            elif http_code == 0:
                print(f"         ⚠️  Irraggiungibile (timeout/DNS)")
            else:
                print(f"         ⚠️  HTTP {http_code}")

            # ── Analisi completa ──────────────────────────────────────────
            target_url = final_url if redirected else orig_url
            analysis = analyze_url(
                target_url,
                str(row.get("Product Title", "")),
                str(row.get("Partner Name", "")),
            )
            icon = "✅" if "ok" in str(analysis["Fetch status"]) else "🚫"
            print(f"         {icon} Analisi: {analysis['Fetch status']}")

            results.append({"CDS Region": row.get("CDS Region"),
                             "Country": row.get("Country"),
                             "Partner Name": row.get("Partner Name"),
                             "Product Category": row.get("Product Category"),
                             "Product Title": row.get("Product Title"),
                             "URL originale": orig_url,
                             "URL finale": final_url if redirected else "",
                             "HTTP pre-check": http_code,
                             **analysis})

            if i % args.checkpoint == 0:
                print(f"  💾 Checkpoint {i}/{total} — salvataggio...")
                save_excel(pd.DataFrame(results), args.output)

    # ── Avvio Playwright ──────────────────────────────────────────────────
    if args.no_playwright:
        print("⚙️  Modalità: cloudscraper + requests\n")
        _run()
    else:
        try:
            from playwright.sync_api import sync_playwright
            mode = "headless" if args.headless else "visibile (consigliato per bypassare anti-bot)"
            print(f"⚙️  Playwright {mode} | canale: {args.browser_channel} | profilo: {args.user_data_dir}\n")
            # Il profilo persistente di Chrome include cookies e sessioni già attive,
            # il che bypassa la maggior parte dei sistemi anti-bot.
            # ⚠️  IMPORTANTE: chiudi Chrome prima di avviare lo script,
            #    altrimenti Playwright non riesce ad aprire il profilo in uso.
            profile_dir = os.path.join(args.user_data_dir, args.chrome_profile)
            print(f"⚠️  Assicurati che Chrome sia CHIUSO prima di procedere.")
            print(f"   Profilo usato: {profile_dir}\n")
            with sync_playwright() as pw:
                _pw_context = pw.chromium.launch_persistent_context(
                    user_data_dir=profile_dir,
                    channel=None if args.browser_channel == "chromium" else args.browser_channel,
                    headless=args.headless,
                    locale="en-US",
                    viewport={"width": 1280, "height": 900},
                    args=["--disable-blink-features=AutomationControlled",
                          "--no-sandbox","--disable-dev-shm-usage",
                          "--disable-infobars","--window-size=1280,900"],
                )
                _pw_context.add_init_script(STEALTH_JS)
                # Blocca media a livello di contesto (una sola volta, evita crash per-pagina)
                def _abort_media(route):
                    try:
                        route.abort()
                    except Exception:
                        pass
                _pw_context.route(MEDIA_BLOCK, _abort_media)
                try:
                    _run()
                except KeyboardInterrupt:
                    print(f"\n⚠️  Interrotto — {len(results)}/{total} completate.")
                    if results:
                        print(f"  💾 Salvataggio risultati parziali...")
                        try:
                            save_excel(pd.DataFrame(results), args.output)
                            print(f"  ✅ Salvato: {args.output}")
                        except Exception as e:
                            print(f"  ❌ Errore salvataggio: {e}")
                    import os as _os
                    _os._exit(0)
                finally:
                    try:
                        _pw_context.close()
                    except Exception:
                        pass
                    _pw_context = None
        except ImportError:
            print("⚠️  Playwright non trovato. Fallback su cloudscraper.\n")
            _run()

    if not results:
        print("\n⚠️  Nessun risultato."); return

    results_df = pd.DataFrame(results)
    print(f"\n💾 Salvataggio finale: {args.output}")
    save_excel(results_df, args.output)

    # ── Riepilogo ─────────────────────────────────────────────────────────
    total_r = len(results_df)
    ok      = results_df["Fetch status"].str.startswith("ok", na=False).sum()
    nf      = (results_df["Fetch status"] == "404 not found").sum()
    blocked = total_r - ok - nf

    print("\n" + "═"*55)
    print("  RIEPILOGO")
    print("═"*55)
    print(f"  ✅ Analizzate OK     : {ok}/{total_r}")
    print(f"  ❌ URL non trovate   : {nf}/{total_r}")
    print(f"  🚫 Bloccate / Errore : {blocked}/{total_r}")

    skip = ["CDS Region","Country","Partner Name","Product Category","Product Title",
            "URL originale","URL finale","HTTP pre-check","Fetch status","N. immagini secondarie"]
    analysis_cols = [c for c in results_df.columns if c not in skip]

    if ok > 0:
        ok_df = results_df[results_df["Fetch status"].str.startswith("ok", na=False)]
        print("\n  % Y per domanda (pagine accessibili):")
        for col in analysis_cols:
            pct = (ok_df[col] == "Y").mean() * 100
            bar = "█" * int(pct/5) + "░" * (20-int(pct/5))
            print(f"  {col[:46]:<46} {pct:5.1f}%  {bar}")

    print(f"\n✅ Output: {args.output}")

if __name__ == "__main__":
    main()