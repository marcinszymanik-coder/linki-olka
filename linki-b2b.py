#!/usr/bin/env python3
"""Audyt artykułów serwisu budownictwob2b.pl (firma, zdjęcie, meta, linki zewnętrzne)."""
import argparse
import logging
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from bs4 import Comment as HtmlComment
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

USER_AGENT = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
PAGE_TIMEOUT = 15
LINK_TIMEOUT = 10
LINK_WORKERS = 8
DELAY_BETWEEN_ARTICLES = 0.5   # sekundy
UNCERTAIN_CODES = {401, 403, 429, 999}
TITLE_MAX = 60
DESC_MAX = 160
SAVE_EVERY = 10                # zapis pliku co N artykułów
DEBUG = False

# domeny własne wydawcy (sieć AVT) - nie traktujemy ich jako zewnętrznych
OWN_DOMAINS = {
    'budownictwob2b.pl', 'budujemydom.pl', 'projekty.budujemydom.pl', 'cozaile.pl',
    'zielonyogrodek.pl', 'czasnawnetrze.pl', 'audio.com.pl', 'magazyngitarzysta.pl',
    'magazynperkusista.pl', 'estradaistudio.pl', 'elektronikab2b.pl', 'automatykab2b.pl',
    'elportal.pl', 'ep.com.pl', 'fotopolis.pl', 'ktociewyleczy.pl', 'sklep.avt.pl', 'avt.pl',
}
# linki będące elementem szablonu, a nie treści redakcyjnej
IGNORED_LINK_PARTS = ('facebook.com/sharer', 'google.com/preferences', 'news.google.com',
                      'twitter.com/intent', 'linkedin.com/share', 'api.whatsapp.com')
# teksty boksów w treści, które wycinamy przed analizą linków
NOISE_TEXTS = ('Chcesz częściej widzieć nasze artykuły w Google',)

CONTENT_SELECTORS = [
    {'itemprop': 'articleBody'},
    {'class_': re.compile(r'article(-|_)?(body|content|text)|post(-|_)?content|entry-content', re.I)},
]

# rozpoznawanie nazwy firmy
FIRM_LEGAL_RE = re.compile(
    r'(sp\.\s*z\s*o\.\s*o\.|s\.\s*a\.|sp\.\s*k\.|sp\.\s*j\.|sp\.\s*p\.|s\.\s*c\.|gmbh|ltd|s\.r\.o\.)',
    re.I)
FIRM_SKIP = {'więcej', 'dowiedz się więcej', 'produkty firmy', 'publikacje firmy',
             'filmy przesłane przez firmę', 'filmy ostatnio dodane', '-->', ''}

FIELDNAMES = [
    'URL', 'Kod_HTTP', 'Firma', 'Zdjecie_Otwierajace',
    'Meta_Tytul', 'Dlugosc_Tytulu', 'Meta_Opis', 'Dlugosc_Opisu',
    'Status_Linkow_Zewn', 'Problemy',
]
COLUMN_WIDTHS = {'URL': 50, 'Meta_Tytul': 45, 'Meta_Opis': 60,
                 'Status_Linkow_Zewn': 60, 'Problemy': 70}

RED_FILL = PatternFill('solid', start_color='FFC7CE', end_color='FFC7CE')
RED_FONT = Font(color='9C0006')
YELLOW_FILL = PatternFill('solid', start_color='FFEB9C', end_color='FFEB9C')
YELLOW_FONT = Font(color='9C5700')
HEADER_FONT = Font(bold=True)

log = logging.getLogger('audyt')


def make_session():
    session = requests.Session()
    session.headers.update({'User-Agent': USER_AGENT})
    retry = Retry(total=2, backoff_factor=0.5,
                  status_forcelist=[502, 503, 504],
                  allowed_methods=['GET', 'HEAD'])
    adapter = HTTPAdapter(max_retries=retry, pool_maxsize=LINK_WORKERS * 2)
    session.mount('http://', adapter)
    session.mount('https://', adapter)
    return session


SESSION = make_session()
_link_cache = {}
_cache_lock = threading.Lock()


def check_external_link(url):
    """Zwraca ('OK' | 'NIEPEWNE' | 'BLAD', opis). Wyniki są cache'owane."""
    with _cache_lock:
        if url in _link_cache:
            return _link_cache[url]

    try:
        r = SESSION.head(url, timeout=LINK_TIMEOUT, allow_redirects=True)
        if r.status_code >= 400:
            # część serwerów nie obsługuje HEAD - próbujemy GET
            r = SESSION.get(url, timeout=LINK_TIMEOUT, stream=True,
                            allow_redirects=True)
            r.close()
        code = r.status_code
        if code < 400:
            result = ('OK', str(code))
        elif code in UNCERTAIN_CODES:
            result = ('NIEPEWNE', str(code))
        else:
            result = ('BLAD', str(code))
    except requests.RequestException as e:
        result = ('BLAD', type(e).__name__)

    with _cache_lock:
        _link_cache[url] = result
    return result


def normalize_host(netloc):
    host = netloc.lower().split('@')[-1].split(':')[0]
    return host.removeprefix('www.')


def is_external(href, base_domain=None):
    """Link zewnętrzny = poza domenami wydawcy (OWN_DOMAINS)."""
    host = normalize_host(urlparse(href).netloc)
    if not host:
        return False
    return not any(host == d or host.endswith('.' + d) for d in OWN_DOMAINS)


def find_content_area(soup):
    for sel in CONTENT_SELECTORS:
        el = soup.find(['div', 'section'], **sel)
        if el:
            return el
    art = soup.find('article')
    if art:
        return art
    # ostatnia deska ratunku: kontener z największą liczbą bezpośrednich akapitów
    best, best_n = None, 0
    for div in soup.find_all('div'):
        n = len(div.find_all('p', recursive=False))
        if n > best_n:
            best, best_n = div, n
    return best


def clean_content(content_area):
    """Usuwa z drzewa boksy szablonu (Google, nawigacja, formularze itp.)."""
    for tag in content_area.find_all(['nav', 'aside', 'footer', 'script', 'style', 'form']):
        tag.decompose()
    for txt in NOISE_TEXTS:
        for node in content_area.find_all(string=re.compile(re.escape(txt))):
            if node.parent is None:
                continue
            box = node.find_parent(['div', 'section', 'p'])
            if box:
                box.decompose()
    return content_area


def _visible_strings(iterator):
    """Przepuszcza tylko widoczne teksty (bez komentarzy, skryptów i styli)."""
    for s in iterator:
        if isinstance(s, HtmlComment):
            continue
        if s.parent and s.parent.name in ('script', 'style', 'noscript', 'title'):
            continue
        txt = ' '.join(str(s).split())
        if txt:
            yield txt


def _valid_firm(txt):
    return txt.lower() not in FIRM_SKIP and 2 < len(txt) <= 120


def extract_firm(soup):
    # 1) tekst bezpośrednio PRZED przyciskiem "DOWIEDZ SIĘ WIĘCEJ"
    btn = soup.find(string=re.compile(r'dowiedz\s+się\s+więcej', re.I))
    if btn:
        for txt in _visible_strings(btn.find_all_previous(string=True, limit=6)):
            if _valid_firm(txt):
                return txt
            break  # liczy się tylko najbliższy tekst przed przyciskiem

    # 2) pierwszy tekst PO nagłówku "PRODUKTY FIRMY" (pomijając "więcej")
    head = soup.find(string=re.compile(r'^\s*PRODUKTY\s+FIRMY\s*$', re.I))
    if head:
        for txt in _visible_strings(head.find_all_next(string=True, limit=12)):
            if _valid_firm(txt):
                return txt

    # 3) najczęstszy krótki tekst z formą prawną (nazwa firmy powtarza się przy produktach)
    counts = {}
    for txt in _visible_strings(soup.find_all(string=True)):
        if len(txt) <= 100 and FIRM_LEGAL_RE.search(txt):
            counts[txt] = counts.get(txt, 0) + 1
    if counts:
        return max(counts, key=counts.get)

    return 'Brak przypisania'


def extract_opening_image(soup, content_area):
    og = soup.find('meta', property='og:image')
    if og and og.get('content', '').strip():
        return 'TAK (og:image)'
    if content_area:
        for img in content_area.find_all('img'):
            src = img.get('src') or img.get('data-src') or img.get('data-lazy-src') or ''
            if src and not re.search(r'logo|icon|avatar|pixel|blank', src, re.I):
                return 'TAK'
    return 'BRAK'


def extract_external_links(content_area, page_url):
    links = set()
    for a in content_area.find_all('a', href=True):
        raw = a['href'].strip()
        if not raw or raw.startswith(('#', 'mailto:', 'tel:', 'javascript:')):
            continue
        href = urljoin(page_url, raw)
        if urlparse(href).scheme not in ('http', 'https'):
            continue
        if any(p in href for p in IGNORED_LINK_PARTS):
            continue
        if is_external(href):
            links.add(href)
    return links


def summarize_links(links):
    if not links:
        return 'Brak linków w tekście'
    links = sorted(links)
    with ThreadPoolExecutor(max_workers=LINK_WORKERS) as pool:
        results = list(pool.map(check_external_link, links))

    broken = [f'{l} [{d}]' for l, (s, d) in zip(links, results) if s == 'BLAD']
    uncertain = [f'{l} [{d}]' for l, (s, d) in zip(links, results) if s == 'NIEPEWNE']

    parts = []
    if broken:
        parts.append(f"Błędy ({len(broken)}): {', '.join(broken)}")
    if uncertain:
        parts.append(f"Do ręcznej weryfikacji ({len(uncertain)}): {', '.join(uncertain)}")
    if not parts:
        return f'Działają ({len(links)})'
    ok = len(links) - len(broken) - len(uncertain)
    if ok:
        parts.append(f'OK: {ok}')
    return ' | '.join(parts)


def analyze_article(url):
    result = {
        'URL': url, 'Kod_HTTP': '', 'Firma': 'Brak przypisania',
        'Zdjecie_Otwierajace': 'BRAK', 'Meta_Tytul': 'BRAK', 'Dlugosc_Tytulu': 0,
        'Meta_Opis': 'BRAK', 'Dlugosc_Opisu': 0,
        'Status_Linkow_Zewn': 'Brak linków w tekście',
    }

    try:
        response = SESSION.get(url, timeout=PAGE_TIMEOUT)
        result['Kod_HTTP'] = response.status_code
        response.raise_for_status()
    except requests.RequestException as e:
        result['Status_Linkow_Zewn'] = f'Błąd pobierania strony ({type(e).__name__})'
        return result

    # response.content - BeautifulSoup sam wykryje kodowanie (polskie znaki)
    soup = BeautifulSoup(response.content, 'html.parser')

    # firma musi być wyciągnięta PRZED clean_content (które modyfikuje drzewo)
    result['Firma'] = extract_firm(soup)

    content_area = find_content_area(soup)
    result['Zdjecie_Otwierajace'] = extract_opening_image(soup, content_area)

    title_tag = soup.find('title')
    title = title_tag.get_text(strip=True) if title_tag else ''
    meta_desc = soup.find('meta', attrs={'name': 'description'})
    desc = (meta_desc.get('content') or '').strip() if meta_desc else ''

    result['Meta_Tytul'] = title or 'BRAK'
    result['Dlugosc_Tytulu'] = len(title)
    result['Meta_Opis'] = desc or 'BRAK'
    result['Dlugosc_Opisu'] = len(desc)

    if content_area:
        content_area = clean_content(content_area)
        found = extract_external_links(content_area, url)
        result['Status_Linkow_Zewn'] = summarize_links(found)
    else:
        found = set()
        result['Status_Linkow_Zewn'] = 'Nie znaleziono treści artykułu'

    if DEBUG:
        log.info('  content: <%s class=%s> | firma: %s | zdjęcie: %s | linki: %s',
                 content_area.name if content_area else None,
                 content_area.get('class') if content_area else None,
                 result['Firma'], result['Zdjecie_Otwierajace'], sorted(found))

    return result


def find_problems(row):
    """Zwraca (czerwone, zolte): słowniki {kolumna: powód}."""
    red, yellow = {}, {}

    def add(target, cols, reason):
        for c in cols:
            target[c] = reason

    code = row.get('Kod_HTTP')
    if code == '' or code is None:
        add(red, ['Kod_HTTP'], 'Nie udało się pobrać strony (brak odpowiedzi serwera)')
    elif code != 200:
        add(red, ['Kod_HTTP'], f'Kod HTTP {code} zamiast 200')

    if row.get('Firma', 'Brak przypisania') == 'Brak przypisania':
        add(red, ['Firma'], 'Brak przypisania firmy do artykułu')

    if row.get('Zdjecie_Otwierajace', 'BRAK') == 'BRAK':
        add(red, ['Zdjecie_Otwierajace'],
            'Brak zdjęcia otwierającego (og:image / obraz w treści)')

    if row.get('Meta_Tytul', 'BRAK') == 'BRAK':
        add(red, ['Meta_Tytul', 'Dlugosc_Tytulu'], 'Brak meta tytułu')
    elif row.get('Dlugosc_Tytulu', 0) > TITLE_MAX:
        add(red, ['Meta_Tytul', 'Dlugosc_Tytulu'],
            f"Tytuł za długi: {row['Dlugosc_Tytulu']} zn. (max {TITLE_MAX})")

    if row.get('Meta_Opis', 'BRAK') == 'BRAK':
        add(red, ['Meta_Opis', 'Dlugosc_Opisu'], 'Brak meta opisu')
    elif row.get('Dlugosc_Opisu', 0) > DESC_MAX:
        add(red, ['Meta_Opis', 'Dlugosc_Opisu'],
            f"Opis za długi: {row['Dlugosc_Opisu']} zn. (max {DESC_MAX})")

    status = str(row.get('Status_Linkow_Zewn', ''))
    if status.startswith('Błąd pobierania'):
        add(red, ['Status_Linkow_Zewn'], 'Błąd pobierania strony: ' + status)
    elif status.startswith('Wyjątek'):
        add(red, ['Status_Linkow_Zewn'], 'Wyjątek podczas analizy: ' + status)
    elif status.startswith('Nie znaleziono'):
        add(red, ['Status_Linkow_Zewn'],
            'Nie znaleziono treści artykułu (nie sprawdzono linków)')
    elif 'Błędy (' in status:
        add(red, ['Status_Linkow_Zewn'],
            'Niedziałające linki zewnętrzne (lista w komórce)')
    elif 'Do ręcznej weryfikacji' in status:
        add(yellow, ['Status_Linkow_Zewn'],
            'Linki zwróciły 401/403/429/999 - sprawdź ręcznie w przeglądarce')

    return red, yellow


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = 'Raport'
    ws.append(FIELDNAMES)
    for cell in ws[1]:
        cell.font = HEADER_FONT
    ws.freeze_panes = 'A2'
    last_col = ws.cell(row=1, column=len(FIELDNAMES)).column_letter
    ws.auto_filter.ref = f'A1:{last_col}1'
    for idx, name in enumerate(FIELDNAMES, 1):
        letter = ws.cell(row=1, column=idx).column_letter
        ws.column_dimensions[letter].width = COLUMN_WIDTHS.get(name, 18)
    return wb, ws


def add_row(ws, row):
    red, yellow = find_problems(row)

    values = [row.get(k, 'BRAK') for k in FIELDNAMES if k != 'Problemy']
    reasons = list(dict.fromkeys(list(red.values()) + list(yellow.values())))
    values.append('; '.join(reasons) if reasons else 'OK')
    ws.append(values)

    r = ws.max_row
    for idx, name in enumerate(FIELDNAMES, 1):
        cell = ws.cell(row=r, column=idx)
        cell.alignment = Alignment(vertical='top', wrap_text=True)
        if name in red:
            cell.fill, cell.font = RED_FILL, RED_FONT
            cell.comment = Comment(red[name], 'Audyt')
        elif name in yellow:
            cell.fill, cell.font = YELLOW_FILL, YELLOW_FONT
            cell.comment = Comment(yellow[name], 'Audyt')

    # kolumna Problemy: kolor wg najpoważniejszego problemu
    pc = ws.cell(row=r, column=len(FIELDNAMES))
    if red:
        pc.fill, pc.font = RED_FILL, RED_FONT
    elif yellow:
        pc.fill, pc.font = YELLOW_FILL, YELLOW_FONT


def main():
    global DEBUG
    parser = argparse.ArgumentParser(
        description='Audyt artykułów budownictwob2b.pl (firma, zdjęcie, meta, linki).')
    parser.add_argument('-i', '--input', default='linki.txt')
    parser.add_argument('-o', '--output', default='raport.xlsx')
    parser.add_argument('--debug', action='store_true',
                        help='wypisz wykryty kontener treści, firmę i linki dla każdego URL')
    args = parser.parse_args()
    DEBUG = args.debug

    logging.basicConfig(level=logging.INFO, format='%(asctime)s %(levelname)s %(message)s')

    try:
        with open(args.input, 'r', encoding='utf-8') as f:
            urls = [line.strip() for line in f if line.strip()]
    except FileNotFoundError:
        log.error("Nie znaleziono pliku '%s'.", args.input)
        return

    # usunięcie duplikatów z zachowaniem kolejności
    urls = list(dict.fromkeys(urls))
    log.info('Rozpoczynam analizę %d linków...', len(urls))

    wb, ws = build_workbook()

    try:
        for i, url in enumerate(urls, 1):
            log.info('Sprawdzam [%d/%d]: %s', i, len(urls), url)
            try:
                row = analyze_article(url)
            except Exception as e:  # jeden wadliwy URL nie przerywa raportu
                log.exception('Wyjątek przy %s', url)
                row = {'URL': url, 'Status_Linkow_Zewn': f'Wyjątek: {e}'}
            add_row(ws, row)

            if i % SAVE_EVERY == 0:
                wb.save(args.output)
            time.sleep(DELAY_BETWEEN_ARTICLES)
    except KeyboardInterrupt:
        log.warning('Przerwano - zapisuję dotychczasowe wyniki.')
    finally:
        try:
            wb.save(args.output)
        except PermissionError:
            log.error("Nie można zapisać '%s' - zamknij plik w Excelu i uruchom ponownie.",
                      args.output)
            return

    log.info("Gotowe! Zapisano wyniki do pliku '%s'.", args.output)


if __name__ == '__main__':
    main()
