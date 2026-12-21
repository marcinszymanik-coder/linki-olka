#!/usr/bin/env python3
import argparse
import logging
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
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

# linki w tych elementach są pomijane (nawigacja, stopka itp.)
SKIP_PARENT_TAGS = ['nav', 'header', 'footer', 'aside', 'form']
# fragmenty adresów, które nie są linkami do sprawdzenia
SKIP_HREF_PARTS = ('facebook.com/sharer', 'twitter.com/intent', 'x.com/intent',
                   'linkedin.com/share', 'linkedin.com/sharing',
                   'pinterest.com/pin/create', 'wa.me/',
                   'api.whatsapp.com/send')
DEBUG = False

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


def is_external(href, base_domain):
    host = normalize_host(urlparse(href).netloc)
    return bool(host) and host != base_domain and not host.endswith('.' + base_domain)


def find_content_area(soup):
    # od najwęższego do najszerszego kontenera
    return (soup.find('div', itemprop='articleBody')
            or soup.find('article')
            or soup.find('div', class_='item-page')
            or soup.find('main')
            or soup.body)


def extract_firm(soup):
    firm_div = soup.find('div', class_=lambda c: c and 'firm__name' in c.split())
    if not firm_div:
        return 'Brak przypisania'
    subtitle = firm_div.find('span', class_=lambda c: c and 'firm__subtitle' in c.split())
    if subtitle:
        subtitle.extract()
    return firm_div.get_text(' ', strip=True) or 'Brak przypisania'


def extract_opening_image(soup, content_area):
    og = soup.find('meta', property='og:image')
    if og and og.get('content', '').strip():
        return 'TAK (og:image)'
    if content_area:
        img = content_area.find('img')
        if img and (img.get('src') or img.get('data-src') or img.get('data-lazy-src')):
            return 'TAK'
    return 'BRAK'


def extract_external_links(container, page_url):
    """Zbiera linki zewnętrzne ze WSZYSTKICH <a href> w kontenerze
    (p, li, div, h2, span...), z pominięciem nawigacji/stopki/formularzy."""
    base_domain = normalize_host(urlparse(page_url).netloc)
    links = set()
    for a in container.find_all('a', href=True):
        raw = a['href'].strip()
        if not raw or raw.startswith('#'):
            continue
        if a.find_parent(SKIP_PARENT_TAGS):
            if DEBUG:
                log.info('  [pominięto: nawigacja] %s', raw)
            continue
        href = urljoin(page_url, raw)
        if urlparse(href).scheme not in ('http', 'https'):
            continue
        if any(part in href.lower() for part in SKIP_HREF_PARTS):
            continue
        ext = is_external(href, base_domain)
        if DEBUG:
            log.info('  [%s] %s | tekst: %s', 'ZEWN' if ext else 'wewn', href,
                     a.get_text(' ', strip=True)[:50])
        if ext:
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
        links = extract_external_links(content_area, url)
        if not links and soup.body is not None and content_area is not soup.body:
            # fallback: cały <body> (nav/header/footer i tak są odfiltrowane)
            links = extract_external_links(soup.body, url)
        result['Status_Linkow_Zewn'] = summarize_links(links)
    else:
        result['Status_Linkow_Zewn'] = 'Nie znaleziono treści artykułu'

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
    parser = argparse.ArgumentParser(description='Audyt artykułów (firma, zdjęcie, meta, linki).')
    parser.add_argument('-i', '--input', default='linki.txt')
    parser.add_argument('-o', '--output', default='raport.xlsx')
    parser.add_argument('--debug', action='store_true',
                        help='wypisuje wszystkie linki znalezione w treści')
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
