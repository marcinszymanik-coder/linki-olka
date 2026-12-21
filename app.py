import importlib.util
import io
import os
import re
import time

import streamlit as st

st.set_page_config(
    page_title="Automatyczny Olek",
    page_icon="🔍",
    layout="centered",
)


@st.cache_resource
def load_script(module_name: str, filename: str):
    """Ładuje skrypt z myślnikiem w nazwie jako moduł Pythona."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), filename)
    spec = importlib.util.spec_from_file_location(module_name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def extract_flagged_links(status_text: str):
    """Wyciąga listę linków do ręcznego sprawdzenia."""
    flagged = []
    if not status_text:
        return flagged
    for part in status_text.split(" | "):
        if part.startswith("Błędy (") or part.startswith("Do ręcznej weryfikacji ("):
            if ": " in part:
                _, links_str = part.split(": ", 1)
                items = [x.strip() for x in re.split(r",\s*(?=https?://)", links_str) if x.strip()]
                flagged.extend(items)
    return flagged


def simple_issues(row: dict, audyt):
    """Zwraca krótką listę prostych uwag dla użytkownika."""
    issues = []
    code = row.get("Kod_HTTP")

    if code == "" or code is None:
        issues.append("Strona się nie otworzyła.")
    elif code != 200:
        issues.append(f"Strona zwróciła błąd (kod {code}).")

    if row.get("Firma", "Brak przypisania") == "Brak przypisania":
        issues.append("Brak przypisanej firmy.")

    if row.get("Zdjecie_Otwierajace", "BRAK") == "BRAK":
        issues.append("Brak zdjęcia głównego.")

    title = row.get("Meta_Tytul", "BRAK")
    title_len = row.get("Dlugosc_Tytulu", 0)
    if title == "BRAK":
        issues.append("Brak tytułu strony.")
    elif title_len > audyt.TITLE_MAX:
        issues.append(f"Za długi tytuł ({title_len} zn., max {audyt.TITLE_MAX}): **{title}**")

    desc = row.get("Meta_Opis", "BRAK")
    desc_len = row.get("Dlugosc_Opisu", 0)
    if desc == "BRAK":
        issues.append("Brak opisu strony.")
    elif desc_len > audyt.DESC_MAX:
        issues.append(f"Za długi opis ({desc_len} zn., max {audyt.DESC_MAX}): **{desc}**")

    status = str(row.get("Status_Linkow_Zewn", ""))
    flagged_links = extract_flagged_links(status)
    if flagged_links:
        links_md = "\n".join(f"  - `{l}`" for l in flagged_links)
        issues.append(
            "Sprawdź te linki ręcznie (serwer może blokować roboty):\n" + links_md
        )
    elif status.startswith(("Błąd pobierania", "Wyjątek", "Nie znaleziono")):
        issues.append(f"Problem ze sprawdzeniem linków: {status}")

    return issues


# --- Powitanie ---
col_img, col_title = st.columns([1, 3], vertical_alignment="center")
with col_img:
    if os.path.exists("olek.jpg"):
        st.image("olek.jpg", width=140)
    else:
        st.markdown("## 🤖")

with col_title:
    st.title("Cześć, jestem automatycznym Olkiem!")
    st.write("Wklej linki, a ja powiem Ci krótko: co jest **DOBRZE**, a co **ŹLE**.")

st.divider()

# --- Wybór serwisu ---
service_choice = st.radio(
    "Co sprawdzamy?",
    options=[
        "budujemydom.pl (Produkty i Firmy)",
        "https://budownictwob2b.pl",
    ],
    horizontal=True,
)

if service_choice == "budujemydom.pl (Produkty i Firmy)":
    selected_file = "linki-olka.py"
    selected_module_name = "linki_olka"
    output_filename = "raport_budujemydom.xlsx"
else:
    selected_file = "linki-b2b.py"
    selected_module_name = "linki_b2b"
    output_filename = "raport_budownictwob2b.xlsx"

# --- Linki ---
urls_from_text = st.text_area(
    "Wklej linki (jeden w każdej linii):",
    height=150,
    placeholder="https://budujemydom.pl/...\nhttps://budownictwob2b.pl/...",
)

uploaded_file = st.file_uploader("...albo wgraj plik .txt z linkami:", type=["txt"])

if st.button("🚀 SPRAWDŹ LINKI", type="primary", use_container_width=True):
    raw_lines = []
    if uploaded_file is not None:
        raw_lines.extend(uploaded_file.getvalue().decode("utf-8", errors="replace").splitlines())
    if urls_from_text.strip():
        raw_lines.extend(urls_from_text.splitlines())

    urls = list(dict.fromkeys(line.strip() for line in raw_lines if line.strip()))

    if not urls:
        st.warning("Najpierw wklej przynajmniej jeden link albo wgraj plik .txt.")
        st.stop()

    audyt = load_script(selected_module_name, selected_file)
    wb, ws = audyt.build_workbook()

    progress = st.progress(0, text="Sprawdzam...")

    good_urls = []
    bad_items = []

    for i, url in enumerate(urls, 1):
        progress.progress(i / len(urls), text=f"Sprawdzam {i} z {len(urls)}...")
        try:
            row = audyt.analyze_article(url)
        except Exception as e:
            row = {
                "URL": url,
                "Kod_HTTP": "",
                "Firma": "Brak przypisania",
                "Zdjecie_Otwierajace": "BRAK",
                "Meta_Tytul": "BRAK",
                "Dlugosc_Tytulu": 0,
                "Meta_Opis": "BRAK",
                "Dlugosc_Opisu": 0,
                "Status_Linkow_Zewn": f"Wyjątek: {e}",
            }

        audyt.add_row(ws, row)
        issues = simple_issues(row, audyt)

        if not issues:
            good_urls.append(url)
        else:
            bad_items.append((url, issues))

        if i < len(urls):
            time.sleep(audyt.DELAY_BETWEEN_ARTICLES)

    progress.empty()

    # Zapis Excela
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    # --- WYNIK: maksymalnie prosty ---
    st.divider()
    c1, c2 = st.columns(2)
    c1.success(f"### ✅ DOBRZE: {len(good_urls)}")
    c2.error(f"### ❌ ŹLE: {len(bad_items)}")

    st.download_button(
        label="📥 POBIERZ PEŁNY RAPORT EXCEL",
        data=output.getvalue(),
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    if bad_items:
        st.subheader("❌ Co trzeba poprawić lub sprawdzić:")
        for url, issues in bad_items:
            st.error(
                f"**{url}**\n\n" + "\n".join(f"- {issue}" for issue in issues)
            )

    if good_urls:
        st.subheader("✅ Wszystko dobrze:")
        st.success("\n".join(f"- {url}" for url in good_urls))
