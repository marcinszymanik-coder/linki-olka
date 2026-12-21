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

# Tolerancja dla długości meta danych (powyżej limitu z oryginalnych skryptów)
TITLE_TOLERANCE = 10  # np. limit 60 + 10 = do 70 zn. to drobna uwaga, powyżej to błąd
DESC_TOLERANCE = 20   # np. limit 160 + 20 = do 180 zn. to drobna uwaga, powyżej to błąd


@st.cache_resource
def load_script(module_name: str, filename: str):
    """Ładuje skrypt z myślnikiem w nazwie jako moduł Pythona."""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), filename)
    spec = importlib.util.spec_from_file_location(module_name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def extract_flagged_links(status_text: str):
    """Wyciąga listę (url, status_label) dla linków oznaczonych jako Błędy lub Do ręcznej weryfikacji."""
    flagged = []
    if not status_text:
        return flagged
    for part in status_text.split(" | "):
        if part.startswith("Błędy (") or part.startswith("Do ręcznej weryfikacji ("):
            if ": " in part:
                _, links_str = part.split(": ", 1)
                items = [x.strip() for x in re.split(r",\s*(?=https?://)", links_str) if x.strip()]
                for item in items:
                    m = re.match(r"^(https?://\S+)\s*(\[.*\])?$", item)
                    if m:
                        flagged.append((m.group(1), m.group(2) or ""))
                    else:
                        flagged.append((item, ""))
    return flagged


def format_meta_block(row: dict) -> str:
    """Zwraca czytelny blok z meta tytułem i meta opisem do sprawdzenia."""
    title = row.get("Meta_Tytul", "BRAK")
    title_len = row.get("Dlugosc_Tytulu", 0)
    desc = row.get("Meta_Opis", "BRAK")
    desc_len = row.get("Dlugosc_Opisu", 0)
    return (
        f"**Meta tytuł ({title_len} zn.):** {title}\n\n"
        f"**Meta opis ({desc_len} zn.):** {desc}"
    )


def classify_article(row: dict, audyt):
    """Rozdziela uwagi na krytyczne (ŹLE) oraz drobne (UWAGA)."""
    errors = []
    warnings = []
    code = row.get("Kod_HTTP")

    if code == "" or code is None:
        errors.append("Strona się nie otworzyła.")
    elif code != 200:
        errors.append(f"Strona zwróciła błąd (kod {code}).")

    if row.get("Firma", "Brak przypisania") == "Brak przypisania":
        errors.append("Brak przypisanej firmy.")

    if row.get("Zdjecie_Otwierajace", "BRAK") == "BRAK":
        errors.append("Brak zdjęcia głównego.")

    # Meta tytuł z tolerancją
    title = row.get("Meta_Tytul", "BRAK")
    title_len = row.get("Dlugosc_Tytulu", 0)
    if title == "BRAK":
        errors.append("Brak meta tytułu.")
    elif title_len > audyt.TITLE_MAX + TITLE_TOLERANCE:
        errors.append(
            f"Zdecydowanie za długi meta tytuł ({title_len} zn., zalecane max {audyt.TITLE_MAX})."
        )
    elif title_len > audyt.TITLE_MAX:
        warnings.append(
            f"Odrobinkę za długi meta tytuł ({title_len} zn., zalecane max {audyt.TITLE_MAX})."
        )

    # Meta opis z tolerancją
    desc = row.get("Meta_Opis", "BRAK")
    desc_len = row.get("Dlugosc_Opisu", 0)
    if desc == "BRAK":
        errors.append("Brak meta opisu.")
    elif desc_len > audyt.DESC_MAX + DESC_TOLERANCE:
        errors.append(
            f"Zdecydowanie za długi meta opis ({desc_len} zn., zalecane max {audyt.DESC_MAX})."
        )
    elif desc_len > audyt.DESC_MAX:
        warnings.append(
            f"Odrobinkę za długi meta opis ({desc_len} zn., zalecane max {audyt.DESC_MAX})."
        )

    # Linki zewnętrzne (klikalne)
    status = str(row.get("Status_Linkow_Zewn", ""))
    flagged_links = extract_flagged_links(status)
    if flagged_links:
        link_lines = []
        for link_url, code_info in flagged_links:
            if link_url.startswith("http"):
                label = f" {code_info}" if code_info else ""
                link_lines.append(f"  - [{link_url}]({link_url}){label}")
            else:
                link_lines.append(f"  - {link_url} {code_info}".strip())
        errors.append(
            "Sprawdź te linki ręcznie (nie musi to znaczyć, że nie działają — serwer może odrzucać roboty):\n"
            + "\n".join(link_lines)
        )
    elif status.startswith(("Błąd pobierania", "Wyjątek", "Nie znaleziono")):
        errors.append(f"Problem ze sprawdzeniem linków: {status}")

    return errors, warnings


# --- Powitanie ---
col_img, col_title = st.columns([1, 3], vertical_alignment="center")
with col_img:
    if os.path.exists("olek.jpg"):
        st.image("olek.jpg", width=140)
    else:
        st.markdown("## 🤖")

with col_title:
    st.title("Cześć, jestem automatycznym Olkiem!")
    st.write("Wklej linki, a ja powiem Ci krótko: co jest **DOBRZE**, co to **DROBNA UWAGA**, a co **ŹLE**.")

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

    good_items = []
    warn_items = []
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
        errors, warnings = classify_article(row, audyt)

        if errors:
            bad_items.append((url, row, errors, warnings))
        elif warnings:
            warn_items.append((url, row, warnings))
        else:
            good_items.append((url, row))

        if i < len(urls):
            time.sleep(audyt.DELAY_BETWEEN_ARTICLES)

    progress.empty()

    # Zapis Excela
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    # --- WYNIK: 3 proste poziomy ---
    st.divider()
    c1, c2, c3 = st.columns(3)
    c1.success(f"### ✅ DOBRZE: {len(good_items)}")
    c2.warning(f"### ⚠️ UWAGA: {len(warn_items)}")
    c3.error(f"### ❌ ŹLE: {len(bad_items)}")

    st.download_button(
        label="📥 POBIERZ PEŁNY RAPORT EXCEL",
        data=output.getvalue(),
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    if bad_items:
        st.subheader("❌ ŹLE — trzeba poprawić lub sprawdzić:")
        for url, row, errors, warnings in bad_items:
            all_notes = errors + [f"*(drobna uwaga)* {w}" for w in warnings]
            st.error(
                f"🔗 [{url}]({url})\n\n"
                + "\n".join(f"- {note}" for note in all_notes)
                + "\n\n---\n"
                + format_meta_block(row)
            )

    if warn_items:
        st.subheader("⚠️ DROBNE UWAGI — prawie idealnie:")
        for url, row, warnings in warn_items:
            st.warning(
                f"🔗 [{url}]({url})\n\n"
                + "\n".join(f"- {w}" for w in warnings)
                + "\n\n---\n"
                + format_meta_block(row)
            )

    if good_items:
        st.subheader("✅ DOBRZE:")
        for url, row in good_items:
            st.success(
                f"🔗 [{url}]({url})\n\n"
                + format_meta_block(row)
            )
