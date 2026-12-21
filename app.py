import importlib.util
import io
import os
import re
import time

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Automatyczny Olek – Audyt Linków",
    page_icon="🔍",
    layout="wide",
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
    """Wyciąga listę linków oznaczonych jako Błędy lub Do ręcznej weryfikacji."""
    flagged = []
    if not status_text:
        return flagged
    for part in status_text.split(" | "):
        if part.startswith("Błędy (") or part.startswith("Do ręcznej weryfikacji ("):
            if ": " in part:
                _, links_str = part.split(": ", 1)
                # Rozdzielanie wpisów typu: https://... [404], https://... [403]
                items = [x.strip() for x in re.split(r",\s*(?=https?://)", links_str) if x.strip()]
                flagged.extend(items)
    return flagged


def build_article_notes(row: dict, audyt):
    """Tworzy listę opisowych uwag dla pojedynczego artykułu."""
    notes = []
    code = row.get("Kod_HTTP")

    if code == "" or code is None:
        notes.append("Nie udało się pobrać strony (brak odpowiedzi serwera).")
    elif code != 200:
        notes.append(f"Strona zwróciła nietypowy kod HTTP: **{code}** (zamiast 200).")

    if row.get("Firma", "Brak przypisania") == "Brak przypisania":
        notes.append("Artykuł **nie ma przypisanej firmy**.")

    if row.get("Zdjecie_Otwierajace", "BRAK") == "BRAK":
        notes.append("Brakuje **zdjęcia otwierającego** (`og:image` / obraz w treści).")

    # Meta tytuł
    title = row.get("Meta_Tytul", "BRAK")
    title_len = row.get("Dlugosc_Tytulu", 0)
    if title == "BRAK":
        notes.append("Brakuje **meta tytułu**.")
    elif title_len > audyt.TITLE_MAX:
        notes.append(
            f"Zwróć uwagę na **zbyt długi tytuł** ({title_len} zn., zalecane max {audyt.TITLE_MAX}):\n"
            f"> {title}"
        )

    # Meta opis
    desc = row.get("Meta_Opis", "BRAK")
    desc_len = row.get("Dlugosc_Opisu", 0)
    if desc == "BRAK":
        notes.append("Brakuje **meta opisu**.")
    elif desc_len > audyt.DESC_MAX:
        notes.append(
            f"Zwróć uwagę na **zbyt długi meta opis** ({desc_len} zn., zalecane max {audyt.DESC_MAX}):\n"
            f"> {desc}"
        )

    # Linki zewnętrzne
    status = str(row.get("Status_Linkow_Zewn", ""))
    flagged_links = extract_flagged_links(status)
    if status.startswith("Błąd pobierania") or status.startswith("Wyjątek") or status.startswith("Nie znaleziono"):
        notes.append(f"Problem z analizą linków zewnętrznych: *{status}*.")
    elif flagged_links:
        link_lines = "\n".join(f"- `{item}`" for item in flagged_links)
        notes.append(
            "Sprawdź ręcznie poniższe linki — to, że zostały oznaczone, **nie musi oznaczać, "
            "że nie działają** (serwer może po prostu odrzucać zapytania od robotów):\n"
            f"{link_lines}"
        )

    return notes


# --- Nagłówek i powitanie ---
col_img, col_title = st.columns([1, 4], vertical_alignment="center")
with col_img:
    if os.path.exists("olek.png"):
        st.image("olek.png", width=160)
    else:
        st.markdown("## 🤖🔍")

with col_title:
    st.title("Cześć, jestem automatycznym Olkiem!")
    st.subheader("Sprawdzę Twoje linki, meta dane, zdjęcia otwierające i przypisanie firmy.")

st.divider()

# --- Wybór serwisu ---
service_choice = st.radio(
    "Wybierz serwis, który mam sprawdzić:",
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

# --- Wprowadzanie linków ---
tab_paste, tab_file = st.tabs(["Wklej listę linków", "Wgraj plik .txt"])

urls_from_text = ""
uploaded_file = None

with tab_paste:
    urls_from_text = st.text_area(
        "Wklej adresy URL (jeden w każdej linii):",
        height=200,
        placeholder="https://budujemydom.pl/...\nhttps://budownictwob2b.pl/...",
    )

with tab_file:
    uploaded_file = st.file_uploader(
        "Wybierz plik tekstowy z linkami (jeden URL na linię):",
        type=["txt"],
    )

if st.button("🚀 Rozpocznij sprawdzanie", type="primary"):
    raw_lines = []
    if uploaded_file is not None:
        content = uploaded_file.getvalue().decode("utf-8", errors="replace")
        raw_lines.extend(content.splitlines())
    if urls_from_text.strip():
        raw_lines.extend(urls_from_text.splitlines())

    urls = list(dict.fromkeys(line.strip() for line in raw_lines if line.strip()))

    if not urls:
        st.warning("Najpierw wklej przynajmniej jeden link albo wgraj plik `.txt`.")
        st.stop()

    audyt = load_script(selected_module_name, selected_file)
    wb, ws = audyt.build_workbook()

    progress_bar = st.progress(0, text="Rozpoczynam analizę...")
    status_text = st.empty()

    compact_rows = []
    issue_reports = []
    all_flagged_links = []
    red_count = 0
    yellow_count = 0
    ok_count = 0

    for i, url in enumerate(urls, 1):
        status_text.text(f"Sprawdzam [{i}/{len(urls)}]: {url}")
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
        red, yellow = audyt.find_problems(row)

        if red:
            red_count += 1
            ocena = "❌ Uwagi"
        elif yellow:
            yellow_count += 1
            ocena = "⚠️ Do weryfikacji"
        else:
            ok_count += 1
            ocena = "✅ OK"

        notes = build_article_notes(row, audyt)
        if notes:
            issue_reports.append((ocena, row.get("URL", url), notes))

        flagged = extract_flagged_links(str(row.get("Status_Linkow_Zewn", "")))
        for fl in flagged:
            if fl not in all_flagged_links:
                all_flagged_links.append(fl)

        compact_rows.append(
            {
                "Status": ocena,
                "URL": row.get("URL", url),
                "Kod": row.get("Kod_HTTP", ""),
                "Firma": row.get("Firma", "Brak przypisania"),
                "Zdjęcie": row.get("Zdjecie_Otwierajace", "BRAK"),
                "Tytuł (zn.)": row.get("Dlugosc_Tytulu", 0),
                "Opis (zn.)": row.get("Dlugosc_Opisu", 0),
            }
        )

        progress_bar.progress(i / len(urls), text=f"Sprawdzono {i} z {len(urls)} linków")
        if i < len(urls):
            time.sleep(audyt.DELAY_BETWEEN_ARTICLES)

    status_text.empty()
    progress_bar.empty()

    # Zapis pliku Excel do pamięci
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    st.success(f"Gotowe! Sprawdziłem {len(urls)} linków.")

    m1, m2, m3 = st.columns(3)
    m1.metric("✅ Bez uwag", ok_count)
    m2.metric("⚠️ Do ręcznej weryfikacji", yellow_count)
    m3.metric("❌ Z uwagami", red_count)

    st.download_button(
        label=f"📥 Pobierz pełny raport Excel ({output_filename})",
        data=output.getvalue(),
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    # --- Podsumowanie opisowe ---
    st.subheader("Podsumowanie opisowe")

    if not issue_reports:
        st.info("Świetna robota! Nie znalazłem żadnych problemów w sprawdzonych artykułach.")
    else:
        for ocena, art_url, notes in issue_reports:
            with st.expander(f"{ocena} — {art_url}", expanded=True):
                st.markdown(f"**Artykuł:** [{art_url}]({art_url})")
                for note in notes:
                    st.markdown(f"• {note}")

    if all_flagged_links:
        st.warning(
            "**Zbiorczy wykaz linków do ręcznego sprawdzenia:**\n\n"
            "Poniższe adresy zwróciły błąd lub blokadę dostępu. Nie musi to oznaczać, "
            "że strona nie działa — niektóre serwery odrzucają automatyczne zapytania robotów:\n\n"
            + "\n".join(f"- `{item}`" for item in all_flagged_links)
        )

    # --- Kompaktowa tabela dopasowana do okna ---
    with st.expander("Pokaż skróconą tabelę zbiorczą", expanded=False):
        df = pd.DataFrame(compact_rows)
        st.dataframe(
            df,
            use_container_width=True,
            hide_index=True,
            column_config={
                "URL": st.column_config.LinkColumn("Artykuł", width="medium"),
                "Status": st.column_config.TextColumn("Status", width="small"),
                "Kod": st.column_config.TextColumn("HTTP", width="small"),
                "Tytuł (zn.)": st.column_config.NumberColumn("Tytuł (zn.)", width="small"),
                "Opis (zn.)": st.column_config.NumberColumn("Opis (zn.)", width="small"),
            },
        )
