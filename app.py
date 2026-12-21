import importlib.util
import io
import os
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

    # Czyszczenie i usunięcie duplikatów z zachowaniem kolejności
    urls = list(dict.fromkeys(line.strip() for line in raw_lines if line.strip()))

    if not urls:
        st.warning("Najpierw wklej przynajmniej jeden link albo wgraj plik `.txt`.")
        st.stop()

    audyt = load_script(selected_module_name, selected_file)
    wb, ws = audyt.build_workbook()

    progress_bar = st.progress(0, text="Rozpoczynam analizę...")
    status_text = st.empty()

    preview_rows = []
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
            ocena = "❌ Błędy"
        elif yellow:
            yellow_count += 1
            ocena = "⚠️ Do weryfikacji"
        else:
            ok_count += 1
            ocena = "✅ OK"

        reasons = list(dict.fromkeys(list(red.values()) + list(yellow.values())))
        preview_rows.append(
            {
                "Status": ocena,
                "URL": row.get("URL", url),
                "Kod_HTTP": row.get("Kod_HTTP", ""),
                "Firma": row.get("Firma", "Brak przypisania"),
                "Zdjecie_Otwierajace": row.get("Zdjecie_Otwierajace", "BRAK"),
                "Dlugosc_Tytulu": row.get("Dlugosc_Tytulu", 0),
                "Dlugosc_Opisu": row.get("Dlugosc_Opisu", 0),
                "Status_Linkow_Zewn": row.get("Status_Linkow_Zewn", ""),
                "Problemy": "; ".join(reasons) if reasons else "OK",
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
    m1.metric("✅ OK", ok_count)
    m2.metric("⚠️ Do ręcznej weryfikacji", yellow_count)
    m3.metric("❌ Błędy", red_count)

    st.download_button(
        label=f"📥 Pobierz raport Excel ({output_filename})",
        data=output.getvalue(),
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.subheader("Podgląd wyników")
    df = pd.DataFrame(preview_rows)
    st.dataframe(df, use_container_width=True, hide_index=True)
