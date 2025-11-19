import streamlit as st
import pandas as pd
import os
from io import BytesIO
from datetime import date, datetime

st.set_page_config(page_title="Budget-Tracker", page_icon="💰", layout="wide")

CSV_FILE = "data.csv"
BASE_COLUMNS = ["ID", "Datum", "Typ", "Kategorie", "Betrag", "Beschreibung"]

# ---------- Hilfsfunktionen ----------
def init_csv():
    """Lege eine leere CSV an, falls nicht vorhanden."""
    if not os.path.exists(CSV_FILE):
        df_init = pd.DataFrame(columns=BASE_COLUMNS)
        df_init.to_csv(CSV_FILE, index=False)

def load_df():
    """CSV einlesen, Spalten sicherstellen, Datum parsen, ID reparieren."""
    df = pd.read_csv(CSV_FILE)
    # Fehlende Spalten ergänzen
    for col in BASE_COLUMNS:
        if col not in df.columns:
            df[col] = None
    # Datum in datetime umwandeln
    if df["Datum"].notna().any():
        df["Datum"] = pd.to_datetime(df["Datum"], errors="coerce").dt.date
    else:
        df["Datum"] = pd.NaT
    # Betrag numerisch
    df["Betrag"] = pd.to_numeric(df["Betrag"], errors="coerce").fillna(0.0)
    # IDs reparieren/setzen
    if df["ID"].isna().any() or df["ID"].duplicated().any():
        df = df.sort_values(by="Datum", ascending=True, na_position="last").reset_index(drop=True)
        df["ID"] = range(1, len(df) + 1)
    df = df[BASE_COLUMNS]
    return df

def save_df(df: pd.DataFrame):
    df.to_csv(CSV_FILE, index=False)

def next_id(df: pd.DataFrame) -> int:
    return (df["ID"].max() or 0) + 1 if not df.empty else 1

def to_excel_bytes(df: pd.DataFrame) -> bytes:
    """Excel als Bytes zurückgeben (mit Fallback-Hinweis)."""
    output = BytesIO()
    try:
        # versucht openpyxl/xlsxwriter zu nutzen – wenn nicht installiert, fängt der except ab
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Transaktionen")
        return output.getvalue()
    except Exception as e:
        st.warning(f"Excel-Export: {e}. CSV-Export funktioniert immer.")
        return b""

# ---------- Start ----------
init_csv()
df = load_df()

st.title("💰 Budget-Tracker")

# ---------- Formular: Neuer Eintrag ----------
st.subheader("➕ Neuer Eintrag")
with st.form("eintrag_formular"):
    c1, c2, c3 = st.columns([1, 1, 2])
    with c1:
        datum = st.date_input("Datum", value=date.today())
        typ = st.selectbox("Typ", ["Einnahme", "Ausgabe"])
    with c2:
        betrag = st.number_input("Betrag (€)", min_value=0.0, step=0.01, format="%.2f")
        kategorie = st.text_input("Kategorie", placeholder="z. B. Gehalt, Lebensmittel")
    with c3:
        beschreibung = st.text_input("Beschreibung", placeholder="optional")

    submitted = st.form_submit_button("Hinzufügen")
    if submitted:
        if not datum or not kategorie or betrag is None:
            st.error("Bitte Datum, Kategorie und Betrag ausfüllen.")
        else:
            new_row = {
                "ID": next_id(df),
                "Datum": datum,
                "Typ": typ,
                "Kategorie": kategorie.strip(),
                "Betrag": float(betrag),
                "Beschreibung": beschreibung.strip(),
            }
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
            save_df(df)
            st.success("✅ Eintrag gespeichert!")

# ---------- Filter ----------
st.subheader("🔎 Filter")
fc1, fc2, fc3, fc4 = st.columns([1.3, 1.2, 1.5, 1.0])

min_date = df["Datum"].dropna().min() if not df.empty else date.today()
max_date = df["Datum"].dropna().max() if not df.empty else date.today()
default_start = min_date or date.today()
default_end = max_date or date.today()

with fc1:
    date_range = st.date_input("Zeitraum", value=(default_start, default_end))
with fc2:
    type_filter = st.multiselect("Typ", ["Einnahme", "Ausgabe"], default=["Einnahme", "Ausgabe"])
with fc3:
    categories = sorted([c for c in df["Kategorie"].dropna().unique().tolist()])
    cat_filter = st.multiselect("Kategorie", categories, default=categories)
with fc4:
    st.write("")  # spacing
    reset = st.button("Filter zurücksetzen")

if reset:
    st.experimental_rerun()

df_filtered = df.copy()
if isinstance(date_range, tuple) and len(date_range) == 2:
    start, end = date_range
    if start and end:
        df_filtered = df_filtered[df_filtered["Datum"].between(start, end)]

if type_filter:
    df_filtered = df_filtered[df_filtered["Typ"].isin(type_filter)]
if cat_filter:
    df_filtered = df_filtered[df_filtered["Kategorie"].isin(cat_filter)]

# ---------- KPIs ----------
st.subheader("📊 Budgetübersicht")
einnahmen = df_filtered[df_filtered["Typ"] == "Einnahme"]["Betrag"].sum()
ausgaben = df_filtered[df_filtered["Typ"] == "Ausgabe"]["Betrag"].sum()
saldo = einnahmen - ausgaben

k1, k2, k3 = st.columns(3)
k1.metric("Einnahmen", f"{einnahmen:,.2f} €".replace(",", " "))
k2.metric("Ausgaben", f"{ausgaben:,.2f} €".replace(",", " "))
k3.metric("Saldo", f"{saldo:,.2f} €".replace(",", " "))

# ---------- Diagramm: Ausgaben nach Kategorie ----------
st.subheader("📈 Ausgaben nach Kategorie")
ausgaben_by_cat = (
    df_filtered[df_filtered["Typ"] == "Ausgabe"]
    .groupby("Kategorie", dropna=True)["Betrag"]
    .sum()
    .sort_values(ascending=True)
)
if ausgaben_by_cat.empty:
    st.info("Noch keine Ausgaben im gewählten Zeitraum/Kriterien.")
else:
    st.bar_chart(ausgaben_by_cat)

# ---------- Monatliche Auswertungen ----------
st.subheader("📆 Monatliche Auswertungen")
df_month = df_filtered.copy()
if not df_month.empty:
    # in Perioden (YYYY-MM) aggregieren
    df_month["Monat"] = pd.to_datetime(df_month["Datum"]).dt.to_period("M").astype(str)
    monthly = df_month.pivot_table(
        index="Monat",
        columns="Typ",
        values="Betrag",
        aggfunc="sum",
        fill_value=0.0,
    ).reset_index()
    monthly["Saldo"] = monthly.get("Einnahme", 0.0) - monthly.get("Ausgabe", 0.0)
    st.dataframe(monthly.sort_values("Monat", ascending=False), use_container_width=True)
    # kleine Kennzahlen
    cma, cmb, cmc = st.columns(3)
    cma.metric("Ø/Monat Einnahmen", f"{monthly.get('Einnahme', 0.0).mean():,.2f} €".replace(",", " "))
    cmb.metric("Ø/Monat Ausgaben", f"{monthly.get('Ausgabe', 0.0).mean():,.2f} €".replace(",", " "))
    cmc.metric("Ø/Monat Saldo", f"{monthly['Saldo'].mean():,.2f} €".replace(",", " "))

# ---------- Tabelle & Löschen ----------
st.subheader("📋 Alle Transaktionen (gefiltert)")
df_view = df_filtered.sort_values(by=["Datum", "ID"], ascending=[False, False]).reset_index(drop=True)

# Auswahl zum Löschen
if not df_view.empty:
    c_del1, c_del2 = st.columns([3, 1])
    with c_del1:
        st.caption("Tipp: Nach ID filtern/merken und unten löschen.")
    with c_del2:
        del_id = st.number_input("ID löschen", min_value=1, step=1)
        if st.button("Eintrag löschen"):
            if del_id in df["ID"].values:
                df = df[df["ID"] != del_id].copy()
                save_df(df)
                st.success(f"🗑️ Eintrag mit ID {int(del_id)} gelöscht.")
                st.experimental_rerun()
            else:
                st.warning("Diese ID existiert nicht.")

st.dataframe(df_view, use_container_width=True)

# ---------- Export ----------
st.subheader("📤 Export")
exp_c1, exp_c2 = st.columns(2)

csv_bytes = df_view.to_csv(index=False).encode("utf-8")
with exp_c1:
    st.download_button(
        "CSV herunterladen",
        data=csv_bytes,
        file_name="budget_export.csv",
        mime="text/csv",
    )

excel_bytes = to_excel_bytes(df_view)
with exp_c2:
    st.download_button(
        "Excel herunterladen",
        data=excel_bytes if excel_bytes else b"",
        file_name="budget_export.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        disabled=(excel_bytes == b""),
    )
