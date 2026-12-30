# skaner-exceli
"""
Skaner struktury plików Excel dla Copilota
------------------------------------------
Przeszukuje wskazany folder z plikami źródłowymi (.xlsx, .xlsm, .xls, .csv)
i generuje czytelną ściągawkę w formacie Markdown (`struktura_exceli_dla_copilota.md`),
którą możesz wkleić bezpośrednio do Copilota razem ze skryptem `generuj_raport-v2.py`.

Użycie:
    python skanuj_excele.py
    python skanuj_excele.py "C:\sciezka\do\folderu\z\excelami"

Wymagane biblioteki:
    python -m pip install pandas openpyxl
"""

import os
import sys
from pathlib import Path
from datetime import datetime
import pandas as pd
import openpyxl


# =============================================================================
# KONFIGURACJA
# =============================================================================
# Domyślny folder do przeskanowania (możesz podać ścieżkę albo przekazać jako argument w terminalu)
FOLDER_ZRODLOWY = "."

# Nazwa pliku wyjściowego ze ściągawką dla Copilota
PLIK_WYNIKOWY = "struktura_exceli_dla_copilota.md"

# Czy skanować również podfoldery? (True / False)
SKANUJ_PODFOLDERY = False

# Czy pokazywać 2 przykładowe wartości z każdej kolumny?
# Wewnątrz firmowego Copilota zazwyczaj pomaga to precyzyjnie rozpoznać format dat/liczb.
# Ustaw False, jeśli chcesz wysłać wyłącznie nazwy kolumn i typy danych (zero realnych wartości).
POKAZ_PRZYKLADY = True

# Maksymalna długość pojedynczej przykładowej wartości (żeby nie zaśmiecać promptu)
MAX_DLUGOSC_PRZYKLADU = 45

# Pliki do pominięcia (np. własny plik pośredni lub tymczasowe pliki Excela ~$)
POMIN_PLIKI = {"dane_raportowe.xlsx"}

OBSLUGIWANE_ROZSZERZENIA = {".xlsx", ".xlsm", ".xls", ".csv"}


# =============================================================================
# LOGIKA SKANOWANIA
# =============================================================================
def skroc_tekst(wartosc, limit=MAX_DLUGOSC_PRZYKLADU):
    if pd.isna(wartosc):
        return ""
    tekst = str(wartosc).replace("\n", " ").replace("|", "/").strip()
    if len(tekst) > limit:
        return tekst[: limit - 3] + "..."
    return tekst


def wykryj_wiersz_naglowka(df_raw, max_wierszy=10):
    """
    W raportach biznesowych nagłówki często są dopiero w 2., 3. lub 5. wierszu
    (nad tabelą bywa tytuł raportu albo puste wiersze). Ta funkcja wykrywa
    najbardziej prawdopodobny wiersz nagłówkowy (0-indeksowany).
    """
    if df_raw.empty:
        return 0
    limit = min(len(df_raw), max_wierszy)
    najlepszy_idx = 0
    najlepszy_wynik = -1

    for idx in range(limit):
        wiersz = df_raw.iloc[idx]
        niepuste = wiersz.notna().sum()
        # Premia za komórki tekstowe (nagłówki to zwykle teksty, a nie same liczby)
        tekstowe = sum(isinstance(v, str) and len(v.strip()) > 0 for v in wiersz.dropna())
        wynik = niepuste * 2 + tekstowe
        if wynik > najlepszy_wynik:
            najlepszy_wynik = wynik
            najlepszy_idx = idx

    return najlepszy_idx


def pobierz_info_openpyxl(sciezka_pliku, nazwa_arkusza):
    """Sprawdza dodatkowe cechy arkusza: scalone komórki i obecność formuł."""
    info = {"scalone": 0, "ma_formuly": False}
    if sciezka_pliku.suffix.lower() not in {".xlsx", ".xlsm"}:
        return info
    try:
        wb = openpyxl.load_workbook(sciezka_pliku, read_only=False, data_only=False)
        ws = wb[nazwa_arkusza]
        info["scalone"] = len(ws.merged_cells.ranges)
        # Szybka próbka pierwszych 30 wierszy pod kątem formuł
        for row in ws.iter_rows(min_row=1, max_row=min(30, ws.max_row or 1), values_only=True):
            if any(isinstance(v, str) and v.startswith("=") for v in row):
                info["ma_formuly"] = True
                break
        wb.close()
    except Exception:
        pass
    return info


def analizuj_dataframe(df, naglowek_wiersz_excel):
    """Buduje listę linii Markdown opisujących kolumny DataFrame."""
    linie = []
    n_wierszy, n_kolumn = df.shape
    linie.append(f"- **Wymiary tabeli:** {n_wierszy} wierszy × {n_kolumn} kolumn (wykryty wiersz nagłówka w Excelu: **{naglowek_wiersz_excel}**)")

    if n_kolumn == 0:
        linie.append("- *(Arkusz pusty)*")
        return linie

    if POKAZ_PRZYKLADY:
        linie.append("")
        linie.append("| Nr | Nazwa kolumny | Typ | Puste | Przykładowe wartości |")
        linie.append("|---:|---|---|---:|---|")
    else:
        linie.append("")
        linie.append("| Nr | Nazwa kolumny | Typ | Puste |")
        linie.append("|---:|---|---|---:|")

    for i, col in enumerate(df.columns, start=1):
        seria = df[col]
        nazwa_kol = skroc_tekst(col, 60)
        typ = str(seria.dtype)
        puste = int(seria.isna().sum())

        if POKAZ_PRZYKLADY:
            unikalne = seria.dropna().unique()[:2]
            przyklady = "; ".join(skroc_tekst(v) for v in unikalne) if len(unikalne) > 0 else "*(brak)*"
            linie.append(f"| {i} | `{nazwa_kol}` | `{typ}` | {puste} | {przyklady} |")
        else:
            linie.append(f"| {i} | `{nazwa_kol}` | `{typ}` | {puste} |")

    return linie


def skanuj_plik_excel(sciezka_pliku):
    """Skanuje wszystkie arkusze jednego pliku Excel."""
    linie = []
    rozmiar_kb = sciezka_pliku.stat().st_size / 1024
    linie.append(f"## Plik: `{sciezka_pliku.name}` ({rozmiar_kb:.1f} KB)")
    linie.append(f"- Ścieżka względna: `{sciezka_pliku}`")

    try:
        xls = pd.ExcelFile(sciezka_pliku)
    except Exception as e:
        linie.append(f"- **Błąd odczytu pliku:** `{e}`")
        return linie

    linie.append(f"- Liczba zakładek ({len(xls.sheet_names)}): " + ", ".join(f"`{s}`" for s in xls.sheet_names))
    linie.append("")

    for arkusz in xls.sheet_names:
        linie.append(f"### Zakładka: `{arkusz}`")
        try:
            df_podglad = pd.read_excel(xls, sheet_name=arkusz, header=None, nrows=15)
            if df_podglad.dropna(how="all").empty:
                linie.append("- *(Zakładka pusta)*\n")
                continue

            idx_naglowka = wykryj_wiersz_naglowka(df_podglad)
            df = pd.read_excel(xls, sheet_name=arkusz, header=idx_naglowka)
            # Usuwamy w pełni puste wiersze i kolumny techniczne
            df = df.dropna(how="all").dropna(axis=1, how="all")

            meta = pobierz_info_openpyxl(sciezka_pliku, arkusz)
            uwagi = []
            if meta["scalone"] > 0:
                uwagi.append(f"scalone komórki ({meta['scalone']} obszarów)")
            if meta["ma_formuly"]:
                uwagi.append("zawiera formuły Excela")
            if uwagi:
                linie.append(f"- **Uwagi techniczne:** {', '.join(uwagi)}")

            linie.extend(analizuj_dataframe(df, idx_naglowka + 1))
            linie.append("")
        except Exception as e:
            linie.append(f"- **Błąd odczytu zakładki:** `{e}`\n")

    return linie


def skanuj_plik_csv(sciezka_pliku):
    """Skanuje plik CSV (automatycznie wykrywa separator ; lub ,)."""
    linie = []
    rozmiar_kb = sciezka_pliku.stat().st_size / 1024
    linie.append(f"## Plik CSV: `{sciezka_pliku.name}` ({rozmiar_kb:.1f} KB)")
    try:
        df = pd.read_csv(sciezka_pliku, sep=None, engine="python", encoding="utf-8-sig")
        linie.extend(analizuj_dataframe(df, 1))
        linie.append("")
    except Exception as e:
        linie.append(f"- **Błąd odczytu CSV:** `{e}`\n")
    return linie


def znajdz_pliki(folder):
    sciezka = Path(folder)
    if not sciezka.exists():
        raise FileNotFoundError(f"Folder nie istnieje: {sciezka.resolve()}")

    iterator = sciezka.rglob("*") if SKANUJ_PODFOLDERY else sciezka.glob("*")
    pliki = []
    for p in sorted(iterator):
        if not p.is_file():
            continue
        if p.name.startswith("~$"):
            continue
        if p.name in POMIN_PLIKI:
            continue
        if p.suffix.lower() in OBSLUGIWANE_ROZSZERZENIA:
            pliki.append(p)
    return pliki


def main():
    folder = sys.argv[1] if len(sys.argv) > 1 else FOLDER_ZRODLOWY
    pliki = znajdz_pliki(folder)

    if not pliki:
        print(f"Nie znaleziono plików Excel/CSV w folderze: {Path(folder).resolve()}")
        return

    print(f"Znaleziono {len(pliki)} plików w '{Path(folder).resolve()}'. Rozpoczynam skanowanie...")

    raport = [
        "# Struktura plików źródłowych (ściągawka dla Copilota)",
        "",
        f"- **Folder źródłowy:** `{Path(folder).resolve()}`",
        f"- **Data skanowania:** {datetime.now().strftime('%Y-%m-%d %H:%M')}",
        f"- **Liczba przeskanowanych plików:** {len(pliki)}",
        f"- **Przykładowe wartości:** {'włączone' if POKAZ_PRZYKLADY else 'wyłączone (tylko schemat)'}",
        "",
        "---",
        "",
    ]

    for p in pliki:
        print(f"  -> Skanuję: {p.name}")
        if p.suffix.lower() == ".csv":
            raport.extend(skanuj_plik_csv(p))
        else:
            raport.extend(skanuj_plik_excel(p))
        raport.append("---\n")

    with open(PLIK_WYNIKOWY, "w", encoding="utf-8") as f:
        f.write("\n".join(raport))

    print(f"\nGotowe! Zapisano ściągawkę w pliku: {PLIK_WYNIKOWY}")
    print("Otwórz ten plik, skopiuj jego zawartość i wklej do Copilota jako kontekst źródeł danych.")


if __name__ == "__main__":
    main()
