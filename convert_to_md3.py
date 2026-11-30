"""
Konwerter plików TXT, XLS/XLSX oraz PDF do formatu Markdown (.md).

Działa w dwóch trybach:
1. Tryb aplikacji okienkowej (GUI) — uruchom bez argumentów:
   python convert_to_md.py
2. Tryb konsolowy (CLI) — podaj plik lub folder jako argument:
   python convert_to_md.py dokument.pdf
   python convert_to_md.py ./folder_z_plikami -o ./wynik_md

Wymagane biblioteki zewnętrzne:
   pip install pypdf pandas openpyxl xlrd
"""

import argparse
import os
import re
import sys
import threading
from pathlib import Path
from typing import Callable, List, Optional, Tuple

# Obsługiwane rozszerzenia plików wejściowych
SUPPORTED_EXTENSIONS = {".txt", ".xls", ".xlsx", ".pdf"}


# =============================================================================
# LOGIKA KONWERSJI (TXT, XLS/XLSX, PDF -> MARKDOWN)
# =============================================================================

def read_text_with_fallback(path: Path) -> str:
    """
    Odczytuje plik tekstowy, próbując najpopularniejszych kodowań
    używanych w Polsce (UTF-8, Windows-1250, ISO-8859-2).
    """
    encodings = ("utf-8-sig", "utf-8", "cp1250", "iso-8859-2", "latin-1")
    for enc in encodings:
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace")


def convert_txt_to_md(path: Path) -> str:
    """Konwertuje plik .txt do czystego Markdowna (porządkując puste linie)."""
    raw_text = read_text_with_fallback(path)
    # Normalizacja znaków końca linii i redukcja 3+ pustych linii do maksymalnie 2
    normalized = raw_text.replace("\r\n", "\n").replace("\r", "\n")
    cleaned = re.sub(r"\n{3,}", "\n\n", normalized).strip()
    return f"# {path.stem}\n\n{cleaned}\n"


def escape_md_cell(value) -> str:
    """Bezpiecznie formatuje wartość komórki Excela do tabeli Markdown."""
    if value is None:
        return ""
    text = str(value)
    if text.lower() == "nan":
        return ""
    # Znak '|' rozbija kolumny, a entery psują wiersz tabeli Markdown
    text = text.replace("|", "\\|")
    text = text.replace("\r\n", "<br>").replace("\n", "<br>").replace("\r", "<br>")
    return text.strip()


def dataframe_to_markdown_table(df) -> str:
    """Zamienia DataFrame (pandas) na poprawną tabelę w formacie Markdown."""
    if df.empty and len(df.columns) == 0:
        return "_(Arkusz jest pusty)_"

    headers = [escape_md_cell(col) for col in df.columns]
    header_row = "| " + " | ".join(headers) + " |"
    separator_row = "| " + " | ".join(["---"] * len(headers)) + " |"

    rows = [header_row, separator_row]
    for _, row in df.iterrows():
        cells = [escape_md_cell(val) for val in row.tolist()]
        rows.append("| " + " | ".join(cells) + " |")

    return "\n".join(rows)


def convert_excel_to_md(path: Path) -> str:
    """Konwertuje wszystkie arkusze z pliku .xls / .xlsx na tabele Markdown."""
    try:
        import pandas as pd
    except ImportError as exc:
        raise RuntimeError(
            "Brak biblioteki 'pandas'. Zainstaluj ją: py -m pip install pandas openpyxl xlrd"
        ) from exc

    engine = "xlrd" if path.suffix.lower() == ".xls" else "openpyxl"
    try:
        sheets = pd.read_excel(path, sheet_name=None, engine=engine)
    except ImportError as exc:
        raise RuntimeError(
            f"Brak biblioteki '{engine}' do odczytu {path.suffix}. "
            f"Zainstaluj ją: py -m pip install {engine}"
        ) from exc

    sections = [f"# {path.stem}"]
    for sheet_name, df in sheets.items():
        sections.append(f"## {sheet_name}\n\n{dataframe_to_markdown_table(df)}")

    return "\n\n".join(sections) + "\n"


def convert_pdf_to_md(path: Path) -> str:
    """Wyciąga tekst strona po stronie z pliku .pdf i zapisuje jako Markdown."""
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise RuntimeError(
            "Brak biblioteki 'pypdf'. Zainstaluj ją: py -m pip install pypdf"
        ) from exc

    reader = PdfReader(str(path))
    sections = [f"# {path.stem}"]

    for index, page in enumerate(reader.pages, start=1):
        raw_text = page.extract_text() or ""
        cleaned = re.sub(r"\n{3,}", "\n\n", raw_text).strip()
        if not cleaned:
            cleaned = "_(Brak warstwy tekstowej na tej stronie — prawdopodobnie skan/obraz)_"
        sections.append(f"## Strona {index}\n\n{cleaned}")

    return "\n\n".join(sections) + "\n"


def convert_file(input_path: Path, output_dir: Optional[Path] = None) -> Path:
    """Konwertuje pojedynczy plik na .md i zwraca ścieżkę pliku wynikowego."""
    ext = input_path.suffix.lower()
    if ext == ".txt":
        md_content = convert_txt_to_md(input_path)
    elif ext in {".xls", ".xlsx"}:
        md_content = convert_excel_to_md(input_path)
    elif ext == ".pdf":
        md_content = convert_pdf_to_md(input_path)
    else:
        raise ValueError(f"Nieobsługiwane rozszerzenie pliku: {ext}")

    target_dir = output_dir if output_dir is not None else input_path.parent
    target_dir.mkdir(parents=True, exist_ok=True)
    output_path = target_dir / f"{input_path.stem}.md"
    output_path.write_text(md_content, encoding="utf-8")
    return output_path


def collect_files(paths: List[Path], recursive: bool = False) -> List[Path]:
    """Zbiera listę wszystkich obsługiwanych plików ze wskazanych ścieżek i folderów."""
    collected: List[Path] = []
    seen = set()

    for path in paths:
        if path.is_file():
            if path.suffix.lower() in SUPPORTED_EXTENSIONS and path.resolve() not in seen:
                seen.add(path.resolve())
                collected.append(path)
        elif path.is_dir():
            iterator = path.rglob("*") if recursive else path.glob("*")
            for item in sorted(iterator):
                if item.is_file() and item.suffix.lower() in SUPPORTED_EXTENSIONS:
                    resolved = item.resolve()
                    if resolved not in seen:
                        seen.add(resolved)
                        collected.append(item)

    return collected


def convert_batch(
    files: List[Path],
    output_dir: Optional[Path] = None,
    log_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[int, int]:
    """
    Przetwarza listę plików i zwraca krotkę (liczba_sukcesów, liczba_błędów).
    """
    log = log_callback if log_callback is not None else print
    success_count = 0
    error_count = 0

    if not files:
        log("Nie znaleziono żadnych obsługiwanych plików (.txt, .xls, .xlsx, .pdf).")
        return 0, 0

    for file_path in files:
        try:
            out_path = convert_file(file_path, output_dir=output_dir)
            log(f"[OK] {file_path.name} -> {out_path}")
            success_count += 1
        except Exception as exc:
            log(f"[BŁĄD] {file_path.name}: {exc}")
            error_count += 1

    log(f"Zakończono. Sukces: {success_count}, Błędy: {error_count}.")
    return success_count, error_count


def merge_markdown_files(
    md_files: List[Path],
    output_file: Path,
    log_callback: Optional[Callable[[str], None]] = None,
) -> Path:
    """
    Scala wybrane pliki Markdown (.md) w jeden plik wynikowy,
    oddzielając kolejne dokumenty poziomą linią (---).
    """
    log = log_callback if log_callback is not None else print

    if len(md_files) < 2:
        raise ValueError("Do scalenia potrzebne są co najmniej 2 pliki .md.")

    parts: List[str] = []
    for file_path in md_files:
        content = read_text_with_fallback(file_path).strip()
        if content:
            parts.append(content)
        else:
            parts.append(f"# {file_path.stem}\n\n_(Plik był pusty)_")

    output_file.parent.mkdir(parents=True, exist_ok=True)
    merged_content = "\n\n---\n\n".join(parts) + "\n"
    output_file.write_text(merged_content, encoding="utf-8")

    log(f"[SCALONO] Połączono {len(md_files)} plików -> {output_file}")
    return output_file


# =============================================================================
# APLIKACJA OKIENKOWA (TKINTER GUI) + MASKOTKA ANIME
# =============================================================================

def draw_anime_girl(canvas, mood: str = "idle") -> None:
    """
    Rysuje stylizowaną maskotkę chibi-anime w słuchawkach ASUS ROG
    oraz z laptopem ROG na tk.Canvas.
    Obsługiwane nastroje (mood): 'idle', 'working', 'happy', 'error'.
    """
    canvas.delete("all")

    # Kolory dopasowane do motywu GitHub Dark + ASUS ROG
    hair_main = "#f472b6"       # Pastelowy róż (włosy)
    hair_dark = "#db2777"       # Ciemniejszy róż (cienie / kucyki)
    hair_light = "#fbcfe8"      # Refleksy na włosach
    skin = "#ffe0bd"            # Twarz
    skin_shadow = "#f3c79b"     # Szyja / obrys
    eye_dark = "#1f6feb"        # Tęczówka (GitHub Blue)
    eye_light = "#58a6ff"       # Rozjaśnienie oka
    hoodie = "#21262d"          # Bluza
    hoodie_border = "#30363d"   # Krawędź bluzy
    accent = "#58a6ff"          # Akcenty
    rog_red = "#ff003c"         # Czerwień ASUS ROG
    rog_dark = "#14171d"        # Ciemna obudowa sprzętu ROG
    rog_metal = "#262c36"       # Metaliczne wstawki ROG

    # --- 1. Tylne włosy i dwa kucyki (twintails) ---
    canvas.create_oval(22, 96, 74, 224, fill=hair_dark, outline="")
    canvas.create_oval(136, 96, 188, 224, fill=hair_dark, outline="")
    canvas.create_oval(48, 46, 162, 178, fill=hair_main, outline="")

    # Gumki do włosów (w kolorze ROG)
    canvas.create_oval(46, 90, 62, 106, fill=rog_red, outline=rog_dark, width=2)
    canvas.create_oval(148, 90, 164, 106, fill=rog_red, outline=rog_dark, width=2)

    # --- 2. Gamingowy pałąk słuchawek ASUS ROG ---
    canvas.create_arc(44, 34, 166, 156, start=10, extent=160, style="arc", outline=rog_dark, width=10)
    canvas.create_arc(44, 34, 166, 156, start=18, extent=144, style="arc", outline=rog_metal, width=5)
    canvas.create_arc(48, 38, 162, 152, start=28, extent=124, style="arc", outline=rog_red, width=2)

    # --- 3. Bluza i szyja ---
    canvas.create_polygon(46, 252, 58, 186, 152, 186, 164, 252, fill=hoodie, outline=hoodie_border, width=2)
    canvas.create_oval(82, 178, 128, 206, fill="#161b22", outline=hoodie_border, width=2)
    # Szyja
    canvas.create_rectangle(95, 164, 115, 192, fill=skin_shadow, outline="")

    # --- 4. Twarz ---
    canvas.create_oval(62, 68, 148, 172, fill=skin, outline=skin_shadow, width=2)

    # --- 5. Oczy (zależne od nastroju) ---
    if mood == "happy":
        # Szczęśliwe przymrużone oczy ^ ^
        canvas.create_arc(72, 114, 96, 136, start=15, extent=150, style="arc", outline="#1f2328", width=3)
        canvas.create_arc(114, 114, 138, 136, start=15, extent=150, style="arc", outline="#1f2328", width=3)
    else:
        for cx in (84, 126):
            # Białko oka
            canvas.create_oval(cx - 12, 110, cx + 12, 136, fill="#ffffff", outline="#d0d7de")
            # Tęczówka
            canvas.create_oval(cx - 9, 113, cx + 9, 135, fill=eye_dark, outline="")
            canvas.create_oval(cx - 7, 123, cx + 7, 134, fill=eye_light, outline="")
            # Źrenica
            canvas.create_oval(cx - 5, 117, cx + 5, 128, fill="#0d1117", outline="")
            # Błyski w oczach (anime sparkles)
            canvas.create_oval(cx - 6, 114, cx - 1, 119, fill="#ffffff", outline="")
            canvas.create_oval(cx + 3, 126, cx + 6, 129, fill="#ffffff", outline="")
            # Górna rzęsa
            canvas.create_arc(cx - 14, 108, cx + 14, 128, start=15, extent=150, style="arc", outline="#1f2328", width=3)

    # Rumieńce
    canvas.create_oval(66, 135, 80, 142, fill="#fda4af", outline="")
    canvas.create_oval(130, 135, 144, 142, fill="#fda4af", outline="")

    # --- 6. Usta (zależne od nastroju) ---
    if mood == "working":
        # Skupione ":o"
        canvas.create_oval(101, 145, 109, 153, fill="#f472b6", outline="#9a5b5b", width=1.5)
    elif mood == "happy":
        # Szeroki uśmiech
        canvas.create_arc(95, 139, 115, 157, start=190, extent=160, style="chord", fill="#f472b6", outline="#9a5b5b", width=1.5)
    elif mood == "error":
        # Zmartwiona minka
        canvas.create_line(97, 152, 105, 146, 113, 152, smooth=True, fill="#9a5b5b", width=2)
    else:
        # Subtelny uśmiech
        canvas.create_arc(98, 142, 112, 152, start=200, extent=140, style="arc", outline="#9a5b5b", width=2)

    # --- 7. Grzywka i pasma boczne ---
    canvas.create_polygon(
        56, 102, 60, 60, 105, 46, 150, 60, 154, 102,
        138, 110, 129, 86, 117, 112, 105, 82, 92, 112, 81, 86, 70, 110,
        fill=hair_main, outline=""
    )
    # Pasma opadające wzdłuż policzków
    canvas.create_polygon(54, 88, 67, 88, 69, 170, 56, 156, fill=hair_main, outline="")
    canvas.create_polygon(143, 88, 156, 88, 154, 156, 141, 170, fill=hair_main, outline="")

    # Refleksy na grzywce
    canvas.create_arc(72, 66, 98, 86, start=30, extent=110, style="arc", outline=hair_light, width=3)
    canvas.create_arc(112, 66, 138, 86, start=40, extent=110, style="arc", outline=hair_light, width=3)

    # Antenka z włosów (ahoge)
    canvas.create_line(105, 48, 109, 26, 123, 22, smooth=True, fill=hair_main, width=4)

    # --- 8. Nauszniki słuchawek ASUS ROG + mikrofon ---
    # Lewy nausznik (kanciasty kształt ROG Delta / Strix)
    canvas.create_polygon(44, 108, 56, 100, 63, 106, 63, 144, 55, 150, 44, 140, fill=rog_dark, outline=rog_metal, width=2)
    canvas.create_line(48, 112, 54, 107, 54, 143, 48, 137, fill=rog_red, width=2)
    # Prawy nausznik
    canvas.create_polygon(166, 108, 154, 100, 147, 106, 147, 144, 155, 150, 166, 140, fill=rog_dark, outline=rog_metal, width=2)
    canvas.create_line(162, 112, 156, 107, 156, 143, 162, 137, fill=rog_red, width=2)
    # Pałąk mikrofonu gamingowego
    canvas.create_line(52, 144, 65, 158, 84, 158, smooth=True, fill=rog_metal, width=3)
    canvas.create_oval(80, 155, 89, 161, fill=rog_dark, outline=rog_red, width=1.5)

    # --- 9. Laptop ASUS ROG (widok tyłu klapy z przodu) ---
    # Klapa laptopa
    canvas.create_polygon(34, 194, 176, 194, 186, 246, 24, 246, fill=rog_dark, outline=rog_metal, width=2)
    # Charakterystyczne ukośne ścięcie ROG Zephyrus / Strix
    canvas.create_line(40, 244, 156, 196, fill=rog_metal, width=4)
    canvas.create_line(40, 244, 156, 196, fill=rog_red, width=1.5)
    # Stylizowane świecące logo oka ROG
    canvas.create_polygon(90, 218, 114, 206, 122, 212, 106, 224, 96, 222, fill=rog_red, outline="#ff4d79", width=1)
    canvas.create_polygon(101, 216, 112, 211, 108, 219, fill=rog_dark, outline="")
    # Napis ROG w rogu klapy
    canvas.create_text(154, 234, text="ROG", fill=rog_red, font=("Consolas", 9, "bold"))
    # Pasek podświetlenia RGB na dolnej krawędzi laptopa
    canvas.create_rectangle(26, 246, 79, 250, fill=rog_red, outline="")
    canvas.create_rectangle(79, 246, 132, 250, fill="#a855f7", outline="")
    canvas.create_rectangle(132, 246, 184, 250, fill="#06b6d4", outline="")

    # Dodatkowe efekty (gwiazdki / kropelka potu)
    if mood == "happy":
        canvas.create_text(32, 48, text="✦", fill="#facc15", font=("Segoe UI", 14, "bold"))
        canvas.create_text(178, 56, text="✦", fill=rog_red, font=("Segoe UI", 12, "bold"))
    elif mood == "working":
        canvas.create_text(176, 44, text="⚡", fill="#facc15", font=("Segoe UI", 13))
    elif mood == "error":
        canvas.create_text(164, 82, text="💧", fill=accent, font=("Segoe UI", 12))


def launch_gui() -> None:
    """Uruchamia prostą aplikację okienkową do wyboru plików i folderów."""
    try:
        import tkinter as tk
        from tkinter import filedialog, scrolledtext
    except ImportError:
        print("Moduł tkinter nie jest dostępny. Użyj trybu konsolowego (--help).")
        sys.exit(1)

    root = tk.Tk()
    root.title("Konwerter TXT / XLS / PDF -> Markdown (Edycja Anime)")
    root.geometry("920x540")
    root.minsize(780, 460)
    root.configure(bg="#0d1117")

    selected_files: List[Path] = []
    output_dir_var = tk.StringVar(value="(Ten sam folder co plik źródłowy)")
    custom_output_dir: Optional[Path] = None
    pat_counter = 0

    # --- Funkcje obsługi interfejsu ---
    def set_mascot_state(mood: str, speech: str) -> None:
        """Bezpiecznie zmienia minę maskotki i tekst w dymku."""
        def _update():
            draw_anime_girl(mascot_canvas, mood=mood)
            speech_label.config(text=speech)
        root.after(0, _update)

    def on_mascot_click(_event=None) -> None:
        """Mały Easter egg po kliknięciu w dziewczynkę anime."""
        nonlocal pat_counter
        pat_counter += 1
        quotes = [
            "Hej! Zamiast klikać,\nwrzuć jakieś pliki! >.<",
            "Koledzy na pewno\ndocenią ten projekt~ ✨",
            "Na sprzęcie ROG Markdown\nkompiluje się w 240 FPS!",
            "Python + Anime + RGB =\n+100 do produktywności!",
        ]
        set_mascot_state("happy", quotes[pat_counter % len(quotes)])

    def append_log(message: str) -> None:
        """Bezpiecznie dopisuje tekst do okna logów (również z innego wątku)."""
        def _insert():
            log_box.configure(state="normal")
            log_box.insert(tk.END, message + "\n")
            log_box.see(tk.END)
            log_box.configure(state="disabled")
        root.after(0, _insert)

    def choose_files() -> None:
        nonlocal selected_files
        filetypes = [
            ("Obsługiwane pliki", "*.txt *.xls *.xlsx *.pdf"),
            ("Pliki tekstowe", "*.txt"),
            ("Arkusze Excel", "*.xls *.xlsx"),
            ("Dokumenty PDF", "*.pdf"),
        ]
        chosen = filedialog.askopenfilenames(title="Wybierz pliki do konwersji", filetypes=filetypes)
        if chosen:
            selected_files = [Path(p) for p in chosen]
            status_label.config(text=f"Wybrano plików: {len(selected_files)}")
            append_log(f"Wybrano {len(selected_files)} plik(ów) do konwersji.")
            set_mascot_state("idle", f"Mam {len(selected_files)} plik(ów)!\nKliknij zielony przycisk~")

    def choose_folder() -> None:
        nonlocal selected_files
        folder = filedialog.askdirectory(title="Wybierz folder z plikami")
        if folder:
            selected_files = collect_files([Path(folder)], recursive=recursive_var.get())
            status_label.config(text=f"Znaleziono plików w folderze: {len(selected_files)}")
            append_log(f"Folder: {folder} (znaleziono {len(selected_files)} obsługiwanych plików).")
            if selected_files:
                set_mascot_state("idle", f"Znalazłam {len(selected_files)} plików!\nLecimy z konwersją?")
            else:
                set_mascot_state("error", "Pusto tutaj...\nNie widzę TXT/XLS/PDF.")

    def choose_output_dir() -> None:
        nonlocal custom_output_dir
        folder = filedialog.askdirectory(title="Wybierz folder zapisu plików .md")
        if folder:
            custom_output_dir = Path(folder)
            output_dir_var.set(str(custom_output_dir))

    def start_conversion() -> None:
        if not selected_files:
            append_log("Najpierw wybierz pliki albo folder do konwersji.")
            set_mascot_state("error", "Najpierw wybierz pliki\nalbo folder, Senpai!")
            return

        convert_btn.config(state="disabled", text="Konwertuję...")
        set_mascot_state("working", "Przerabiam pliki na\nMarkdown... (ง •̀_•́)ง")
        append_log("-" * 50)

        def worker():
            try:
                success, errors = convert_batch(
                    selected_files, output_dir=custom_output_dir, log_callback=append_log
                )
                if errors > 0:
                    set_mascot_state("error", f"Gotowe ({success} OK),\nale {errors} z błędem...")
                else:
                    set_mascot_state("happy", f"Gotowe! ✨\nPrzerobiono: {success}")
            finally:
                root.after(0, lambda: convert_btn.config(state="normal", text="Konwertuj do Markdown"))

        threading.Thread(target=worker, daemon=True).start()

    def merge_md_dialog() -> None:
        """Pozwala wybrać kilka plików .md (np. 3 po konwersji) i scalić je w jeden."""
        initial_dir = None
        if custom_output_dir and custom_output_dir.exists():
            initial_dir = str(custom_output_dir)
        elif selected_files:
            initial_dir = str(selected_files[0].parent)

        chosen = filedialog.askopenfilenames(
            title="Wybierz pliki Markdown (.md) do scalenia",
            initialdir=initial_dir,
            filetypes=[("Pliki Markdown", "*.md"), ("Wszystkie pliki", "*.*")],
        )
        if not chosen:
            return

        md_paths = [Path(p) for p in chosen]
        if len(md_paths) < 2:
            append_log("Wybierz co najmniej 2 pliki .md, żeby móc je scalić.")
            set_mascot_state("error", "Wybierz min. 2 pliki .md\ndo scalenia, Senpai!")
            return

        save_path = filedialog.asksaveasfilename(
            title="Zapisz scalony plik Markdown jako...",
            initialdir=str(md_paths[0].parent),
            initialfile="scalone.md",
            defaultextension=".md",
            filetypes=[("Pliki Markdown", "*.md")],
        )
        if not save_path:
            return

        append_log("-" * 50)
        set_mascot_state("working", f"Scalam {len(md_paths)} plików\nw jeden... (ง •̀_•́)ง")
        try:
            merge_markdown_files(md_paths, Path(save_path), log_callback=append_log)
            set_mascot_state("happy", f"Scalono {len(md_paths)} plików\nw jeden! ✨")
        except Exception as exc:
            append_log(f"[BŁĄD SCALANIA] {exc}")
            set_mascot_state("error", "Ups, nie udało się\nscalić plików...")

    # --- Główny układ dwukolumnowy (Lewa: kontrolki + logi, Prawa: maskotka anime) ---
    main_container = tk.Frame(root, bg="#0d1117")
    main_container.pack(fill="both", expand=True, padx=16, pady=14)

    left_panel = tk.Frame(main_container, bg="#0d1117")
    left_panel.pack(side="left", fill="both", expand=True, padx=(0, 14))

    right_panel = tk.Frame(
        main_container,
        bg="#161b22",
        highlightbackground="#30363d",
        highlightthickness=1,
        width=235,
    )
    right_panel.pack(side="right", fill="y")
    right_panel.pack_propagate(False)

    # --- Lewa kolumna: nagłówek, przyciski i logi ---
    header = tk.Label(
        left_panel,
        text="Konwerter TXT / XLS / PDF -> Markdown",
        font=("Segoe UI", 14, "bold"),
        bg="#0d1117",
        fg="#e6edf3",
    )
    header.pack(pady=(4, 4))

    subtitle = tk.Label(
        left_panel,
        text="Wybierz pojedyncze pliki lub cały folder, a skrypt wygeneruje czyste pliki .md",
        font=("Segoe UI", 9),
        bg="#0d1117",
        fg="#8b949e",
    )
    subtitle.pack(pady=(0, 12))

    # Przyciski wyboru źródła
    btn_frame = tk.Frame(left_panel, bg="#0d1117")
    btn_frame.pack(pady=4)

    btn_style = {
        "font": ("Segoe UI", 10),
        "bg": "#21262d",
        "fg": "#e6edf3",
        "activebackground": "#30363d",
        "activeforeground": "#ffffff",
        "relief": "flat",
        "padx": 12,
        "pady": 6,
        "cursor": "hand2",
    }

    tk.Button(btn_frame, text="Wybierz pliki...", command=choose_files, **btn_style).pack(side="left", padx=5)
    tk.Button(btn_frame, text="Wybierz folder...", command=choose_folder, **btn_style).pack(side="left", padx=5)
    tk.Button(btn_frame, text="Folder zapisu...", command=choose_output_dir, **btn_style).pack(side="left", padx=5)

    # Checkbox podfolderów
    recursive_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        left_panel,
        text="Szukaj również w podfolderach (przy wyborze folderu)",
        variable=recursive_var,
        bg="#0d1117",
        fg="#8b949e",
        selectcolor="#161b22",
        activebackground="#0d1117",
        activeforeground="#e6edf3",
        font=("Segoe UI", 9),
    ).pack(pady=(6, 2))

    # Informacja o wybranych plikach i folderze docelowym
    status_label = tk.Label(
        left_panel,
        text="Nie wybrano jeszcze plików",
        bg="#0d1117",
        fg="#58a6ff",
        font=("Segoe UI", 9, "bold"),
    )
    status_label.pack(pady=(4, 0))

    out_label = tk.Label(left_panel, textvariable=output_dir_var, bg="#0d1117", fg="#8b949e", font=("Consolas", 8))
    out_label.pack(pady=(2, 10))

    # Główne przyciski akcji (Konwersja + Scalanie)
    action_frame = tk.Frame(left_panel, bg="#0d1117")
    action_frame.pack(pady=(0, 12))

    convert_btn = tk.Button(
        action_frame,
        text="Konwertuj do Markdown",
        command=start_conversion,
        font=("Segoe UI", 10, "bold"),
        bg="#238636",
        fg="#ffffff",
        activebackground="#2ea043",
        activeforeground="#ffffff",
        relief="flat",
        padx=18,
        pady=8,
        cursor="hand2",
    )
    convert_btn.pack(side="left", padx=5)

    merge_btn = tk.Button(
        action_frame,
        text="Scal pliki .md...",
        command=merge_md_dialog,
        font=("Segoe UI", 10, "bold"),
        bg="#1f6feb",
        fg="#ffffff",
        activebackground="#388bfd",
        activeforeground="#ffffff",
        relief="flat",
        padx=16,
        pady=8,
        cursor="hand2",
    )
    merge_btn.pack(side="left", padx=5)

    # Pole logów
    log_box = scrolledtext.ScrolledText(
        left_panel,
        height=12,
        bg="#161b22",
        fg="#e6edf3",
        insertbackground="#e6edf3",
        font=("Consolas", 9),
        relief="flat",
        state="disabled",
        padx=10,
        pady=8,
    )
    log_box.pack(fill="both", expand=True)

    # --- Prawa kolumna: panel maskotki anime ---
    mascot_title = tk.Label(
        right_panel,
        text="MD-chan ROG Edition",
        font=("Consolas", 10, "bold"),
        bg="#161b22",
        fg="#ff003c",
    )
    mascot_title.pack(pady=(14, 6))

    # Dymek z tekstem
    speech_bubble = tk.Frame(
        right_panel,
        bg="#21262d",
        highlightbackground="#30363d",
        highlightthickness=1,
        padx=10,
        pady=8,
    )
    speech_bubble.pack(fill="x", padx=12, pady=(0, 8))

    speech_label = tk.Label(
        speech_bubble,
        text="Wybierz pliki,\nSenpai~! ✨",
        font=("Segoe UI", 9),
        bg="#21262d",
        fg="#e6edf3",
        justify="center",
    )
    speech_label.pack()

    # Płótno (Canvas) z rysunkiem dziewczynki anime
    mascot_canvas = tk.Canvas(
        right_panel,
        width=210,
        height=252,
        bg="#161b22",
        highlightthickness=0,
        cursor="hand2",
    )
    mascot_canvas.pack(pady=(4, 4))
    mascot_canvas.bind("<Button-1>", on_mascot_click)
    draw_anime_girl(mascot_canvas, mood="idle")

    mascot_hint = tk.Label(
        right_panel,
        text="(kliknij, żeby pogadać)",
        font=("Segoe UI", 8),
        bg="#161b22",
        fg="#8b949e",
    )
    mascot_hint.pack(pady=(2, 10))

    append_log("Gotowy do pracy. Obsługiwane formaty: .txt, .xls, .xlsx, .pdf")
    root.mainloop()


# =============================================================================
# TRYB KONSOLOWY (CLI) I PUNKT WEJŚCIA
# =============================================================================

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Konwertuje pliki TXT, XLS/XLSX oraz PDF do formatu Markdown (.md)."
    )
    parser.add_argument(
        "inputs",
        nargs="*",
        help="Ścieżki do plików lub folderów. Jeśli puste, uruchamia aplikację okienkową.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Folder docelowy dla plików .md (domyślnie: obok pliku źródłowego).",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="Przeszukuj podfoldery, jeśli jako wejście podano katalog.",
    )
    parser.add_argument(
        "-m",
        "--merge",
        type=Path,
        default=None,
        help="Ścieżka pliku wynikowego, jeśli chcesz scalić podane pliki .md w jeden.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    # Brak argumentów -> uruchamiamy wygodną aplikację okienkową
    if not args.inputs:
        launch_gui()
        return

    input_paths = [Path(p) for p in args.inputs]

    # Tryb bezpośredniego scalania plików .md z linii poleceń
    if args.merge is not None:
        md_files = [p for p in input_paths if p.is_file() and p.suffix.lower() == ".md"]
        if len(md_files) >= 2:
            merge_markdown_files(md_files, args.merge)
            return

    files_to_convert = collect_files(input_paths, recursive=args.recursive)
    _, errors = convert_batch(files_to_convert, output_dir=args.output)

    if errors > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()