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
# FUNKCJE POMOCNICZE DO FORMATOWANIA MARKDOWN
# =============================================================================

def clean_text(text: str) -> str:
    """Czyści nadmiarowe puste linie i końcowe spacje w tekście."""
    lines = [line.rstrip() for line in text.splitlines()]
    cleaned = "\n".join(lines)
    # Zamienia 3 lub więcej pustych linii z rzędu na maksymalnie 2
    cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
    return cleaned.strip()


def escape_md_cell(value: object) -> str:
    """
    Formatuje wartość komórki Excela tak, aby nie psuła tabeli Markdown.
    Zamienia znaki nowej linii na <br> oraz escapuje pionowe kreski '|'.
    """
    text = str(value).strip()
    text = text.replace("|", "\\|")
    text = re.sub(r"\r?\n", "<br>", text)
    return text


def dataframe_to_markdown(df) -> str:
    """
    Zamienia obiekt pandas.DataFrame na czytelną tabelę w formacie Markdown
    bez konieczności instalowania dodatkowej biblioteki 'tabulate'.
    """
    if df.empty:
        return "_(Arkusz jest pusty)_"

    # Zastępujemy puste wartości (NaN) pustym ciągiem znaków
    df = df.fillna("")

    # Nagłówki kolumn
    headers = [escape_md_cell(col) for col in df.columns]
    header_row = "| " + " | ".join(headers) + " |"
    separator_row = "| " + " | ".join(["---"] * len(headers)) + " |"

    # Wiersze danych
    body_rows = []
    for _, row in df.iterrows():
        cells = [escape_md_cell(val) for val in row.tolist()]
        body_rows.append("| " + " | ".join(cells) + " |")

    return "\n".join([header_row, separator_row, *body_rows])


# =============================================================================
# KONWERTERY DLA POSZCZEGÓLNYCH FORMATÓW
# =============================================================================

def convert_txt_to_md(file_path: Path) -> str:
    """Wczytuje plik .txt (z obsługą polskich znaków) i zwraca treść Markdown."""
    encodings_to_try = ("utf-8-sig", "utf-8", "cp1250", "iso-8859-2", "latin-1")
    content = None

    for encoding in encodings_to_try:
        try:
            content = file_path.read_text(encoding=encoding)
            break
        except UnicodeDecodeError:
            continue

    if content is None:
        raise ValueError(f"Nie udało się odczytać kodowania pliku: {file_path.name}")

    title = f"# {file_path.stem}\n\n"
    return title + clean_text(content) + "\n"


def convert_excel_to_md(file_path: Path) -> str:
    """
    Konwertuje plik .xls lub .xlsx na Markdown.
    Każdy arkusz trafia do osobnej sekcji z tabelą Markdown.
    """
    try:
        import pandas as pd
    except ImportError as exc:
        raise ImportError(
            "Brak biblioteki 'pandas'. Zainstaluj ją: pip install pandas openpyxl xlrd"
        ) from exc

    ext = file_path.suffix.lower()
    engine = "xlrd" if ext == ".xls" else "openpyxl"

    try:
        # sheet_name=None wczytuje wszystkie arkusze jako słownik {nazwa: DataFrame}
        sheets = pd.read_excel(file_path, sheet_name=None, engine=engine)
    except ImportError as exc:
        raise ImportError(
            f"Brak silnika '{engine}' dla plików {ext}. "
            f"Zainstaluj go poleceniem: pip install {engine}"
        ) from exc

    sections = [f"# {file_path.stem}"]

    for sheet_name, df in sheets.items():
        sections.append(f"## Arkusz: {sheet_name}")
        sections.append(dataframe_to_markdown(df))

    return "\n\n".join(sections) + "\n"


def convert_pdf_to_md(file_path: Path) -> str:
    """Wyciąga tekst ze wszystkich stron pliku .pdf i zapisuje go jako Markdown."""
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise ImportError(
            "Brak biblioteki 'pypdf'. Zainstaluj ją poleceniem: pip install pypdf"
        ) from exc

    reader = PdfReader(str(file_path))
    sections = [f"# {file_path.stem}"]
    extracted_any_text = False

    for page_index, page in enumerate(reader.pages, start=1):
        raw_text = page.extract_text() or ""
        cleaned = clean_text(raw_text)
        if cleaned:
            extracted_any_text = True
            sections.append(f"## Strona {page_index}\n\n{cleaned}")

    if not extracted_any_text:
        sections.append(
            "> **Uwaga:** Nie udało się wyciągnąć tekstu z tego pliku PDF. "
            "Prawdopodobnie jest to skan (obraz) wymagający OCR."
        )

    return "\n\n".join(sections) + "\n"


# =============================================================================
# GŁÓWNA LOGIKA KONWERSJI
# =============================================================================

def convert_single_file(input_path: Path, output_dir: Optional[Path] = None) -> Path:
    """
    Rozpoznaje format pliku, konwertuje go do Markdown i zapisuje plik .md.
    Zwraca ścieżkę do utworzonego pliku .md.
    """
    if not input_path.is_file():
        raise FileNotFoundError(f"Plik nie istnieje: {input_path}")

    ext = input_path.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError(
            f"Nieobsługiwany format '{ext}'. Obsługiwane: {', '.join(sorted(SUPPORTED_EXTENSIONS))}"
        )

    if ext == ".txt":
        md_content = convert_txt_to_md(input_path)
    elif ext in {".xls", ".xlsx"}:
        md_content = convert_excel_to_md(input_path)
    elif ext == ".pdf":
        md_content = convert_pdf_to_md(input_path)
    else:
        raise ValueError(f"Nieobsługiwane rozszerzenie: {ext}")

    target_dir = output_dir if output_dir else input_path.parent
    target_dir.mkdir(parents=True, exist_ok=True)

    output_path = target_dir / f"{input_path.stem}.md"
    output_path.write_text(md_content, encoding="utf-8")
    return output_path


def collect_files(paths: List[Path], recursive: bool = False) -> List[Path]:
    """Zbiera listę obsługiwanych plików ze wskazanych ścieżek (plików i folderów)."""
    collected: List[Path] = []

    for path in paths:
        if path.is_file():
            if path.suffix.lower() in SUPPORTED_EXTENSIONS:
                collected.append(path)
        elif path.is_dir():
            iterator = path.rglob("*") if recursive else path.glob("*")
            for item in iterator:
                if item.is_file() and item.suffix.lower() in SUPPORTED_EXTENSIONS:
                    collected.append(item)

    # Usuwamy duplikaty, zachowując kolejność
    return list(dict.fromkeys(collected))


def convert_batch(
    files: List[Path],
    output_dir: Optional[Path] = None,
    log_callback: Optional[Callable[[str], None]] = None,
) -> Tuple[int, int]:
    """
    Konwertuje listę plików i raportuje postęp przez log_callback.
    Zwraca krotkę: (liczba_sukcesów, liczba_błędów).
    """
    log = log_callback or print
    success_count = 0
    error_count = 0

    if not files:
        log("Nie znaleziono żadnych plików .txt, .xls, .xlsx ani .pdf do konwersji.")
        return 0, 0

    for file_path in files:
        try:
            out_path = convert_single_file(file_path, output_dir=output_dir)
            log(f"[OK]   {file_path.name}  ->  {out_path}")
            success_count += 1
        except Exception as err:
            log(f"[BŁĄD] {file_path.name}: {err}")
            error_count += 1

    log(f"\nGotowe! Przekonwertowano: {success_count}, błędy: {error_count}.")
    return success_count, error_count


# =============================================================================
# APLIKACJA OKIENKOWA (TKINTER GUI)
# =============================================================================

def launch_gui() -> None:
    """Uruchamia prostą aplikację okienkową do wyboru plików i folderów."""
    try:
        import tkinter as tk
        from tkinter import filedialog, scrolledtext
    except ImportError:
        print("Moduł tkinter nie jest dostępny. Użyj trybu konsolowego (--help).")
        sys.exit(1)

    root = tk.Tk()
    root.title("Konwerter TXT / XLS / PDF -> Markdown")
    root.geometry("700x500")
    root.minsize(560, 420)
    root.configure(bg="#0d1117")

    selected_files: List[Path] = []
    output_dir_var = tk.StringVar(value="(Ten sam folder co plik źródłowy)")
    custom_output_dir: Optional[Path] = None

    # --- Funkcje obsługi interfejsu ---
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

    def choose_folder() -> None:
        nonlocal selected_files
        folder = filedialog.askdirectory(title="Wybierz folder z plikami")
        if folder:
            selected_files = collect_files([Path(folder)], recursive=recursive_var.get())
            status_label.config(text=f"Znaleziono plików w folderze: {len(selected_files)}")
            append_log(f"Folder: {folder} (znaleziono {len(selected_files)} obsługiwanych plików).")

    def choose_output_dir() -> None:
        nonlocal custom_output_dir
        folder = filedialog.askdirectory(title="Wybierz folder zapisu plików .md")
        if folder:
            custom_output_dir = Path(folder)
            output_dir_var.set(str(custom_output_dir))

    def start_conversion() -> None:
        if not selected_files:
            append_log("Najpierw wybierz pliki albo folder do konwersji.")
            return

        convert_btn.config(state="disabled", text="Konwertuję...")
        append_log("-" * 50)

        def worker():
            try:
                convert_batch(selected_files, output_dir=custom_output_dir, log_callback=append_log)
            finally:
                root.after(0, lambda: convert_btn.config(state="normal", text="Konwertuj do Markdown"))

        threading.Thread(target=worker, daemon=True).start()

    # --- Układ elementów w oknie ---
    header = tk.Label(
        root,
        text="Konwerter TXT / XLS / PDF -> Markdown",
        font=("Segoe UI", 14, "bold"),
        bg="#0d1117",
        fg="#e6edf3",
    )
    header.pack(pady=(16, 4))

    subtitle = tk.Label(
        root,
        text="Wybierz pojedyncze pliki lub cały folder, a skrypt wygeneruje czyste pliki .md",
        font=("Segoe UI", 9),
        bg="#0d1117",
        fg="#8b949e",
    )
    subtitle.pack(pady=(0, 12))

    # Przyciski wyboru źródła
    btn_frame = tk.Frame(root, bg="#0d1117")
    btn_frame.pack(pady=4)

    btn_style = {
        "font": ("Segoe UI", 10),
        "bg": "#21262d",
        "fg": "#e6edf3",
        "activebackground": "#30363d",
        "activeforeground": "#ffffff",
        "relief": "flat",
        "padx": 14,
        "pady": 6,
        "cursor": "hand2",
    }

    tk.Button(btn_frame, text="Wybierz pliki...", command=choose_files, **btn_style).pack(side="left", padx=6)
    tk.Button(btn_frame, text="Wybierz folder...", command=choose_folder, **btn_style).pack(side="left", padx=6)
    tk.Button(btn_frame, text="Folder zapisu...", command=choose_output_dir, **btn_style).pack(side="left", padx=6)

    # Checkbox podfolderów
    recursive_var = tk.BooleanVar(value=False)
    tk.Checkbutton(
        root,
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
    status_label = tk.Label(root, text="Nie wybrano jeszcze plików", bg="#0d1117", fg="#58a6ff", font=("Segoe UI", 9, "bold"))
    status_label.pack(pady=(4, 0))

    out_label = tk.Label(root, textvariable=output_dir_var, bg="#0d1117", fg="#8b949e", font=("Consolas", 8))
    out_label.pack(pady=(2, 10))

    # Główny przycisk konwersji
    convert_btn = tk.Button(
        root,
        text="Konwertuj do Markdown",
        command=start_conversion,
        font=("Segoe UI", 10, "bold"),
        bg="#238636",
        fg="#ffffff",
        activebackground="#2ea043",
        activeforeground="#ffffff",
        relief="flat",
        padx=20,
        pady=8,
        cursor="hand2",
    )
    convert_btn.pack(pady=(0, 12))

    # Pole logów
    log_box = scrolledtext.ScrolledText(
        root,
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
    log_box.pack(fill="both", expand=True, padx=16, pady=(0, 16))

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
    return parser.parse_args()


def main() -> None:
    args = parse_args()

    # Brak argumentów -> uruchamiamy wygodną aplikację okienkową
    if not args.inputs:
        launch_gui()
        return

    input_paths = [Path(p) for p in args.inputs]
    files_to_convert = collect_files(input_paths, recursive=args.recursive)
    _, errors = convert_batch(files_to_convert, output_dir=args.output)

    if errors > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()