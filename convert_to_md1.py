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
# APLIKACJA OKIENKOWA (TKINTER GUI) + MASKOTKA ANIME
# =============================================================================

def draw_anime_girl(canvas, mood: str = "idle") -> None:
    """
    Rysuje stylizowaną maskotkę chibi-anime w kocich słuchawkach na tk.Canvas.
    Obsługiwane nastroje (mood): 'idle', 'working', 'happy', 'error'.
    """
    canvas.delete("all")

    # Kolory dopasowane do motywu GitHub Dark
    hair_main = "#f472b6"       # Pastelowy róż (włosy)
    hair_dark = "#db2777"       # Ciemniejszy róż (cienie / kucyki)
    hair_light = "#fbcfe8"      # Refleksy na włosach
    skin = "#ffe0bd"            # Twarz
    skin_shadow = "#f3c79b"     # Szyja / obrys
    eye_dark = "#1f6feb"        # Tęczówka (GitHub Blue)
    eye_light = "#58a6ff"       # Rozjaśnienie oka
    hoodie = "#21262d"          # Bluza
    hoodie_border = "#30363d"   # Krawędź bluzy / słuchawki
    accent = "#58a6ff"          # Akcenty (sznurki, uszka, gumki)

    # --- 1. Tylne włosy i dwa kucyki (twintails) ---
    canvas.create_oval(22, 96, 74, 224, fill=hair_dark, outline="")
    canvas.create_oval(136, 96, 188, 224, fill=hair_dark, outline="")
    canvas.create_oval(48, 46, 162, 178, fill=hair_main, outline="")

    # Gumki do włosów
    canvas.create_oval(46, 90, 62, 106, fill=accent, outline=hoodie_border, width=2)
    canvas.create_oval(148, 90, 164, 106, fill=accent, outline=hoodie_border, width=2)

    # --- 2. Kocie słuchawki ---
    # Pałąk
    canvas.create_arc(46, 34, 164, 152, start=12, extent=156, style="arc", outline=hoodie_border, width=7)
    # Lewe kocie ucho
    canvas.create_polygon(50, 66, 58, 22, 86, 48, fill=hoodie_border, outline=hoodie, width=2)
    canvas.create_polygon(56, 58, 62, 33, 79, 49, fill=accent, outline="")
    # Prawe kocie ucho
    canvas.create_polygon(160, 66, 152, 22, 124, 48, fill=hoodie_border, outline=hoodie, width=2)
    canvas.create_polygon(154, 58, 148, 33, 131, 49, fill=accent, outline="")

    # --- 3. Bluza i szyja ---
    canvas.create_polygon(46, 252, 58, 186, 152, 186, 164, 252, fill=hoodie, outline=hoodie_border, width=2)
    canvas.create_oval(82, 178, 128, 206, fill="#161b22", outline=hoodie_border, width=2)
    # Sznurki od bluzy
    canvas.create_line(94, 198, 92, 232, fill=accent, width=2)
    canvas.create_line(116, 198, 118, 232, fill=accent, width=2)
    canvas.create_oval(89, 230, 95, 236, fill=accent, outline="")
    canvas.create_oval(115, 230, 121, 236, fill=accent, outline="")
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
    canvas.create_line(105, 48, 109, 28, 123, 24, smooth=True, fill=hair_main, width=4)

    # Dodatkowe efekty (gwiazdki / kropelka potu)
    if mood == "happy":
        canvas.create_text(34, 48, text="✦", fill="#facc15", font=("Segoe UI", 14, "bold"))
        canvas.create_text(178, 56, text="✦", fill=accent, font=("Segoe UI", 12, "bold"))
    elif mood == "working":
        canvas.create_text(176, 44, text="⚡", fill="#facc15", font=("Segoe UI", 13))
    elif mood == "error":
        canvas.create_text(162, 82, text="💧", fill=accent, font=("Segoe UI", 12))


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
            "Czysty Markdown to\npodstawa, Senpai!",
            "Python + Anime =\n+100 do produktywności!",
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

    # Główny przycisk konwersji
    convert_btn = tk.Button(
        left_panel,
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
        text="MD-chan v1.0",
        font=("Consolas", 10, "bold"),
        bg="#161b22",
        fg="#f472b6",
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