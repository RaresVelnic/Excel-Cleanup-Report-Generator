from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

from excel_cleanup_report import __version__
from excel_cleanup_report.cleaner import clean_data
from excel_cleanup_report.loader import load_input_file
from excel_cleanup_report.reporter import write_report


BRAND_BLUE = "#0D2E59"
BRAND_TEAL = "#0FA7A0"
BRAND_CHARCOAL = "#2B2F33"
BACKGROUND = "#F7F9FB"
WHITE = "#FFFFFF"
MUTED_TEXT = "#5F6B76"
BORDER = "#E4EAF0"


class ExcelCleanupApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()

        self.title("Excel Cleanup & Report Generator")
        self.geometry("900x680")
        self.minsize(780, 560)
        self.configure(bg=BACKGROUND)

        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()

        self.logo_image = None

        self._configure_styles()
        self._build_ui()

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure(
            "TFrame",
            background=BACKGROUND,
        )

        style.configure(
            "TLabel",
            background=BACKGROUND,
            foreground=BRAND_CHARCOAL,
            font=("Segoe UI", 10),
        )

        style.configure(
            "Header.TLabel",
            background=BACKGROUND,
            foreground=BRAND_BLUE,
            font=("Segoe UI", 21, "bold"),
        )

        style.configure(
            "Subheader.TLabel",
            background=BACKGROUND,
            foreground=MUTED_TEXT,
            font=("Segoe UI", 10),
        )

        style.configure(
            "SectionTitle.TLabel",
            background=WHITE,
            foreground=BRAND_BLUE,
            font=("Segoe UI", 12, "bold"),
        )

        style.configure(
            "FieldLabel.TLabel",
            background=WHITE,
            foreground=BRAND_CHARCOAL,
            font=("Segoe UI", 10, "bold"),
        )

        style.configure(
            "Accent.TButton",
            background=BRAND_TEAL,
            foreground=WHITE,
            font=("Segoe UI", 10, "bold"),
            padding=(18, 10),
            borderwidth=0,
            focusthickness=0,
            focuscolor=BRAND_TEAL,
        )

        style.map(
            "Accent.TButton",
            background=[
                ("active", "#0B8F89"),
                ("pressed", "#08756F"),
            ],
            foreground=[
                ("active", WHITE),
                ("pressed", WHITE),
            ],
        )

        style.configure(
            "Secondary.TButton",
            background=BRAND_BLUE,
            foreground=WHITE,
            font=("Segoe UI", 9, "bold"),
            padding=(12, 8),
            borderwidth=0,
            focusthickness=0,
            focuscolor=BRAND_BLUE,
        )

        style.map(
            "Secondary.TButton",
            background=[
                ("active", "#092344"),
                ("pressed", "#061A33"),
            ],
            foreground=[
                ("active", WHITE),
                ("pressed", WHITE),
            ],
        )

        style.configure(
            "TEntry",
            padding=(10, 7),
            fieldbackground=WHITE,
            foreground=BRAND_CHARCOAL,
            bordercolor="#D9E1E8",
            lightcolor="#D9E1E8",
            darkcolor="#D9E1E8",
            font=("Segoe UI", 10),
        )

        style.configure(
            "Vertical.TScrollbar",
            gripcount=0,
            background="#D8E6F2",
            darkcolor="#D8E6F2",
            lightcolor="#D8E6F2",
            troughcolor=BACKGROUND,
            bordercolor=BACKGROUND,
            arrowcolor=BRAND_BLUE,
            relief="flat",
            width=10,
        )

        style.map(
            "Vertical.TScrollbar",
            background=[
                ("active", BRAND_TEAL),
                ("pressed", BRAND_TEAL),
            ],
            arrowcolor=[
                ("active", WHITE),
                ("pressed", WHITE),
            ],
        )

    def _build_ui(self) -> None:
        container = tk.Frame(self, bg=BACKGROUND)
        container.pack(fill="both", expand=True)

        canvas = tk.Canvas(
            container,
            bg=BACKGROUND,
            highlightthickness=0,
            bd=0,
        )
        canvas.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(
            container,
            orient="vertical",
            command=canvas.yview,
            style="Vertical.TScrollbar",
        )
        scrollbar.pack(side="right", fill="y", padx=(0, 4), pady=8)

        canvas.configure(yscrollcommand=scrollbar.set)

        main_frame = ttk.Frame(canvas, padding=(34, 24, 34, 24))
        canvas_window = canvas.create_window(
            (0, 0),
            window=main_frame,
            anchor="nw",
        )

        def update_scroll_region(event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def resize_canvas_window(event) -> None:
            canvas.itemconfigure(canvas_window, width=event.width)

        def on_mousewheel(event) -> None:
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        main_frame.bind("<Configure>", update_scroll_region)
        canvas.bind("<Configure>", resize_canvas_window)
        canvas.bind_all("<MouseWheel>", on_mousewheel)

        self._build_header(main_frame)
        self._build_file_section(main_frame)
        self._build_action_section(main_frame)
        self._build_summary_section(main_frame)
        self._build_footer(main_frame)

    def _build_header(self, parent: ttk.Frame) -> None:
        header = tk.Frame(parent, bg=BACKGROUND)
        header.pack(fill="x", pady=(0, 22))

        logo_path = self._get_project_root() / "assets" / "full_logo_transparent.png"

        if logo_path.exists():
            image = Image.open(logo_path)
            image.thumbnail((500, 170))
            self.logo_image = ImageTk.PhotoImage(image)

            logo_label = tk.Label(
                header,
                image=self.logo_image,
                bg=BACKGROUND,
                borderwidth=0,
            )
            logo_label.pack(anchor="center", pady=(0, 10))
        else:
            ttk.Label(
                header,
                text="Velnic Automation",
                style="Header.TLabel",
            ).pack(anchor="center")

        ttk.Label(
            header,
            text="Excel Cleanup & Report Generator",
            style="Header.TLabel",
        ).pack(anchor="center")

        ttk.Label(
            header,
            text="Clean messy Excel/CSV exports and generate professional Excel reports locally.",
            style="Subheader.TLabel",
        ).pack(anchor="center", pady=(6, 0))

    def _build_file_section(self, parent: ttk.Frame) -> None:
        card = tk.Frame(
            parent,
            bg=WHITE,
            padx=26,
            pady=22,
            highlightbackground=BORDER,
            highlightthickness=1,
        )
        card.pack(fill="x", pady=(0, 18))

        ttk.Label(
            card,
            text="Input and Output Files",
            style="SectionTitle.TLabel",
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 16))

        ttk.Label(
            card,
            text="Input file",
            style="FieldLabel.TLabel",
        ).grid(row=1, column=0, sticky="w", pady=(0, 6))

        input_entry = ttk.Entry(card, textvariable=self.input_path)
        input_entry.grid(
            row=2,
            column=0,
            columnspan=2,
            sticky="ew",
            padx=(0, 10),
            pady=(0, 14),
        )

        ttk.Button(
            card,
            text="Browse",
            style="Secondary.TButton",
            command=self._select_input_file,
        ).grid(row=2, column=2, sticky="ew", pady=(0, 14))

        ttk.Label(
            card,
            text="Output report",
            style="FieldLabel.TLabel",
        ).grid(row=3, column=0, sticky="w", pady=(0, 6))

        output_entry = ttk.Entry(card, textvariable=self.output_path)
        output_entry.grid(
            row=4,
            column=0,
            columnspan=2,
            sticky="ew",
            padx=(0, 10),
            pady=(0, 2),
        )

        ttk.Button(
            card,
            text="Save As",
            style="Secondary.TButton",
            command=self._select_output_file,
        ).grid(row=4, column=2, sticky="ew", pady=(0, 2))

        card.columnconfigure(0, weight=1)
        card.columnconfigure(1, weight=1)

    def _build_action_section(self, parent: ttk.Frame) -> None:
        action_card = tk.Frame(
            parent,
            bg=BRAND_BLUE,
            padx=26,
            pady=20,
            highlightthickness=0,
        )
        action_card.pack(fill="x", pady=(0, 18))

        left = tk.Frame(action_card, bg=BRAND_BLUE)
        left.pack(side="left", fill="x", expand=True)

        tk.Label(
            left,
            text="Ready to clean your spreadsheet?",
            bg=BRAND_BLUE,
            fg=WHITE,
            font=("Segoe UI", 13, "bold"),
        ).pack(anchor="w")

        tk.Label(
            left,
            text="The file will be processed locally and converted into a structured Excel report.",
            bg=BRAND_BLUE,
            fg="#D8E6F2",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(4, 0))

        ttk.Button(
            action_card,
            text="Generate Report",
            style="Accent.TButton",
            command=self._generate_report,
        ).pack(side="right", padx=(18, 0))

    def _build_summary_section(self, parent: ttk.Frame) -> None:
        card = tk.Frame(
            parent,
            bg=WHITE,
            padx=26,
            pady=22,
            highlightbackground=BORDER,
            highlightthickness=1,
        )
        card.pack(fill="both", expand=True, pady=(0, 18))

        ttk.Label(
            card,
            text="Processing Summary",
            style="SectionTitle.TLabel",
        ).pack(anchor="w", pady=(0, 12))

        self.summary_text = tk.Text(
            card,
            height=11,
            bg="#F4F7FA",
            fg=BRAND_CHARCOAL,
            insertbackground=BRAND_CHARCOAL,
            font=("Consolas", 10),
            relief="flat",
            bd=0,
            padx=14,
            pady=12,
            wrap="word",
        )
        self.summary_text.pack(fill="both", expand=True)

        self._set_summary_text(
            "Select an input file and output path, then generate the report."
        )

    def _build_footer(self, parent: ttk.Frame) -> None:
        footer = tk.Frame(parent, bg=BACKGROUND)
        footer.pack(fill="x", pady=(0, 4))

        tk.Label(
            footer,
            text=f"Version {__version__}",
            bg=BACKGROUND,
            fg="#6A7580",
            font=("Segoe UI", 9),
        ).pack(anchor="center")

        tk.Label(
            footer,
            text="Local-first tool • Files are processed on your machine • Velnic Automation",
            bg=BACKGROUND,
            fg="#6A7580",
            font=("Segoe UI", 9),
        ).pack(anchor="center", pady=(2, 0))

    def _select_input_file(self) -> None:
        selected_file = filedialog.askopenfilename(
            title="Select input file",
            filetypes=[
                ("Spreadsheet files", "*.csv *.xlsx"),
                ("CSV files", "*.csv"),
                ("Excel files", "*.xlsx"),
                ("All files", "*.*"),
            ],
        )

        if selected_file:
            self.input_path.set(selected_file)

            input_file = Path(selected_file)
            default_output = (
                input_file.parent / "output" / f"{input_file.stem}_cleaned_report.xlsx"
            )
            self.output_path.set(str(default_output))

    def _select_output_file(self) -> None:
        selected_file = filedialog.asksaveasfilename(
            title="Save report as",
            defaultextension=".xlsx",
            filetypes=[
                ("Excel workbook", "*.xlsx"),
            ],
        )

        if selected_file:
            self.output_path.set(selected_file)

    def _generate_report(self) -> None:
        input_path = Path(self.input_path.get())
        output_path = Path(self.output_path.get())

        if not self.input_path.get().strip():
            messagebox.showerror("Missing input file", "Please select an input file.")
            return

        if not self.output_path.get().strip():
            messagebox.showerror("Missing output file", "Please choose an output path.")
            return

        try:
            dataframe = load_input_file(input_path)
            result = clean_data(dataframe)

            write_report(
                output_path=output_path,
                cleaned_data=result.cleaned_data,
                issues=result.issues,
                summary=result.summary,
                input_path=input_path,
                tool_version=__version__,
            )

            summary = result.summary

            self._set_summary_text(
                "Processing completed successfully.\n\n"
                f"Input file: {input_path}\n"
                f"Output file: {output_path}\n\n"
                f"Rows loaded: {summary['input_rows']}\n"
                f"Rows after cleaning: {summary['cleaned_rows']}\n"
                f"Duplicates removed: {summary['duplicates_removed']}\n"
                f"Rows with issues: {summary['rows_with_issues']}\n"
                f"Total amount: {summary['total_amount']:.2f}\n\n"
                "Generated workbook sheets:\n"
                "- Cleaned Data\n"
                "- Summary\n"
                "- Issues Found\n"
                "- Metadata"
            )

            messagebox.showinfo(
                "Report created",
                f"The Excel report was created successfully:\n\n{output_path}",
            )

        except Exception as error:
            messagebox.showerror("Processing failed", str(error))
            self._set_summary_text(f"Processing failed:\n\n{error}")

    def _set_summary_text(self, text: str) -> None:
        self.summary_text.configure(state="normal")
        self.summary_text.delete("1.0", tk.END)
        self.summary_text.insert(tk.END, text)
        self.summary_text.configure(state="disabled")

    def _get_project_root(self) -> Path:
        return Path(__file__).resolve().parents[2]


def main() -> None:
    app = ExcelCleanupApp()
    app.mainloop()


if __name__ == "__main__":
    main()