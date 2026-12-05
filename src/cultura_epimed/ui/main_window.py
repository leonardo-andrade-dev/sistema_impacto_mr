import tkinter as tk

from tkinter import ttk
from tkinter import messagebox
from tkinter import filedialog

from pathlib import Path

from PIL import Image, ImageTk

import sys
import time

from cultura_epimed.services.docx_to_excel_converter import (
    DocxToExcelConverter
)
from cultura_epimed.services.folder_service import FolderService
from cultura_epimed.services.merge_service import (
    LinkageCandidate,
    MergeService
)


FILE_TYPE_LABELS = {
    "docx": "Word",
    "xls": "Excel (97-2003)",
    "pdf": "PDF",
    "csv": "CSV",
    "xlsx": "Excel"
}

CONVERSION_OPTIONS = (
    ("docx", "Word para Excel"),
    ("xls", "Excel (97-2003) para Excel (Novo)"),
    ("pdf", "PDF para Excel"),
    ("csv", "Csv para Excel")
)

CONVERSION_SOURCE_LABELS = {
    "docx": "Word (docx)",
    "xls": "Excel (97-2003)",
    "pdf": "PDF",
    "csv": "CSV"
}


class MainWindow:

    def __init__(self):

        self.root = tk.Tk()
        self._is_exiting = False
        self.startup_warnings = []
        try:
            self.app_icon = self._find_app_icon()
            self.root.iconbitmap(str(self.app_icon))
        except (FileNotFoundError, tk.TclError) as ex:
            self.app_icon = None
            self.startup_warnings.append(
                f"Ícone do aplicativo indisponível: {ex}"
            )
        self.splash_started_at = time.monotonic()
        self._create_splash()

        self.base_path = (
            Path(sys.executable).resolve().parent
            if getattr(sys, "frozen", False)
            else Path.cwd()
        )

        self.folder_service = (
            FolderService(
                self.base_path
            )
        )

        self.folder_service.create_folders()

        self.converter = (
            DocxToExcelConverter()
        )

        self.merge_service = (
            MergeService()
        )

        self.selected_conversion_type = None
        self.selected_source_folder = None
        self.selected_files = []
        self.selected_file_count = 0
        self.cultura_xlsx_folder = None
        self.epimed_xlsx_folder = None
        self.progress_value = 0
        self.progress_description = "Processando"

    # ==================================
    # INTERFACE
    # ==================================

    def _find_app_icon(self) -> Path:
        filename = "cultura-epimed.ico"
        search_roots = [
            Path(__file__).resolve().parents[1]
        ]
        bundle_path = getattr(sys, "_MEIPASS", None)
        if bundle_path:
            search_roots.append(Path(bundle_path))
        if getattr(sys, "frozen", False):
            search_roots.append(Path(sys.executable).resolve().parent)

        candidates = [
            root / relative_path / filename
            for root in search_roots
            for relative_path in (
                Path("assets"),
                Path("cultura_epimed") / "assets"
            )
        ]
        for candidate in candidates:
            if candidate.is_file():
                return candidate

        raise FileNotFoundError(
            "Não foi possível encontrar o ícone do aplicativo. "
            "Inclua src\\cultura_epimed\\assets\\cultura-epimed.ico "
            "no pacote do aplicativo."
        )

    def _find_splash_logo(self) -> Path:
        filename = "logo-impacto-mr.png"
        search_roots = [
            Path(__file__).resolve().parents[1]
        ]
        bundle_path = getattr(sys, "_MEIPASS", None)
        if bundle_path:
            search_roots.append(Path(bundle_path))
        if getattr(sys, "frozen", False):
            search_roots.append(Path(sys.executable).resolve().parent)

        candidates = [
            root / relative_path / filename
            for root in search_roots
            for relative_path in (
                Path("assets"),
                Path("cultura_epimed") / "assets"
            )
        ]
        for candidate in candidates:
            if candidate.is_file():
                return candidate

        raise FileNotFoundError(
            "Não foi possível encontrar o logo da tela de abertura. "
            "Inclua src\\cultura_epimed\\assets\\logo-impacto-mr.png "
            "no pacote do aplicativo."
        )

    def _find_main_banner(self) -> Path:
        filename = "banner-conexao.png"
        search_roots = [
            Path(__file__).resolve().parents[1]
        ]
        bundle_path = getattr(sys, "_MEIPASS", None)
        if bundle_path:
            search_roots.append(Path(bundle_path))
        if getattr(sys, "frozen", False):
            search_roots.append(Path(sys.executable).resolve().parent)

        candidates = [
            root / relative_path / filename
            for root in search_roots
            for relative_path in (
                Path("assets"),
                Path("cultura_epimed") / "assets"
            )
        ]
        for candidate in candidates:
            if candidate.is_file():
                return candidate

        raise FileNotFoundError(
            "Não foi possível encontrar o banner da tela principal. "
            "Inclua src\\cultura_epimed\\assets\\banner-conexao.png "
            "no pacote do aplicativo."
        )

    def _create_splash(self):
        self.root.title("Conexão Impacto MR")
        self.root.overrideredirect(True)
        self.root.attributes("-topmost", True)
        self.root.configure(background="#F6F8FC")

        splash = tk.Frame(
            self.root,
            background="#F6F8FC"
        )
        splash.pack(
            fill="both",
            expand=True
        )

        tk.Frame(
            splash,
            height=8,
            background="#403A8D"
        ).pack(
            fill="x"
        )

        try:
            logo = tk.PhotoImage(
                file=str(self._find_splash_logo())
            )
            self.splash_logo = logo.subsample(2, 2)
        except (FileNotFoundError, tk.TclError) as ex:
            self.splash_logo = None
            self.startup_warnings.append(
                f"Imagem do Splash indisponível: {ex}"
            )

        if self.splash_logo is not None:
            tk.Label(
                splash,
                image=self.splash_logo,
                background="#F6F8FC"
            ).pack(
                pady=(16, 2)
            )

        tk.Label(
            splash,
            text="CONEXÃO IMPACTO MR",
            font=("Segoe UI", 13, "bold"),
            foreground="#403A8D",
            background="#F6F8FC"
        ).pack()

        tk.Label(
            splash,
            text=(
                "Preparando o ambiente..."
                if self.splash_logo is not None
                else "Imagem de abertura indisponível; iniciando o sistema."
            ),
            font=("Segoe UI", 10),
            foreground="#626478",
            background="#F6F8FC"
        ).pack(
            pady=(8, 0)
        )

        self.splash_progress = ttk.Progressbar(
            splash,
            mode="indeterminate",
            length=280
        )
        self.splash_progress.pack(
            pady=(14, 22)
        )
        self.splash_progress.start(12)

        width = 800
        height = 500
        x = int(
            (self.root.winfo_screenwidth() - width) / 2
        )
        y = int(
            (self.root.winfo_screenheight() - height) / 2
        )
        self.root.geometry(
            f"{width}x{height}+{x}+{y}"
        )
        self.root.update_idletasks()
        self.root.update()

    def _show_main_window(self):
        self.splash_progress.stop()
        for widget in self.root.winfo_children():
            widget.destroy()

        self.root.overrideredirect(False)
        self.root.attributes("-topmost", False)
        self.root.title("Conexão Impacto MR")
        self.root.geometry("900x650")
        self.root.minsize(800, 550)
        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.exit_application
        )
        self._center_window()
        self.root.state("zoomed")
        self._create_components()
        for warning in self.startup_warnings:
            self.log(f"Aviso na abertura: {warning}")

    def _center_window(self):

        self.root.update_idletasks()

        width = 900
        height = 650

        screen_width = (
            self.root.winfo_screenwidth()
        )

        screen_height = (
            self.root.winfo_screenheight()
        )

        x = int(
            (screen_width / 2)
            - (width / 2)
        )

        y = int(
            (screen_height / 2)
            - (height / 2)
        )

        self.root.geometry(
            f"{width}x{height}+{x}+{y}"
        )

    def _create_components(self):
        background = "#F3F7FB"
        blue = "#0878C5"
        self.root.configure(background=background)

        style = ttk.Style(self.root)
        style.configure(
            "Impacto.Horizontal.TProgressbar",
            background=blue,
            troughcolor="#DCEAF4",
            thickness=10
        )

        shell = tk.Frame(self.root, background=background)
        shell.pack(fill="both", expand=True)

        header = tk.Frame(shell, background=background)
        header.pack(fill="x", padx=32, pady=(16, 10))
        header.grid_columnconfigure(1, weight=1)

        try:
            with Image.open(self._find_splash_logo()) as source:
                logo_image = source.convert("RGBA")
                logo_image.thumbnail((190, 68), Image.Resampling.LANCZOS)
            self.header_logo = ImageTk.PhotoImage(logo_image)
            tk.Label(
                header,
                image=self.header_logo,
                background=background
            ).grid(row=0, column=0, sticky="w")
        except (FileNotFoundError, OSError) as ex:
            self.header_logo = None
            self.startup_warnings.append(
                f"Logo do cabeçalho indisponível: {ex}"
            )
            tk.Label(
                header,
                text="CONEXÃO IMPACTO MR",
                font=("Segoe UI", 13, "bold"),
                foreground="#34317F",
                background=background
            ).grid(row=0, column=0, sticky="w")

        tk.Label(
            header,
            text="Conversão e cruzamento de bases de dados",
            font=("Segoe UI", 10),
            foreground="#52677A",
            background=background
        ).grid(row=0, column=1, sticky="e", padx=18)

        self.btn_exit = tk.Button(
            header,
            text="Sair",
            command=self.exit_application,
            font=("Segoe UI", 9, "bold"),
            foreground=blue,
            background="white",
            activeforeground=blue,
            activebackground="#EAF5FC",
            relief="solid",
            borderwidth=1,
            highlightthickness=0,
            cursor="hand2",
            padx=18,
            pady=6
        )
        self.btn_exit.grid(row=0, column=2, sticky="e")

        content = tk.Frame(
            shell,
            background="white",
            highlightbackground="#D9E7F1",
            highlightthickness=1
        )
        content.pack(
            fill="both",
            expand=True,
            padx=32,
            pady=(0, 12)
        )

        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        banner_width = min(760, screen_width - 160)
        banner_height = min(260, max(150, int(screen_height * 0.25)))
        try:
            with Image.open(self._find_main_banner()) as source:
                banner_image = source.convert("RGB")
                banner_image.thumbnail(
                    (banner_width, banner_height),
                    Image.Resampling.LANCZOS
                )
            self.main_banner = ImageTk.PhotoImage(banner_image)
            tk.Label(
                content,
                image=self.main_banner,
                background="white"
            ).pack(pady=(8, 4))
        except (FileNotFoundError, OSError) as ex:
            self.main_banner = None
            self.startup_warnings.append(
                f"Banner da tela principal indisponível: {ex}"
            )
            tk.Label(
                content,
                text="Sistema para conversão e cruzamento entre bases de dados",
                font=("Segoe UI", 16, "bold"),
                foreground="#07578D",
                background="white",
                wraplength=max(420, screen_width - 180)
            ).pack(pady=(28, 22))

        action_section = tk.Frame(content, background="white")
        action_section.pack(pady=(4, 8))

        tk.Label(
            action_section,
            text="Escolha o que fazer:",
            font=("Segoe UI", 11, "bold"),
            foreground="#173B57",
            background="white"
        ).pack(anchor="w", padx=6, pady=(0, 2))

        actions = tk.Frame(action_section, background="white")
        actions.pack()
        actions.grid_columnconfigure(0, weight=1, uniform="action")
        actions.grid_columnconfigure(1, weight=1, uniform="action")

        self.btn_convert = tk.Button(
            actions,
            text=(
                "Converter arquivos\n"
                "Converta DOCX, XLS, PDF ou CSV para Excel."
            ),
            command=self.open_conversion_dialog,
            font=("Segoe UI", 10, "bold"),
            foreground="white",
            background=blue,
            activeforeground="white",
            activebackground="#0067A9",
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            cursor="hand2",
            justify="center",
            wraplength=280,
            width=40,
            height=5,
            padx=10,
            pady=8
        )
        self.btn_convert.grid(
            row=0,
            column=0,
            sticky="nsew",
            padx=6,
            pady=4
        )

        self.btn_generate = tk.Button(
            actions,
            text=(
                "Gerar base final\n"
                "Cruze as bases e gere o resultado em XLSX."
            ),
            command=self.generate_base,
            font=("Segoe UI", 10, "bold"),
            foreground="white",
            background=blue,
            activeforeground="white",
            activebackground="#0067A9",
            relief="flat",
            borderwidth=0,
            highlightthickness=0,
            cursor="hand2",
            justify="center",
            wraplength=280,
            width=40,
            height=5,
            padx=10,
            pady=8
        )
        self.btn_generate.grid(
            row=0,
            column=1,
            sticky="nsew",
            padx=6,
            pady=4
        )

        self.selected_files_label = tk.Label(
            content,
            text="Nenhuma conversão ou arquivo selecionado.",
            font=("Segoe UI", 9),
            foreground="#52677A",
            background="white",
            anchor="w",
            justify="left",
            wraplength=max(420, screen_width - 150)
        )
        self.selected_files_label.pack(fill="x", padx=28, pady=(0, 8))

        status = tk.Frame(
            content,
            background="#F3F8FC",
            padx=14,
            pady=6
        )
        status.pack(fill="x", padx=22, pady=(0, 8))

        self.progress_label = tk.Label(
            status,
            text="Status",
            font=("Segoe UI", 9, "bold"),
            foreground="#173B57",
            background="#F3F8FC",
            anchor="w"
        )
        self.progress_label.pack(fill="x", pady=(0, 5))

        self.progress = ttk.Progressbar(
            status,
            mode="determinate",
            maximum=100,
            style="Impacto.Horizontal.TProgressbar"
        )
        self.progress.pack(fill="x")

        log_header = tk.Frame(content, background="white")
        log_header.pack(fill="x", padx=22, pady=(2, 2))
        log_header.grid_columnconfigure(1, weight=1)
        tk.Label(
            log_header,
            text="Log de execução",
            font=("Segoe UI", 9, "bold"),
            foreground="#173B57",
            background="white"
        ).grid(row=0, column=0, sticky="w")
        self.destination_label = tk.Label(
            log_header,
            text="",
            font=("Segoe UI", 9),
            foreground="#52677A",
            background="white",
            anchor="e",
            justify="right",
            wraplength=max(400, screen_width - 500)
        )
        self.destination_label.grid(
            row=0,
            column=1,
            sticky="e"
        )

        log_area = tk.Frame(content, background="white")
        log_area.pack(fill="both", expand=True, padx=22, pady=(0, 4))
        self.log_text = tk.Text(
            log_area,
            height=4,
            wrap="word",
            font=("Segoe UI", 9),
            foreground="#35495A",
            background="#FBFCFE",
            relief="flat",
            padx=8,
            pady=6
        )
        scrollbar = ttk.Scrollbar(
            log_area,
            orient="vertical",
            command=self.log_text.yview
        )
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def open_conversion_dialog(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Conversões")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        dialog.configure(background="#F6F8FC")

        header = tk.Frame(
            dialog,
            background="#403A8D",
            padx=24,
            pady=18
        )
        header.pack(fill="x")

        tk.Label(
            header,
            text="Escolha uma conversão",
            font=("Segoe UI", 16, "bold"),
            foreground="white",
            background="#403A8D"
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Selecione o formato dos arquivos de origem.",
            font=("Segoe UI", 10),
            foreground="#E9E7FF",
            background="#403A8D"
        ).pack(anchor="w", pady=(4, 0))

        options = tk.Frame(
            dialog,
            background="#F6F8FC",
            padx=20,
            pady=18
        )
        options.pack(fill="both", expand=True)
        options.grid_columnconfigure(0, weight=1)
        options.grid_columnconfigure(1, weight=1)

        for index, (file_type, label) in enumerate(
            CONVERSION_OPTIONS
        ):
            button = tk.Button(
                options,
                text=label,
                command=lambda selected_type=file_type: (
                    self._confirm_conversion(selected_type, dialog)
                ),
                font=("Segoe UI", 10, "bold"),
                foreground="#302D62",
                background="white",
                activeforeground="#302D62",
                activebackground="#EAE8FA",
                relief="flat",
                borderwidth=0,
                cursor="hand2",
                width=34,
                height=3,
                justify="left",
                anchor="w",
                padx=16
            )
            button.grid(
                row=index // 2,
                column=index % 2,
                sticky="nsew",
                padx=6,
                pady=6
            )

        ttk.Button(
            dialog,
            text="Cancelar",
            command=dialog.destroy
        ).pack(pady=(0, 16))

        dialog.update_idletasks()
        dialog_x = self.root.winfo_rootx() + (
            self.root.winfo_width() - dialog.winfo_width()
        ) // 2
        dialog_y = self.root.winfo_rooty() + (
            self.root.winfo_height() - dialog.winfo_height()
        ) // 2
        dialog.geometry(
            f"+{max(0, dialog_x)}+{max(0, dialog_y)}"
        )
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.grab_set()

    def _confirm_conversion(self, file_type, dialog):
        dialog.grab_release()
        dialog.destroy()

        source_label = CONVERSION_SOURCE_LABELS[file_type]
        confirmed = messagebox.askyesno(
            "Confirmar conversão",
            (
                "Você realmente deseja converter os arquivos de "
                f"{source_label} para Excel (xlsx)?"
            ),
            parent=self.root
        )
        if confirmed:
            self.choose_conversion(file_type)

    # ==================================
    # LOG
    # ==================================

    def log(self, message):

        self.log_text.insert(
            tk.END,
            f"{message}\n"
        )

        self.log_text.see(
            tk.END
        )

        self.root.update()

    def _begin_progress(self, description):
        self.progress_description = description
        self.progress_value = 0
        self.destination_label.configure(text="")
        self.progress.configure(value=0)
        self.progress_label.configure(
            text=f"{description}: 0%"
        )
        self.root.update_idletasks()

    def _update_progress(self, percent):
        self.progress_value = max(
            0,
            min(100, int(percent))
        )
        self.progress.configure(value=self.progress_value)
        self.progress_label.configure(
            text=f"{self.progress_description}: {self.progress_value}%"
        )
        self.root.update_idletasks()

    def _finish_progress(self, successful):
        if successful:
            self._update_progress(100)
            self.progress_label.configure(
                text=f"{self.progress_description}: concluído (100%)"
            )
        else:
            self.progress_label.configure(
                text=(
                    f"{self.progress_description}: interrompido em "
                    f"{self.progress_value}%"
                )
            )
        self.root.update_idletasks()

    # ==================================
    # SELEÇÃO DE ARQUIVOS
    # ==================================

    def choose_conversion(self, file_type):

        self.selected_conversion_type = file_type
        self.selected_source_folder = None
        self.selected_files = []
        self.selected_file_count = 0

        self.select_files()

    def select_files(self):

        if not self.selected_conversion_type:
            return

        file_types = ("docx", "xls", "pdf", "csv")
        ordered_file_types = (
            self.selected_conversion_type,
            *(
                file_type
                for file_type in file_types
                if file_type != self.selected_conversion_type
            )
        )
        selected_files = filedialog.askopenfilenames(
            title=(
                "Selecione um ou mais arquivos "
                f"{FILE_TYPE_LABELS[self.selected_conversion_type]}"
            ),
            initialdir=str(self.base_path),
            filetypes=[
                (
                    f"Arquivos {FILE_TYPE_LABELS[file_type]} "
                    f"(*.{file_type})",
                    f"*.{file_type}"
                )
                for file_type in ordered_file_types
            ] + [
                ("Todos os arquivos", "*.*")
            ]
        )

        if not selected_files:
            self.selected_files_label.configure(
                text="Nenhum arquivo selecionado."
            )
            return

        self.selected_files = [
            Path(file)
            for file in selected_files
        ]
        invalid_files = [
            file
            for file in self.selected_files
            if file.suffix.lower()
            != f".{self.selected_conversion_type}"
        ]
        if invalid_files:
            invalid_names = "\n".join(
                f"- {file.name}"
                for file in invalid_files
            )
            self.selected_files = []
            self.selected_files_label.configure(
                text="Os arquivos selecionados não correspondem ao formato."
            )
            messagebox.showerror(
                "Formato de arquivo incorreto",
                (
                    f"Para esta conversão, selecione somente arquivos "
                    f".{self.selected_conversion_type.upper()}:\n\n"
                    f"{invalid_names}"
                )
            )
            return

        source_folders = {
            file.parent.resolve()
            for file in self.selected_files
        }
        if len(source_folders) > 1:
            self.selected_files = []
            messagebox.showerror(
                "Selecione arquivos de uma pasta",
                "Os arquivos selecionados devem estar na mesma pasta."
            )
            return

        self.selected_source_folder = self.selected_files[0].parent
        self.selected_file_count = len(self.selected_files)
        selected_names = [
            file.name
            for file in self.selected_files[:3]
        ]
        if self.selected_file_count > 3:
            selected_names.append(
                f"e mais {self.selected_file_count - 3}"
            )

        self.selected_files_label.configure(
            text=(
                f"{self.selected_file_count} arquivo(s) "
                f"{FILE_TYPE_LABELS[self.selected_conversion_type]} "
                f"selecionado(s): "
                f"{', '.join(selected_names)}"
            )
        )

        self.log(
            f"{self.selected_file_count} arquivo(s) selecionado(s) "
            f"na pasta {self.selected_source_folder}."
        )

        self.convert_files()

    # ==================================
    # CONVERSÃO
    # ==================================

    def convert_files(self):

        if (
            not self.selected_source_folder
            or not self.selected_files
            or not self.selected_conversion_type
        ):
            messagebox.showwarning(
                "Arquivos não selecionados",
                "Selecione uma conversão e os arquivos antes de processar."
            )
            return

        destination_folder = (
            self.selected_source_folder
            if self.selected_conversion_type == "xls"
            else self.selected_source_folder / "xlsx"
        )

        try:

            self._begin_progress("Convertendo arquivos")

            self.log(
                f"Iniciando conversão de "
                f"{FILE_TYPE_LABELS[self.selected_conversion_type]} para "
                "Excel..."
            )

            total = (
                self.converter.convert(
                    self.selected_source_folder,
                    destination_folder,
                    self.selected_conversion_type,
                    selected_files=self.selected_files,
                    progress_callback=self._update_progress
                )
            )

            self._finish_progress(True)

            self.destination_label.configure(
                text=f"Pasta de destino: {destination_folder}"
            )
            self.log(
                f"{total} arquivo(s) convertido(s) para Excel em "
                f"{destination_folder}."
            )

            if self._is_cultura_folder(self.selected_source_folder):
                self.cultura_xlsx_folder = destination_folder
            else:
                self.epimed_xlsx_folder = destination_folder

            messagebox.showinfo(
                "Conversão Finalizada",
                (
                    f"{total} arquivo(s) convertido(s) para Excel.\n\n"
                    f"Pasta de destino:\n{destination_folder}"
                )
            )

        except Exception as ex:

            self._finish_progress(False)
            self.log(f"Falha na conversão: {ex}")

            messagebox.showerror(
                "Falha na conversão",
                str(ex)
            )

    # ==================================
    # MERGE
    # ==================================

    def generate_base(self):

        messagebox.showinfo(
            "Etapa 1 de 2 — Base A",
            (
                "Selecione agora um ou mais arquivos Excel (.xlsx) "
                "da primeira base."
            )
        )
        cultura_initial_folder = (
            self.cultura_xlsx_folder
            or self.folder_service.culturas
        )
        cultura_files = self._ask_merge_files(
            "Base A",
            cultura_initial_folder
        )
        if not cultura_files:
            return

        if not self._validate_merge_files("Base A", cultura_files):
            return

        try:
            self._begin_progress("Lendo colunas da Base A")
            cultura_columns = self.merge_service.get_cultura_columns(
                cultura_files,
                progress_callback=self._update_progress
            )
            self._finish_progress(True)
        except Exception as ex:
            self._finish_progress(False)
            messagebox.showerror(
                "Não foi possível ler as colunas da Base A",
                str(ex)
            )
            return

        messagebox.showinfo(
            "Etapa 2 de 2 — Base B",
            (
                "Agora selecione um ou mais arquivos Excel (.xlsx) "
                "da segunda base."
            )
        )
        epimed_initial_folder = (
            self.epimed_xlsx_folder
            or self.folder_service.xlsx
        )
        epimed_files = self._ask_merge_files(
            "Base B",
            epimed_initial_folder
        )
        if not epimed_files:
            return

        if not self._validate_merge_files("Base B", epimed_files):
            return

        self.log(
            f"Arquivos selecionados: {len(cultura_files)} da Base A e "
            f"{len(epimed_files)} da Base B."
        )

        try:
            self._begin_progress("Lendo colunas da Base B")
            _, epimed_columns = (
                self.merge_service.get_crossing_columns(
                    cultura_files,
                    epimed_files[0].parent,
                    epimed_files=epimed_files,
                    progress_callback=self._update_progress
                )
            )
            self._finish_progress(True)
        except Exception as ex:
            self._finish_progress(False)
            messagebox.showerror(
                "Não foi possível identificar os campos das bases",
                str(ex)
            )
            return

        column_pairs = self._select_column_pairs(
            cultura_columns,
            epimed_columns
        )
        if not column_pairs:
            return

        match_mode = self._select_match_mode()
        if match_mode is None:
            return

        output_filename = self.merge_service.get_output_filename()
        messagebox.showinfo(
            "Etapa final — Salvar a base",
            (
                "Escolha a pasta onde deseja salvar a base final. "
                f"O arquivo será criado com o nome {output_filename}."
            )
        )
        output_folder = filedialog.askdirectory(
            title="Selecione onde salvar a base final",
            initialdir=str(
                self.folder_service.saida
                if self.folder_service.saida.exists()
                else self.base_path
            ),
            mustexist=True
        )
        if not output_folder:
            return

        try:

            self._begin_progress("Gerando a base final")

            self.log(
                f"Iniciando geração da base em {output_folder}..."
            )

            output_file = (
                self.merge_service.execute(
                    cultura_folder=
                        cultura_files[0].parent,

                    epimed_xlsx_folder=
                        epimed_files[0].parent,

                    output_folder=
                        Path(output_folder),

                    cultura_files=cultura_files,
                    column_pairs=column_pairs,
                    epimed_files=epimed_files,
                    progress_callback=self._update_progress,
                    output_filename=output_filename,
                    match_mode=match_mode,
                    linkage_review_callback=(
                        self._review_linkage_candidates
                        if match_mode == "linkage"
                        else None
                    )
                )
            )

            if output_file is None:
                self._finish_progress(False)
                self.log("Geração cancelada durante a revisão de Linkage.")
                return

            self._finish_progress(True)

            self.destination_label.configure(
                text=f"Arquivo salvo: {output_file}"
            )
            self.log(
                "Base final criada."
            )

            self.log(
                f"Arquivo: {output_file}"
            )

            messagebox.showinfo(
                "Sucesso",
                (
                    "Base final criada com sucesso.\n\n"
                    f"{output_file}"
                )
            )

        except Exception as ex:
            self._finish_progress(False)

            messagebox.showerror(
                "Não foi possível gerar a base",
                str(ex)
            )

    def _validate_merge_files(
        self,
        data_name: str,
        files: list[Path]
    ):
        invalid_files = [
            file
            for file in files
            if not file.is_file()
            or file.suffix.lower() != ".xlsx"
        ]
        if not invalid_files:
            return True

        invalid_names = "\n".join(
            f"- {file.name}"
            for file in invalid_files
        )
        messagebox.showerror(
            "Formato de arquivo incorreto",
            (
                f"Selecione somente arquivos Excel (.xlsx) de "
                f"{data_name}:\n\n"
                f"{invalid_names}"
            )
        )
        return False

    def _ask_merge_files(
        self,
        data_name: str,
        initial_folder: Path
    ):
        files = filedialog.askopenfilenames(
            title=f"Selecione um ou mais arquivos Excel de {data_name}",
            initialdir=str(
                initial_folder
                if initial_folder.exists()
                else self.base_path
            ),
            filetypes=[
                ("Arquivos Excel (*.xlsx)", "*.xlsx"),
                ("Todos os arquivos", "*.*")
            ]
        )
        return [Path(file) for file in files]

    def _is_cultura_folder(
        self,
        folder: Path
    ):
        folder = folder.resolve()
        cultura_folder = self.folder_service.culturas.resolve()

        return (
            folder == cultura_folder
            or cultura_folder in folder.parents
        )

    def _select_column_pairs(
        self,
        cultura_columns: list[str],
        epimed_columns: list[str]
    ):
        dialog = tk.Toplevel(self.root)
        dialog.title("Colunas para cruzamento")
        dialog.transient(self.root)
        dialog.resizable(True, False)

        ttk.Label(
            dialog,
            text=(
                "Marque cada par de colunas que deve ser usado para "
                "identificar os mesmos registros. Adicione uma linha para "
                "cada critério adicional. No modo Linkage, o primeiro par "
                "é usado para sugerir valores; os demais filtros precisam "
                "coincidir exatamente:"
            ),
            wraplength=650
        ).pack(
            padx=16,
            pady=(16, 10)
        )

        rows_frame = ttk.Frame(dialog)
        rows_frame.pack(
            padx=16,
            fill="x"
        )
        headings_frame = ttk.Frame(rows_frame)
        headings_frame.pack(fill="x")
        ttk.Label(headings_frame, text="Usar").grid(
            row=0,
            column=0,
            padx=6,
            pady=4
        )
        ttk.Label(headings_frame, text="Coluna Base A").grid(
            row=0,
            column=1,
            padx=6,
            pady=4
        )
        ttk.Label(headings_frame, text="Coluna Base B").grid(
            row=0,
            column=2,
            padx=6,
            pady=4
        )
        pair_rows_frame = ttk.Frame(rows_frame)
        pair_rows_frame.pack(fill="x")

        rows = []

        def remove_pair(row):
            row["frame"].destroy()
            rows.remove(row)

        def add_pair():
            row_frame = ttk.Frame(pair_rows_frame)
            row_frame.pack(fill="x", pady=2)
            enabled = tk.BooleanVar(value=not rows)
            cultura_column = tk.StringVar()
            epimed_column = tk.StringVar()
            ttk.Checkbutton(
                row_frame,
                variable=enabled
            ).grid(row=0, column=0, padx=6)
            ttk.Combobox(
                row_frame,
                textvariable=cultura_column,
                values=cultura_columns,
                state="readonly",
                width=38
            ).grid(row=0, column=1, padx=6, sticky="ew")
            ttk.Combobox(
                row_frame,
                textvariable=epimed_column,
                values=epimed_columns,
                state="readonly",
                width=38
            ).grid(row=0, column=2, padx=6, sticky="ew")
            row_frame.columnconfigure(1, weight=1)
            row_frame.columnconfigure(2, weight=1)
            row = {
                "frame": row_frame,
                "enabled": enabled,
                "cultura": cultura_column,
                "epimed": epimed_column
            }
            rows.append(row)
            ttk.Button(
                row_frame,
                text="Remover",
                command=lambda selected_row=row: remove_pair(
                    selected_row
                )
            ).grid(row=0, column=3, padx=6)

        add_pair()
        ttk.Button(
            dialog,
            text="Adicionar par de colunas",
            command=add_pair
        ).pack(
            padx=16,
            pady=(8, 4),
            anchor="w"
        )

        result = {"pairs": None}

        def confirm():
            selected_rows = [
                row
                for row in rows
                if row["enabled"].get()
            ]
            if not selected_rows:
                messagebox.showwarning(
                    "Nenhum par selecionado",
                    "Marque ao menos um par de colunas para cruzar.",
                    parent=dialog
                )
                return

            pairs = [
                (row["cultura"].get(), row["epimed"].get())
                for row in selected_rows
            ]
            if any(not cultura or not epimed for cultura, epimed in pairs):
                messagebox.showwarning(
                    "Colunas obrigatórias",
                    (
                        "Escolha uma coluna da Base A e uma coluna da "
                        "Base B para cada par marcado."
                    ),
                    parent=dialog
                )
                return

            cultura_selected = [pair[0] for pair in pairs]
            epimed_selected = [pair[1] for pair in pairs]
            if (
                len(cultura_selected) != len(set(cultura_selected))
                or len(epimed_selected) != len(set(epimed_selected))
            ):
                messagebox.showwarning(
                    "Coluna repetida",
                    (
                        "Cada coluna pode aparecer uma única vez entre "
                        "os pares selecionados."
                    ),
                    parent=dialog
                )
                return

            result["pairs"] = pairs
            dialog.destroy()

        def cancel():
            dialog.destroy()

        buttons = ttk.Frame(dialog)
        buttons.pack(
            padx=16,
            pady=(12, 16)
        )
        ttk.Button(
            buttons,
            text="Continuar",
            command=confirm
        ).pack(
            side="left",
            padx=5
        )
        ttk.Button(
            buttons,
            text="Cancelar",
            command=cancel
        ).pack(
            side="left",
            padx=5
        )

        dialog.update_idletasks()
        dialog_x = self.root.winfo_rootx() + (
            self.root.winfo_width() - dialog.winfo_width()
        ) // 2
        dialog_y = self.root.winfo_rooty() + (
            self.root.winfo_height() - dialog.winfo_height()
        ) // 2
        dialog.geometry(
            f"+{max(0, dialog_x)}+{max(0, dialog_y)}"
        )

        dialog.protocol("WM_DELETE_WINDOW", cancel)
        dialog.grab_set()
        self.root.wait_window(dialog)

        return result["pairs"]

    def _select_match_mode(self):
        response = messagebox.askyesnocancel(
            "Modo de cruzamento",
            (
                "Como deseja comparar os registros?\n\n"
                "Sim — Linkage: sugere valores semelhantes para revisão "
                "manual no aplicativo.\n"
                "Não — Exato: usa apenas valores iguais após normalização."
            ),
            parent=self.root,
            default=messagebox.NO
        )
        if response is True:
            return "linkage"
        if response is False:
            return "exact"
        return None

    def _review_linkage_candidates(
        self,
        candidates: list[LinkageCandidate]
    ) -> list[LinkageCandidate] | None:
        if not candidates:
            messagebox.showinfo(
                "Revisão de Linkage",
                (
                    "Nenhum candidato aproximado atingiu o score mínimo. "
                    "O cruzamento seguirá somente com correspondências "
                    "exatas."
                ),
                parent=self.root
            )
            return []

        dialog = tk.Toplevel(self.root)
        dialog.title("Revisão manual de Linkage")
        dialog.transient(self.root)
        dialog.geometry("1050x560")
        dialog.minsize(800, 400)

        ttk.Label(
            dialog,
            text=(
                "Marque a caixa das sugestões que deseja aprovar. Só uma "
                "sugestão pode ser aprovada por registro da Base B."
            ),
            wraplength=980
        ).pack(
            padx=16,
            pady=(16, 10),
            anchor="w"
        )

        list_frame = ttk.Frame(dialog)
        list_frame.pack(
            padx=16,
            pady=6,
            fill="both",
            expand=True
        )
        canvas = tk.Canvas(list_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(
            list_frame,
            orient="vertical",
            command=canvas.yview
        )
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        rows_frame = ttk.Frame(canvas)
        rows_window = canvas.create_window(
            (0, 0),
            window=rows_frame,
            anchor="nw"
        )

        def update_scroll_region(event):
            canvas.configure(
                scrollregion=(0, 0, event.width, event.height)
            )

        rows_frame.bind(
            "<Configure>",
            update_scroll_region
        )
        canvas.bind(
            "<Configure>",
            lambda event: canvas.itemconfigure(
                rows_window,
                width=event.width
            )
        )

        headers = (
            ("Aprovar", 10),
            ("Aba", 16),
            ("Valor Base B", 30),
            ("Sugestão Base A", 30),
            ("Outros critérios", 34),
            ("Score", 8)
        )
        for column_index, (heading, width) in enumerate(headers):
            ttk.Label(
                rows_frame,
                text=heading,
                width=width
            ).grid(
                row=0,
                column=column_index,
                padx=4,
                pady=4,
                sticky="w"
            )

        approval_flags = []
        for index, candidate in enumerate(candidates):
            approved = tk.BooleanVar(value=False)
            approval_flags.append(approved)
            row_index = index + 1
            ttk.Checkbutton(
                rows_frame,
                variable=approved,
                command=lambda selected_index=index: update_candidate(
                    selected_index
                )
            ).grid(
                row=row_index,
                column=0,
                padx=4,
                pady=2
            )
            additional_context = " | ".join(
                (
                    f"{cultura_column}: {cultura_value} / "
                    f"{epimed_column}: {epimed_value}"
                )
                for (
                    cultura_column,
                    cultura_value,
                    epimed_column,
                    epimed_value
                ) in candidate.additional_values
            )
            values = (
                (candidate.group_name, 16),
                (candidate.epimed_name, 30),
                (candidate.cultura_name, 30),
                (additional_context, 34),
                (f"{candidate.score:.1f}%", 8)
            )
            for column_index, (value, width) in enumerate(
                values,
                start=1
            ):
                ttk.Label(
                    rows_frame,
                    text=value,
                    width=width,
                    anchor="w"
                ).grid(
                    row=row_index,
                    column=column_index,
                    padx=4,
                    pady=2,
                    sticky="w"
                )

        result = {"approved": None}
        selection_status = tk.StringVar()

        def update_selection_status():
            approved_count = sum(flag.get() for flag in approval_flags)
            selection_status.set(
                f"Sugestões aprovadas: {approved_count}"
            )

        def update_candidate(index):
            if approval_flags[index].get():
                candidate = candidates[index]
                candidate_key = (
                    candidate.group_index,
                    candidate.epimed_key
                )
                conflicting = any(
                    other_index != index
                    and flag.get()
                    and (
                        candidates[other_index].group_index,
                        candidates[other_index].epimed_key
                    ) == candidate_key
                    for other_index, flag in enumerate(approval_flags)
                )
                if conflicting:
                    approval_flags[index].set(False)
                    messagebox.showwarning(
                        "Sugestão já aprovada",
                        (
                            "Só é permitido aprovar uma sugestão por "
                            "registro da Base B."
                        ),
                        parent=dialog
                    )
            update_selection_status()

        def confirm():
            approved = [
                candidate
                for candidate, flag in zip(candidates, approval_flags)
                if flag.get()
            ]
            if not approved and not messagebox.askyesno(
                "Nenhuma sugestão aprovada",
                (
                    "Nenhuma sugestão foi aprovada. O cruzamento seguirá "
                    "somente com correspondências exatas. Deseja continuar?"
                ),
                parent=dialog
            ):
                return

            result["approved"] = approved
            dialog.destroy()

        def cancel():
            dialog.destroy()

        status_label = ttk.Label(
            dialog,
            textvariable=selection_status
        )
        status_label.pack(
            padx=16,
            pady=(4, 0),
            anchor="w"
        )
        update_selection_status()

        buttons = ttk.Frame(dialog)
        buttons.pack(
            padx=16,
            pady=(8, 16),
            fill="x"
        )
        ttk.Button(
            buttons,
            text="Concluir revisão",
            command=confirm
        ).pack(side="right", padx=(6, 0))
        ttk.Button(
            buttons,
            text="Cancelar cruzamento",
            command=cancel
        ).pack(side="right", padx=6)

        dialog.protocol("WM_DELETE_WINDOW", cancel)
        dialog.grab_set()
        self.root.wait_window(dialog)
        return result["approved"]

    def exit_application(self):

        if self._is_exiting:
            return

        resposta = messagebox.askyesno(
            "Sair",
            "Deseja encerrar o sistema?",
            parent=self.root
        )

        if resposta:
            self._is_exiting = True
            self.root.quit()
            self.root.destroy()

    # ==================================
    # EXECUÇÃO
    # ==================================

    def run(self):

        minimum_splash_duration_ms = 7000
        elapsed_ms = int(
            (time.monotonic() - self.splash_started_at) * 1000
        )
        self.root.after(
            max(0, minimum_splash_duration_ms - elapsed_ms),
            self._show_main_window
        )
        self.root.mainloop()