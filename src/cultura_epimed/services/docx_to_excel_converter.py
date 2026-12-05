import csv
from collections.abc import Callable
from dataclasses import dataclass
import io
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile

import pandas as pd
from PIL import Image
from docx import Document
from docx.oxml.ns import qn

from cultura_epimed.services.pdf_to_excel_converter import (
    PdfToExcelConverter
)


@dataclass(frozen=True)
class _OCRWord:
    text: str
    left: int
    top: int
    width: int
    height: int
    confidence: float


@dataclass(frozen=True)
class _OCRTableRow:
    image_index: int
    patient: str
    attendance: str
    center_y: float
    height: int
    boundary: float
    attendance_left: int


class DocxToExcelConverter:

    def __init__(self):
        self.pdf_converter = PdfToExcelConverter()

    def convert(
        self,
        source_folder: Path,
        destination_folder: Path,
        file_type: str = "docx",
        selected_files: list[Path] | None = None,
        progress_callback: Callable[[int], None] | None = None
    ):

        file_type = file_type.lower().lstrip(".")

        converters = {
            "docx": self._convert_docx_file,
            "xls": self._convert_xls_file,
            "pdf": self._convert_pdf_file,
            "csv": self._convert_csv_file
        }

        if file_type not in converters:
            raise ValueError(
                f"Formato de origem não suportado: .{file_type}"
            )

        if selected_files is None:
            files = sorted(
                file
                for file in source_folder.iterdir()
                if file.is_file()
                and file.suffix.lower() == f".{file_type}"
            )
        else:
            files = sorted(
                {
                    Path(file)
                    for file in selected_files
                },
                key=lambda file: file.name.casefold()
            )
            invalid_files = [
                file
                for file in files
                if not file.is_file()
                or file.suffix.lower() != f".{file_type}"
            ]
            if invalid_files:
                invalid_names = "\n".join(
                    f"- {file.name}"
                    for file in invalid_files
                )
                raise ValueError(
                    f"Selecione somente arquivos .{file_type.upper()}:\n"
                    f"{invalid_names}"
                )

        if not files:
            if selected_files is not None:
                raise ValueError(
                    f"Nenhum arquivo .{file_type.upper()} foi selecionado."
                )
            raise ValueError(
                f"Nenhum arquivo .{file_type.upper()} encontrado na pasta "
                f"selecionada:\n{source_folder}\n\n"
                "Confira se selecionou a pasta correta e se os arquivos "
                "estão diretamente nela."
            )

        destination_folder.mkdir(
            parents=True,
            exist_ok=True
        )

        converted_count = 0
        errors = []
        converted_files = []

        for index, source_file in enumerate(files, start=1):

            try:

                converters[file_type](
                    source_file,
                    destination_folder
                )

                converted_count += 1
                converted_files.append(source_file)

            except Exception as ex:
                errors.append(
                    f"- {source_file.name}: {ex}"
                )

            if progress_callback is not None:
                progress_callback(
                    round(index * 100 / len(files))
                )

        if file_type == "docx" and converted_files:
            errors.extend(
                self._repair_headerless_docx_files(
                    converted_files,
                    destination_folder
                )
            )

        if errors:
            raise RuntimeError(
                f"{converted_count} de {len(files)} arquivo(s) "
                f"convertido(s) para XLSX em:\n{destination_folder}\n\n"
                "Falhas encontradas:\n"
                + "\n".join(errors)
            )

        return converted_count

    def _repair_headerless_docx_files(
        self,
        source_files: list[Path],
        destination_folder: Path
    ):
        schemas = []
        headerless_files = []
        errors = []

        for source_file in source_files:
            output_file = (
                destination_folder /
                f"{source_file.stem}.xlsx"
            )
            try:
                dataframe = pd.read_excel(
                    output_file,
                    engine="openpyxl"
                )
            except Exception as ex:
                errors.append(
                    f"- {source_file.name}: não foi possível verificar "
                    f"o cabeçalho do XLSX convertido: {ex}"
                )
                continue

            columns = [
                str(column).strip()
                for column in dataframe.columns
            ]
            if self._header_looks_like_data(columns):
                headerless_files.append(source_file)
            else:
                schemas.append(columns)

        if not headerless_files:
            return errors

        if not schemas or any(
            schema != schemas[0]
            for schema in schemas[1:]
        ):
            for source_file in headerless_files:
                errors.append(
                    f"- {source_file.name}: não foi possível inferir "
                    "o cabeçalho com segurança; os outros arquivos "
                    "convertidos não apresentam um esquema único."
                )
            return errors

        reference_columns = schemas[0]
        for source_file in headerless_files:
            try:
                self._convert_docx_file(
                    source_file,
                    destination_folder,
                    header_columns=reference_columns
                )
            except Exception as ex:
                errors.append(
                    f"- {source_file.name}: não foi possível inserir "
                    f"o cabeçalho inferido: {ex}"
                )

        return errors

    @staticmethod
    def _header_looks_like_data(columns: list[str]):
        numeric_labels = sum(
            bool(
                re.fullmatch(
                    r"\d+(?:[.,]\d+)?",
                    column
                )
            )
            for column in columns
        )
        date_labels = sum(
            bool(
                re.search(
                    r"\d{1,2}[/-]\d{1,2}[/-]\d{2,4}",
                    column
                )
            )
            for column in columns
        )
        return numeric_labels >= 2 or date_labels > 0

    def _convert_docx_file(
        self,
        docx_file: Path,
        destination_folder: Path,
        header_columns: list[str] | None = None
    ):

        document = Document(
            docx_file
        )

        data = []

        if document.tables:
            table = document.tables[0]

            for row in table.rows:

                row_data = []

                for cell in row.cells:

                    row_data.append(
                        cell.text.strip()
                    )

                if any(
                    value.strip()
                    for value in row_data
                ):

                    data.append(
                        row_data
                    )

        if not data:
            self._convert_docx_images(
                document,
                docx_file,
                destination_folder
            )
            return

        max_columns = max(
            len(row)
            for row in data
        )

        normalized_rows = []

        for row in data:

            row = row + (
                [""] *
                (max_columns - len(row))
            )

            normalized_rows.append(
                row
            )

        header = normalized_rows[0]

        rows = normalized_rows[1:]

        if header_columns is not None:
            first_data_row = [
                value.strip()
                for value in data[0]
            ]
            if not self._header_looks_like_data(first_data_row):
                raise ValueError(
                    "a primeira linha do documento não parece conter "
                    "dados para receber o cabeçalho inferido"
                )
            if len(first_data_row) != len(header_columns):
                raise ValueError(
                    f"a primeira linha possui {len(first_data_row)} colunas, "
                    f"mas o esquema de referência possui "
                    f"{len(header_columns)}"
                )

            leading_blank_columns = 0
            for row in rows:
                if not any(row):
                    continue
                leading_blank_columns = next(
                    (
                        index
                        for index, value in enumerate(row)
                        if value.strip()
                    ),
                    0
                )
                break

            rows = [
                first_data_row
            ] + [
                row[
                    leading_blank_columns:
                    leading_blank_columns + len(header_columns)
                ]
                for row in rows
            ]
            header = header_columns.copy()
        else:
            while header and not header[-1].strip():
                header.pop()

            leading_blank_columns = 0

            if len(header) < max_columns:

                for row in rows:

                    if not any(row):
                        continue

                    leading_blank_columns = next(
                        (
                            index
                            for index, value in enumerate(row)
                            if value.strip()
                        ),
                        0
                    )

                    break

            if leading_blank_columns > 0:
                rows = [
                    row[
                        leading_blank_columns:
                        leading_blank_columns + len(header)
                    ]
                    for row in rows
                ]

            header = [
                value.strip()
                or f"Coluna_{index + 1}"
                for index, value in enumerate(header)
            ]

        df = pd.DataFrame(
            rows,
            columns=header
        )

        # Remove colunas totalmente vazias
        df = df.dropna(
            axis=1,
            how="all"
        )

        # Remove colunas "Unnamed"
        df = df.loc[
            :,
            ~df.columns.astype(str)
            .str.contains(
                "^Unnamed",
                na=False
            )
        ]

        # Remove colunas vazias
        df = df.loc[
            :,
            df.columns.astype(str)
            .str.strip()
            != ""
        ]

        output_file = (
            destination_folder /
            f"{docx_file.stem}.xlsx"
        )

        df.to_excel(
            output_file,
            index=False,
            engine="openpyxl"
        )

    def _convert_docx_images(
        self,
        document,
        docx_file: Path,
        destination_folder: Path
    ):
        image_nodes = document.part.element.xpath(".//a:blip")
        if not image_nodes:
            raise ValueError(
                "o documento não contém tabela com texto nem imagens "
                "para OCR"
            )

        tesseract, language = self._get_ocr_configuration()
        image_words = []
        patient_rows = None

        with tempfile.TemporaryDirectory(
            prefix="cultura_epimed_ocr_"
        ) as temporary_folder:
            image_paths = []
            for image_index, image_node in enumerate(image_nodes, start=1):
                relationship_id = image_node.get(qn("r:embed"))
                if not relationship_id:
                    raise ValueError(
                        f"a imagem {image_index} está vinculada "
                        "externamente e não pode ser processada"
                    )

                image_part = document.part.related_parts.get(
                    relationship_id
                )
                if image_part is None:
                    raise ValueError(
                        f"não foi possível localizar a imagem "
                        f"{image_index} no documento"
                    )

                image_suffix = Path(
                    str(image_part.partname)
                ).suffix.lower() or ".img"
                image_path = (
                    Path(temporary_folder) /
                    f"image_{image_index}{image_suffix}"
                )
                image_path.write_bytes(image_part.blob)

                image_paths.append(image_path)
                recognized_words = self._parse_tesseract_tsv(
                    self._run_tesseract(
                        tesseract,
                        image_path,
                        language
                    )
                )
                if not recognized_words:
                    raise ValueError(
                        f"o OCR não reconheceu texto na imagem "
                        f"{image_index}; confira a qualidade da imagem "
                        "e os idiomas instalados no Tesseract"
                    )

                image_words.append(recognized_words)

            patient_rows = self._extract_patient_table(image_words)
            if patient_rows is not None:
                numeric_image_words = [
                    self._parse_tesseract_tsv(
                        self._run_tesseract(
                            tesseract,
                            image_path,
                            language,
                            numeric_only=True
                        )
                    )
                    for image_path in image_paths
                ]
                patient_rows = self._correct_patient_identifiers(
                    patient_rows,
                    numeric_image_words,
                    image_paths,
                    tesseract,
                    language,
                    Path(temporary_folder)
                )

        if patient_rows is not None:
            if not patient_rows:
                raise ValueError(
                    "o OCR reconheceu os cabeçalhos, mas não encontrou "
                    "linhas de pacientes"
                )
            dataframe = pd.DataFrame(
                [
                    [row.patient, row.attendance]
                    for row in patient_rows
                ],
                columns=[
                    "Paciente",
                    "Atendimento hospitalar"
                ]
            )
        else:
            rows = []
            for image_index, words in enumerate(image_words, start=1):
                for line_number, line_words in enumerate(
                    self._group_ocr_words_by_row(words),
                    start=1
                ):
                    rows.append(
                        {
                            "Imagem": image_index,
                            "Linha": line_number,
                            "Texto OCR": " ".join(
                                word.text
                                for word in sorted(
                                    line_words,
                                    key=lambda word: word.left
                                )
                            ),
                            "Confiança OCR (%)": round(
                                sum(
                                    word.confidence
                                    for word in line_words
                                ) / len(line_words),
                                1
                            )
                        }
                    )

            dataframe = pd.DataFrame(
                rows,
                columns=[
                    "Imagem",
                    "Linha",
                    "Texto OCR",
                    "Confiança OCR (%)"
                ]
            )

        self._write_excel(
            dataframe,
            docx_file,
            destination_folder
        )

    @staticmethod
    def _run_tesseract(
        tesseract: str,
        image_path: Path,
        language: str,
        numeric_only: bool = False,
        page_segmentation_mode: str = "3"
    ) -> str:
        command = [
            tesseract,
            str(image_path),
            "stdout",
            "-l",
            language,
            "--psm",
            page_segmentation_mode
        ]
        if numeric_only:
            command.extend(
                [
                    "-c",
                    "tessedit_char_whitelist=0123456789"
                ]
            )
        command.append("tsv")

        try:
            result = subprocess.run(
                command,
                capture_output=True,
                check=True,
                encoding="utf-8",
                errors="replace",
                text=True,
                timeout=120
            )
        except subprocess.TimeoutExpired as ex:
            raise RuntimeError(
                "o OCR excedeu o limite de 120 segundos em uma imagem"
            ) from ex
        except subprocess.CalledProcessError as ex:
            raise RuntimeError(
                "o Tesseract falhou ao processar uma imagem; "
                "verifique a instalação do OCR"
            ) from ex

        return result.stdout

    @staticmethod
    def _get_ocr_configuration() -> tuple[str, str]:
        candidates = [
            shutil.which("tesseract")
        ]
        if sys.platform == "win32":
            candidates.extend(
                str(Path(program_files) / "Tesseract-OCR" / "tesseract.exe")
                for program_files in (
                    os.environ.get("ProgramFiles"),
                    os.environ.get("ProgramFiles(x86)")
                )
                if program_files
            )

        tesseract = next(
            (
                candidate
                for candidate in candidates
                if candidate and Path(candidate).is_file()
            ),
            None
        )
        if not tesseract:
            raise RuntimeError(
                "a conversão de imagens do Word exige o Tesseract OCR. "
                "Instale o Tesseract e adicione-o ao PATH do Windows"
            )

        try:
            languages_result = subprocess.run(
                [tesseract, "--list-langs"],
                capture_output=True,
                check=True,
                encoding="utf-8",
                errors="replace",
                text=True,
                timeout=15
            )
        except (OSError, subprocess.SubprocessError) as ex:
            raise RuntimeError(
                "não foi possível iniciar o Tesseract OCR"
            ) from ex

        available_languages = set(
            re.findall(
                r"(?m)^[a-z]{3}(?:_[a-z]{3})?$",
                languages_result.stdout.strip(),
                re.IGNORECASE
            )
        )
        if {"por", "eng"}.issubset(available_languages):
            language = "por+eng"
        elif "por" in available_languages:
            language = "por"
        elif "eng" in available_languages:
            language = "eng"
        else:
            raise RuntimeError(
                "o Tesseract não possui os idiomas 'por' ou 'eng'. "
                "Instale pelo menos um desses modelos de idioma"
            )

        return tesseract, language

    @staticmethod
    def _parse_tesseract_tsv(
        tsv: str
    ) -> list[_OCRWord]:
        words = []
        reader = csv.DictReader(
            io.StringIO(tsv),
            delimiter="\t"
        )

        for word in reader:
            if word.get("level") != "5":
                continue

            text = (word.get("text") or "").strip()
            if not text:
                continue

            words.append(
                _OCRWord(
                    text=text,
                    left=int(word["left"]),
                    top=int(word["top"]),
                    width=int(word["width"]),
                    height=int(word["height"]),
                    confidence=max(float(word["conf"]), 0)
                )
            )

        return words

    @staticmethod
    def _group_ocr_words_by_row(
        words: list[_OCRWord]
    ) -> list[list[_OCRWord]]:
        rows: list[list[_OCRWord]] = []

        for word in sorted(
            words,
            key=lambda item: (
                item.top + item.height / 2,
                item.left
            )
        ):
            if rows:
                previous_row = rows[-1]
                row_center = sum(
                    item.top + item.height / 2
                    for item in previous_row
                ) / len(previous_row)
                row_height = max(
                    item.height
                    for item in previous_row
                )
                tolerance = max(
                    4,
                    min(word.height, row_height) * 0.65
                )
                if abs(
                    word.top + word.height / 2 - row_center
                ) <= tolerance:
                    previous_row.append(word)
                    continue

            rows.append([word])

        return rows

    @classmethod
    def _extract_patient_table(
        cls,
        images: list[list[_OCRWord]]
    ) -> list[_OCRTableRow] | None:
        image_rows = [
            cls._group_ocr_words_by_row(words)
            for words in images
        ]
        header_matches = [
            cls._find_patient_header(rows)
            for rows in image_rows
        ]
        if not any(match is not None for match in header_matches):
            return None

        reference_boundary, reference_attendance_left = next(
            (match[1], match[2])
            for match in header_matches
            if match is not None
        )
        patient_rows = []

        for image_index, (rows, header_match) in enumerate(
            zip(image_rows, header_matches)
        ):
            if header_match is not None:
                header_index, boundary, attendance_left = header_match
                rows_to_convert = rows[header_index + 1:]
            else:
                boundary = reference_boundary
                attendance_left = reference_attendance_left
                rows_to_convert = rows

            for row in rows_to_convert:
                if cls._is_patient_header(row):
                    continue

                ordered_words = sorted(
                    row,
                    key=lambda word: word.left
                )
                left_cell = " ".join(
                    word.text
                    for word in ordered_words
                    if word.left + word.width / 2 < boundary
                )
                right_cell = " ".join(
                    word.text
                    for word in ordered_words
                    if word.left + word.width / 2 >= boundary
                )
                left_cell = cls._clean_ocr_cell_text(left_cell)
                right_cell = cls._clean_ocr_cell_text(right_cell)
                if cls._is_interface_text(left_cell, right_cell):
                    continue

                if left_cell or right_cell:
                    patient_rows.append(
                        _OCRTableRow(
                            image_index=image_index,
                            patient=left_cell,
                            attendance=right_cell,
                            center_y=sum(
                                word.top + word.height / 2
                                for word in row
                            ) / len(row),
                            height=max(
                                word.height
                                for word in row
                            ),
                            boundary=boundary,
                            attendance_left=attendance_left
                        )
                    )

        return patient_rows

    @classmethod
    def _clean_ocr_cell_text(cls, text: str) -> str:
        cleaned = re.sub(
            r"^[^\w]+|[^\w]+$",
            "",
            text.strip()
        )
        return " ".join(cleaned.split())

    @classmethod
    def _is_interface_text(
        cls,
        patient: str,
        attendance: str
    ) -> bool:
        return (
            not attendance
            and "paraexcel" in cls._normalize_ocr_word(patient)
        )

    @staticmethod
    def _correct_patient_identifiers(
        rows: list[_OCRTableRow],
        numeric_images: list[list[_OCRWord]],
        image_paths: list[Path],
        tesseract: str,
        language: str,
        temporary_folder: Path
    ) -> list[_OCRTableRow]:
        corrected_rows = []
        rows_by_image: dict[int, list[tuple[int, _OCRTableRow]]] = {}
        for row_index, row in enumerate(rows):
            rows_by_image.setdefault(
                row.image_index,
                []
            ).append((row_index, row))

        for row_index, row in enumerate(rows):
            numeric_words = []
            for word in numeric_images[row.image_index]:
                word_center = word.top + word.height / 2
                if (
                    not word.text.isdigit()
                    or word.left + word.width / 2 < row.boundary
                ):
                    continue

                nearest_row_index, nearest_row = min(
                    rows_by_image[row.image_index],
                    key=lambda candidate: (
                        abs(
                            word_center - candidate[1].center_y
                        ),
                        candidate[0]
                    )
                )
                if (
                    nearest_row_index == row_index
                    and abs(word_center - nearest_row.center_y)
                    <= max(8, row.height)
                ):
                    numeric_words.append(word)

            numeric_words.sort(
                key=lambda word: (
                    -word.confidence,
                    -len(word.text),
                    word.left
                )
            )
            attendance = row.attendance
            if not attendance.isdigit() and numeric_words:
                attendance = numeric_words[0].text

            if not attendance.isdigit() or len(attendance) != 6:
                image_path = image_paths[row.image_index]
                with Image.open(image_path) as image:
                    vertical_padding = min(
                        7,
                        max(6, row.height // 2)
                    )
                    crop_left = min(
                        max(0, row.attendance_left),
                        image.width
                    )
                    crop_top = max(
                        0,
                        int(row.center_y - vertical_padding)
                    )
                    crop_bottom = min(
                        image.height,
                        int(row.center_y + vertical_padding)
                    )
                    if crop_left < image.width and crop_top < crop_bottom:
                        cropped_image = image.crop(
                            (
                                crop_left,
                                crop_top,
                                image.width,
                                crop_bottom
                            )
                        )
                        cropped_image = cropped_image.resize(
                            (
                                cropped_image.width * 8,
                                cropped_image.height * 8
                            ),
                            Image.Resampling.LANCZOS
                        )
                        cropped_path = (
                            temporary_folder /
                            f"attendance_{row_index}.png"
                        )
                        cropped_image.save(cropped_path)
                        cropped_words = DocxToExcelConverter._parse_tesseract_tsv(
                            DocxToExcelConverter._run_tesseract(
                                tesseract,
                                cropped_path,
                                language,
                                numeric_only=True,
                                page_segmentation_mode="6"
                            )
                        )
                        cropped_identifiers = [
                            word
                            for word in cropped_words
                            if word.text.isdigit()
                            and len(word.text) == 6
                        ]
                        if cropped_identifiers:
                            attendance = max(
                                cropped_identifiers,
                                key=lambda word: word.confidence
                            ).text

            corrected_rows.append(
                _OCRTableRow(
                    image_index=row.image_index,
                    patient=row.patient,
                    attendance=attendance,
                    center_y=row.center_y,
                    height=row.height,
                    boundary=row.boundary,
                    attendance_left=row.attendance_left
                )
            )

        return corrected_rows

    @classmethod
    def _find_patient_header(
        cls,
        rows: list[list[_OCRWord]]
    ) -> tuple[int, float, int] | None:
        for row_index, row in enumerate(rows):
            if not cls._is_patient_header(row):
                continue

            ordered_words = sorted(
                row,
                key=lambda word: word.left
            )
            split_points = []
            for split_index in range(1, len(ordered_words)):
                left_words = ordered_words[:split_index]
                right_words = ordered_words[split_index:]
                left_tokens = {
                    cls._normalize_ocr_word(word.text)
                    for word in left_words
                }
                right_tokens = {
                    cls._normalize_ocr_word(word.text)
                    for word in right_words
                }
                if (
                    "paciente" in left_tokens
                    and {"atendimento", "hospitalar"}.issubset(
                        right_tokens
                    )
                ):
                    gap = (
                        right_words[0].left
                        - left_words[-1].left
                        - left_words[-1].width
                    )
                    if gap > 0:
                        split_points.append(
                            (
                                gap,
                                (
                                    left_words[-1].left
                                    + left_words[-1].width
                                    + right_words[0].left
                                ) / 2,
                                right_words[0].left
                            )
                        )

            if split_points:
                _, boundary, attendance_left = max(
                    split_points,
                    key=lambda split: split[0]
                )
                return row_index, boundary, attendance_left

        return None

    @classmethod
    def _is_patient_header(
        cls,
        row: list[_OCRWord]
    ) -> bool:
        tokens = {
            cls._normalize_ocr_word(word.text)
            for word in row
        }
        return (
            "paciente" in tokens
            and {"atendimento", "hospitalar"}.issubset(tokens)
        )

    @staticmethod
    def _normalize_ocr_word(word: str) -> str:
        normalized = unicodedata.normalize(
            "NFKD",
            word
        ).encode("ascii", "ignore").decode("ascii").casefold()
        return re.sub(
            r"[^a-z0-9]",
            "",
            normalized
        )

    def _convert_xls_file(
        self,
        xls_file: Path,
        destination_folder: Path
    ):
        engine = (
            "openpyxl"
            if zipfile.is_zipfile(xls_file)
            else "xlrd"
        )

        sheets = pd.read_excel(
            xls_file,
            sheet_name=None,
            engine=engine
        )

        for sheet_name in sheets:
            df = sheets[sheet_name]
            has_unnamed_columns = any(
                str(column).strip().lower().startswith("unnamed")
                for column in df.columns
            )
            if not has_unnamed_columns:
                continue

            corrected_df = pd.read_excel(
                xls_file,
                sheet_name=sheet_name,
                header=1,
                engine=engine
            )
            has_named_columns = any(
                not str(column).strip().lower().startswith("unnamed")
                for column in corrected_df.columns
            )
            if has_named_columns:
                sheets[sheet_name] = corrected_df

        output_file = destination_folder / f"{xls_file.stem}.xlsx"
        with pd.ExcelWriter(
            output_file,
            engine="openpyxl"
        ) as writer:
            for sheet_name, df in sheets.items():
                df.to_excel(
                    writer,
                    sheet_name=sheet_name[:31],
                    index=False
                )

    def _convert_csv_file(
        self,
        csv_file: Path,
        destination_folder: Path
    ):
        try:
            df = pd.read_csv(
                csv_file,
                sep=None,
                engine="python",
                encoding="utf-8-sig"
            )
        except UnicodeDecodeError:
            df = pd.read_csv(
                csv_file,
                sep=None,
                engine="python",
                encoding="cp1252"
            )

        self._write_excel(
            df,
            csv_file,
            destination_folder
        )

    def _convert_pdf_file(
        self,
        pdf_file: Path,
        destination_folder: Path
    ):
        self.pdf_converter.convert(
            pdf_file,
            destination_folder
        )

    def _write_excel(
        self,
        df: pd.DataFrame,
        source_file: Path,
        destination_folder: Path
    ):
        output_file = destination_folder / f"{source_file.stem}.xlsx"

        df.to_excel(
            output_file,
            index=False,
            engine="openpyxl"
        )