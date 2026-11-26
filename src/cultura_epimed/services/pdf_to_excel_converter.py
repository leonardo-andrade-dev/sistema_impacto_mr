import re
from pathlib import Path

import pandas as pd
from pypdf import PdfReader


class PdfToExcelConverter:
    COLUMNS = [
        "Antibiótico",
        "Descrição",
        "Mês de Vigilância",
        "Apresentação"
    ]
    PRESENTATION = "Não informada"
    MONTHS = (
        "janeiro|fevereiro|março|abril|maio|junho|julho|agosto|"
        "setembro|outubro|novembro|dezembro"
    )

    def convert(
        self,
        pdf_file: Path,
        destination_folder: Path
    ):
        reader = PdfReader(pdf_file)
        if reader.is_encrypted:
            raise ValueError("o PDF está protegido por senha")

        pages = [
            page.extract_text() or ""
            for page in reader.pages
        ]
        rows = self._parse_pages(pages)
        dataframe = pd.DataFrame(rows, columns=self.COLUMNS)
        destination_folder.mkdir(parents=True, exist_ok=True)
        output_file = destination_folder / f"{pdf_file.stem}.xlsx"
        dataframe.to_excel(
            output_file,
            index=False,
            engine="openpyxl"
        )

    @classmethod
    def _parse_pages(cls, pages: list[str]) -> list[dict[str, str]]:
        full_text = "\n".join(pages)
        if not full_text.strip():
            raise ValueError(
                "o PDF não contém texto selecionável; arquivos escaneados "
                "precisam de OCR"
            )

        month_match = re.search(
            rf"\bA\d+\s*-\s*({cls.MONTHS})\b",
            full_text,
            re.IGNORECASE
        )
        year_match = re.search(
            r"\bA\d+\s*-\s*((?:20)\d{2})\b",
            full_text
        )
        if not month_match or not year_match:
            raise ValueError(
                "não foi possível identificar o mês e o ano de vigilância"
            )
        surveillance_month = (
            f"{month_match.group(1).capitalize()} {year_match.group(1)}"
        )

        rows = []
        for page_text in pages:
            heading_match = re.search(
                r"(?m)^\s*(.+?)\s+\(\d{5}\)\s*$",
                page_text
            )
            description_match = re.search(
                r"(?is)(TOTAL\s+(?:DE|DO)\s+.+?MÊS\s+DE\s+VIGILÂNCIA\s*:?)",
                page_text
            )
            if not heading_match or not description_match:
                continue

            value_match = re.search(
                r"Tipo:\s*\(N/numeric\)\s*([-+]?\d+(?:[.,]\d+)?)",
                page_text,
                re.IGNORECASE
            )
            if not value_match:
                raise ValueError(
                    "não foi possível ler o consumo informado para "
                    f"{heading_match.group(1).strip()}"
                )

            description = " ".join(
                description_match.group(1).split()
            )
            description = (
                f"{description} {value_match.group(1)} g"
            )
            rows.append(
                {
                    "Antibiótico": heading_match.group(1).strip(),
                    "Descrição": description,
                    "Mês de Vigilância": surveillance_month,
                    "Apresentação": cls.PRESENTATION
                }
            )

        if not rows:
            raise ValueError(
                "formato de PDF não reconhecido; esta conversão aceita "
                "formulários de consumo de antimicrobianos com texto "
                "selecionável"
            )
        return rows
