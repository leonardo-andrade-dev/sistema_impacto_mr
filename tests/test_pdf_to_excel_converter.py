import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import pandas as pd

from cultura_epimed.services.pdf_to_excel_converter import (
    PdfToExcelConverter
)


class PdfToExcelConverterTests(unittest.TestCase):
    def setUp(self):
        self.month_page = """
        MÊS DE REFERÊNCIA :
        A9 - Setembro
        Ano:
        A1 - 2026
        """
        self.amikacin_page = """
        Amicacina (32933)
        TOTAL DE AMICACINA DISPENSADO EM GRAMAS (G), NO MÊS DE VIGILÂNCIA:
        (435538)
        Tipo: (N/numeric)
        65
        """
        self.cefepime_page = """
        Cefepima Parenteral (32904)
        TOTAL DE CEFEPIMA PARENTERAL DISPENSADO EM GRAMAS (G), NO MÊS DE
        VIGILÂNCIA:
        (435509)
        Tipo: (N/numeric)
        26
        """

    def test_extracts_antimicrobial_records_and_keeps_consumption(self):
        rows = PdfToExcelConverter._parse_pages(
            [
                self.month_page,
                self.amikacin_page,
                self.cefepime_page
            ]
        )

        self.assertEqual(len(rows), 2)
        self.assertEqual(
            list(rows[0]),
            [
                "Antibiótico",
                "Descrição",
                "Mês de Vigilância",
                "Apresentação"
            ]
        )
        self.assertEqual(rows[0]["Antibiótico"], "Amicacina")
        self.assertIn("65 g", rows[0]["Descrição"])
        self.assertEqual(rows[0]["Mês de Vigilância"], "Setembro 2026")
        self.assertEqual(rows[0]["Apresentação"], "Não informada")

    def test_rejects_scanned_pdf_without_selectable_text(self):
        with self.assertRaisesRegex(ValueError, "texto selecionável"):
            PdfToExcelConverter._parse_pages(["", "  "])

    def test_rejects_pages_without_antimicrobial_form_fields(self):
        with self.assertRaisesRegex(ValueError, "formato de PDF não reconhecido"):
            PdfToExcelConverter._parse_pages(
                [
                    self.month_page,
                    "Relatório qualquer sem campos de antimicrobianos"
                ]
            )

    def test_writes_excel_with_requested_columns(self):
        reader = Mock()
        reader.is_encrypted = False
        reader.pages = [
            Mock(extract_text=Mock(return_value=self.month_page)),
            Mock(extract_text=Mock(return_value=self.amikacin_page))
        ]

        with tempfile.TemporaryDirectory() as temporary_directory:
            source = Path(temporary_directory) / "formulario.pdf"
            destination = Path(temporary_directory) / "xlsx"
            with patch(
                "cultura_epimed.services.pdf_to_excel_converter.PdfReader",
                return_value=reader
            ):
                PdfToExcelConverter().convert(source, destination)

            output_file = destination / "formulario.xlsx"
            dataframe = pd.read_excel(output_file)

        self.assertEqual(
            list(dataframe.columns),
            [
                "Antibiótico",
                "Descrição",
                "Mês de Vigilância",
                "Apresentação"
            ]
        )
        self.assertEqual(dataframe.loc[0, "Apresentação"], "Não informada")


if __name__ == "__main__":
    unittest.main()
