from io import BytesIO
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

import pandas as pd
from PIL import Image

from cultura_epimed.services.docx_to_excel_converter import (
    DocxToExcelConverter,
    _OCRTableRow,
    _OCRWord
)


OCR_TSV = (
    "level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\t"
    "top\twidth\theight\tconf\ttext\n"
    "5\t1\t1\t1\t1\t1\t10\t10\t30\t10\t90\tCampo\n"
    "5\t1\t1\t1\t1\t2\t45\t10\t30\t10\t80\treconhecido\n"
    "5\t1\t1\t1\t2\t1\t10\t30\t30\t10\t70\tOutro\n"
)

PATIENT_TABLE_TSV = (
    "level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\t"
    "top\twidth\theight\tconf\ttext\n"
    "5\t1\t1\t1\t1\t1\t10\t10\t50\t10\t90\tPaciente\n"
    "5\t1\t2\t1\t1\t1\t300\t10\t80\t10\t90\tAtendimento\n"
    "5\t1\t2\t1\t1\t2\t390\t10\t70\t10\t90\thospitalar\n"
    "5\t1\t3\t1\t1\t1\t10\t30\t45\t10\t90\t[Pessoa\n"
    "5\t1\t3\t1\t1\t2\t55\t30\t40\t10\t90\tTeste\n"
    "5\t1\t4\t1\t1\t1\t300\t30\t50\t10\t90\t123\n"
    "5\t1\t5\t1\t2\t1\t10\t50\t45\t10\t90\tPaciente\n"
    "5\t1\t5\t1\t2\t2\t60\t50\t30\t10\t90\tSem\n"
    "5\t1\t5\t1\t2\t3\t95\t50\t50\t10\t90\tCódigo\n"
    "5\t1\t6\t1\t3\t1\t10\t70\t40\t10\t90\tjortar\n"
    "5\t1\t6\t1\t3\t2\t55\t70\t30\t10\t90\tPara\n"
    "5\t1\t6\t1\t3\t3\t90\t70\t40\t10\t90\tExcel\n"
)

EMPTY_TSV = (
    "level\tpage_num\tblock_num\tpar_num\tline_num\tword_num\tleft\t"
    "top\twidth\theight\tconf\ttext\n"
)


class DocxToExcelConverterTests(unittest.TestCase):
    def setUp(self):
        self.converter = DocxToExcelConverter()
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.destination = Path(self.temp_dir.name)

    @staticmethod
    def _png_bytes():
        buffer = BytesIO()
        with Image.new("RGB", (800, 120), "white") as image:
            image.save(buffer, format="PNG")
        return buffer.getvalue()

    @staticmethod
    def _numeric_tsv(identifier):
        return (
            EMPTY_TSV +
            f"5\t1\t1\t1\t1\t1\t0\t0\t80\t10\t90\t{identifier}\n"
        )

    @patch(
        "cultura_epimed.services.docx_to_excel_converter.Document"
    )
    @patch.object(
        DocxToExcelConverter,
        "_get_ocr_configuration",
        return_value=("tesseract", "por+eng")
    )
    @patch(
        "cultura_epimed.services.docx_to_excel_converter.subprocess.run"
    )
    def test_ocr_converts_embedded_image_lines_to_excel(
        self,
        run_ocr,
        get_ocr_configuration,
        load_document
    ):
        image_node = Mock()
        image_node.get.return_value = "rId1"
        image_part = Mock()
        image_part.partname = "/word/media/image1.png"
        image_part.blob = b"image bytes"

        document = Mock()
        document.tables = []
        document.part.element.xpath.return_value = [image_node]
        document.part.related_parts = {"rId1": image_part}
        load_document.return_value = document
        run_ocr.return_value = Mock(stdout=OCR_TSV)

        source = self.destination / "report.docx"
        self.converter._convert_docx_file(source, self.destination)

        output = pd.read_excel(self.destination / "report.xlsx")
        self.assertEqual(
            list(output.columns),
            [
                "Imagem",
                "Linha",
                "Texto OCR",
                "Confiança OCR (%)"
            ]
        )
        self.assertEqual(
            output[["Imagem", "Linha", "Texto OCR"]].values.tolist(),
            [
                [1, 1, "Campo reconhecido"],
                [1, 2, "Outro"]
            ]
        )
        self.assertEqual(
            output["Confiança OCR (%)"].tolist(),
            [85, 70]
        )
        run_ocr.assert_called_once()
        get_ocr_configuration.assert_called_once_with()

    @patch(
        "cultura_epimed.services.docx_to_excel_converter.Document"
    )
    @patch.object(
        DocxToExcelConverter,
        "_get_ocr_configuration",
        return_value=("tesseract", "por+eng")
    )
    @patch(
        "cultura_epimed.services.docx_to_excel_converter.subprocess.run"
    )
    def test_patient_table_images_keep_columns_and_skip_repeated_headers(
        self,
        run_ocr,
        get_ocr_configuration,
        load_document
    ):
        image_nodes = []
        related_parts = {}
        for index in range(1, 3):
            image_node = Mock()
            image_node.get.return_value = f"rId{index}"
            image_nodes.append(image_node)

            image_part = Mock()
            image_part.partname = f"/word/media/image{index}.png"
            image_part.blob = self._png_bytes()
            related_parts[f"rId{index}"] = image_part

        document = Mock()
        document.tables = []
        document.part.element.xpath.return_value = image_nodes
        document.part.related_parts = related_parts
        load_document.return_value = document
        run_ocr.side_effect = [
            Mock(stdout=PATIENT_TABLE_TSV),
            Mock(stdout=PATIENT_TABLE_TSV),
            Mock(stdout=EMPTY_TSV),
            Mock(stdout=EMPTY_TSV),
            Mock(stdout=self._numeric_tsv("170691")),
            Mock(stdout=self._numeric_tsv("170692")),
            Mock(stdout=self._numeric_tsv("170693")),
            Mock(stdout=self._numeric_tsv("170694"))
        ]

        source = self.destination / "report.docx"
        self.converter._convert_docx_file(source, self.destination)

        output = pd.read_excel(self.destination / "report.xlsx")
        self.assertEqual(
            output.columns.tolist(),
            ["Paciente", "Atendimento hospitalar"]
        )
        self.assertEqual(
            output["Atendimento hospitalar"].tolist(),
            [170691, 170692, 170693, 170694]
        )
        self.assertEqual(run_ocr.call_count, 8)
        get_ocr_configuration.assert_called_once_with()
        self.assertEqual(
            run_ocr.call_args_list[0].args[0][
                run_ocr.call_args_list[0].args[0].index("--psm") + 1
            ],
            "3"
        )
        for call in run_ocr.call_args_list[4:]:
            command = call.args[0]
            self.assertEqual(
                command[command.index("--psm") + 1],
                "6"
            )
            self.assertIn(
                "tessedit_char_whitelist=0123456789",
                command
            )

    def test_previous_row_identifier_is_not_reused_for_next_patient(self):
        image_path = self.destination / "image.png"
        image_path.write_bytes(self._png_bytes())
        rows = [
            _OCRTableRow(
                image_index=0,
                patient="Paciente anterior",
                attendance="111111",
                center_y=35,
                height=10,
                boundary=200,
                attendance_left=300
            ),
            _OCRTableRow(
                image_index=0,
                patient="Paciente seguinte",
                attendance="",
                center_y=54,
                height=25,
                boundary=200,
                attendance_left=300
            )
        ]
        numeric_words = [[
            _OCRWord(
                text="111111",
                left=300,
                top=30,
                width=50,
                height=10,
                confidence=95
            ),
            _OCRWord(
                text="294",
                left=300,
                top=52,
                width=30,
                height=4,
                confidence=80
            )
        ]]

        with patch.object(
            DocxToExcelConverter,
            "_run_tesseract",
            return_value=self._numeric_tsv("294816")
        ) as run_ocr:
            corrected_rows = self.converter._correct_patient_identifiers(
                rows,
                numeric_words,
                [image_path],
                "tesseract",
                "por+eng",
                self.destination
            )

        self.assertEqual(
            [row.attendance for row in corrected_rows],
            ["111111", "294816"]
        )
        run_ocr.assert_called_once()

    @patch(
        "cultura_epimed.services.docx_to_excel_converter.Document"
    )
    def test_batch_infers_missing_header_and_preserves_final_column(
        self,
        load_document
    ):
        headers = [
            "Paciente",
            "Atendimento hospitalar",
            "Documento",
            "Idade",
            "Reinternação",
            "Internação",
            "Saída"
        ]

        def table_document(rows):
            table_rows = []
            for values in rows:
                row = Mock()
                row.cells = [
                    Mock(text=value)
                    for value in values
                ]
                table_rows.append(row)
            table = Mock(rows=table_rows)
            return Mock(tables=[table])

        documents = {
            "7-julho.docx": table_document(
                [
                    headers,
                    [
                        "",
                        "",
                        "Paciente Referência",
                        "100",
                        "1000",
                        "70",
                        "",
                        "01/07/2026",
                        "Saída referência"
                    ]
                ]
            ),
            "8-agosto.docx": table_document(
                [
                    [
                        "Paciente Sem Cabeçalho",
                        "200",
                        "2000",
                        "80",
                        "",
                        "01/08/2026",
                        ""
                    ],
                    [
                        "",
                        "",
                        "Paciente Agosto",
                        "201",
                        "2001",
                        "81",
                        "",
                        "02/08/2026",
                        "Saída agosto"
                    ]
                ]
            )
        }
        load_document.side_effect = (
            lambda path: documents[Path(path).name]
        )
        source_folder = self.destination / "docx"
        source_folder.mkdir()
        reference_file = source_folder / "7-julho.docx"
        headerless_file = source_folder / "8-agosto.docx"
        reference_file.touch()
        headerless_file.touch()
        output_folder = self.destination / "xlsx"

        converted_count = self.converter.convert(
            source_folder,
            output_folder,
            selected_files=[
                reference_file,
                headerless_file
            ]
        )

        self.assertEqual(converted_count, 2)
        converted = pd.read_excel(
            output_folder / "8-agosto.xlsx"
        )
        self.assertEqual(converted.columns.tolist(), headers)
        self.assertEqual(
            converted["Paciente"].tolist(),
            [
                "Paciente Sem Cabeçalho",
                "Paciente Agosto"
            ]
        )
        self.assertEqual(
            converted["Saída"].iloc[1],
            "Saída agosto"
        )

    def test_batch_does_not_infer_from_inconsistent_schemas(self):
        source_folder = self.destination / "docx"
        source_folder.mkdir()
        output_folder = self.destination / "xlsx"
        output_folder.mkdir()
        source_files = [
            source_folder / "1-referencia.docx",
            source_folder / "2-referencia.docx",
            source_folder / "3-sem-cabecalho.docx"
        ]
        for source_file in source_files:
            source_file.touch()

        pd.DataFrame(
            {"Paciente": ["Paciente A"], "Idade": [30]}
        ).to_excel(output_folder / "1-referencia.xlsx", index=False)
        pd.DataFrame(
            {"Paciente": ["Paciente B"], "Atendimento": [100]}
        ).to_excel(output_folder / "2-referencia.xlsx", index=False)
        pd.DataFrame(
            [["Paciente C", "100", "200"]]
        ).to_excel(
            output_folder / "3-sem-cabecalho.xlsx",
            header=False,
            index=False
        )

        with patch.object(
            self.converter,
            "_convert_docx_file"
        ) as convert_docx:
            errors = self.converter._repair_headerless_docx_files(
                source_files,
                output_folder
            )

        convert_docx.assert_not_called()
        self.assertEqual(len(errors), 1)
        self.assertIn("esquema único", errors[0])

    @patch(
        "cultura_epimed.services.docx_to_excel_converter.Document"
    )
    def test_text_table_conversion_does_not_require_ocr(
        self,
        load_document
    ):
        cell = Mock()
        cell.text = "Campo"
        row = Mock()
        row.cells = [cell]
        table = Mock()
        table.rows = [row]
        data_cell = Mock()
        data_cell.text = "Valor"
        data_row = Mock()
        data_row.cells = [data_cell]
        table.rows.append(data_row)
        document = Mock(tables=[table])
        load_document.return_value = document

        with patch.object(
            self.converter,
            "_get_ocr_configuration",
            side_effect=AssertionError("OCR should not run")
        ):
            source = self.destination / "report.docx"
            self.converter._convert_docx_file(source, self.destination)

        output = pd.read_excel(self.destination / "report.xlsx")
        self.assertEqual(output.columns.tolist(), ["Campo"])

    def test_missing_tesseract_reports_installation_requirement(
        self
    ):
        with (
            patch(
                "cultura_epimed.services.docx_to_excel_converter.shutil.which",
                return_value=None
            ),
            patch(
                "cultura_epimed.services.docx_to_excel_converter.sys.platform",
                "linux"
            ),
            self.assertRaisesRegex(
                RuntimeError,
                "exige o Tesseract OCR"
            )
        ):
            self.converter._get_ocr_configuration()


if __name__ == "__main__":
    unittest.main()
