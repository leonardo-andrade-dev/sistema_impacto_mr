import tempfile
import unittest
from pathlib import Path

import pandas as pd

from cultura_epimed.services.merge_service import MergeService


class MergeServiceHeaderTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.source = Path(self.temp_dir.name) / "cultura.xlsx"
        self.service = MergeService()

    def test_incomplete_cultura_header_requests_manual_correction(self):
        pd.DataFrame(
            [
                [None, "Título B", "Título C", "Título D"],
                [
                    "DATA DE ADMISSÃO",
                    "LEITO",
                    "NOME DO PACIENTE (MASC)",
                    None
                ],
                ["28/08/2026", 1, "Paciente Teste", None]
            ]
        ).to_excel(
            self.source,
            header=False,
            index=False
        )

        with self.assertRaisesRegex(
            ValueError,
            "O cabeçalho está sem título, por favor realize a correção "
            "manualmente"
        ):
            self.service.get_cultura_columns(self.source)

    def test_valid_cultura_header_is_read_normally(self):
        pd.DataFrame(
            {
                "Paciente": ["Paciente Teste"],
                "Data de admissão": ["28/08/2026"]
            }
        ).to_excel(
            self.source,
            index=False
        )

        self.assertEqual(
            self.service.get_cultura_columns(self.source),
            ["Paciente", "Data de admissão"]
        )

    def test_inconsistent_patient_headers_require_standardization(self):
        source_files = []
        patient_headers = [
            "NOME DO PACIENTE (MASC)",
            "DIP MASCULINA",
            "NOME DO PACIENTE (MASC)"
        ]
        for index, patient_header in enumerate(
            patient_headers,
            start=1
        ):
            source = (
                self.source.parent /
                f"cultura_{index}.xlsx"
            )
            pd.DataFrame(
                {
                    patient_header: ["Paciente Teste"],
                    "LEITO": [1]
                }
            ).to_excel(
                source,
                index=False
            )
            source_files.append(source)

        with self.assertRaises(ValueError) as error:
            self.service.get_cultura_columns(source_files)

        self.assertIn(
            "as planilhas precisam estar padronizadas",
            str(error.exception)
        )
        self.assertIn("NOME DO PACIENTE (MASC)", str(error.exception))
        self.assertIn("DIP MASCULINA", str(error.exception))


class MergeServiceLinkageTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.root = Path(self.temp_dir.name)
        self.service = MergeService()

        self.cultura_file = self.root / "Cultura.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["JOSE ROBERTO SANTANA DA SILVA"],
                "Resultado Cultura": ["Positivo"]
            }
        ).to_excel(self.cultura_file, index=False)

        self.epimed_file = self.root / "Epimed.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["JOSE ROBERTO SANTANA DA SILV"],
                "Atendimento hospitalar": [101]
            }
        ).to_excel(self.epimed_file, index=False)

    def _execute_linkage(
        self,
        output_filename,
        review_callback,
        column_pairs=None
    ):
        return self.service.execute(
            cultura_folder=self.root,
            epimed_xlsx_folder=self.root,
            output_folder=self.root,
            cultura_files=[self.cultura_file],
            cultura_column="Paciente",
            epimed_column="Paciente",
            epimed_files=[self.epimed_file],
            output_filename=output_filename,
            match_mode="linkage",
            linkage_review_callback=review_callback,
            column_pairs=column_pairs
        )

    def _read_crossing_result(self, output_file):
        with pd.ExcelFile(output_file) as workbook:
            result_sheet = next(
                sheet_name
                for sheet_name in workbook.sheet_names
                if sheet_name not in {
                    "LOG",
                    "REGISTROS_NAO_ENCONTRADOS"
                }
            )
        return pd.read_excel(output_file, sheet_name=result_sheet)

    def test_only_manually_approved_linkage_candidates_are_merged(self):
        presented_candidates = []

        def approve_candidates(candidates):
            presented_candidates.extend(candidates)
            return candidates[:1]

        output_file = self._execute_linkage(
            "linkage_aprovado.xlsx",
            approve_candidates
        )

        self.assertEqual(len(presented_candidates), 1)
        self.assertGreaterEqual(
            presented_candidates[0].score,
            self.service.LINKAGE_MINIMUM_SCORE
        )
        self.assertEqual(
            presented_candidates[0].epimed_name,
            "JOSE ROBERTO SANTANA DA SILV"
        )
        result = self._read_crossing_result(output_file)
        self.assertEqual(
            result["Resultado Cultura"].tolist(),
            ["Positivo"]
        )

    def test_linkage_candidates_respect_additional_selected_columns(self):
        pd.DataFrame(
            {
                "Paciente": ["JOSE ROBERTO SANTANA DA SILVA"],
                "Atendimento": [101],
                "Resultado Cultura": ["Positivo"]
            }
        ).to_excel(self.cultura_file, index=False)
        pd.DataFrame(
            {
                "Nome Epimed": [
                    "JOSE ROBERTO SANTANA DA SILV",
                    "JOSE ROBERTO SANTANA DA SILV"
                ],
                "Atendimento hospitalar": [101, 202]
            }
        ).to_excel(self.epimed_file, index=False)
        presented_candidates = []

        def approve_candidates(candidates):
            presented_candidates.extend(candidates)
            return candidates

        output_file = self._execute_linkage(
            "linkage_multicoluna.xlsx",
            approve_candidates,
            column_pairs=[
                ("Paciente", "Nome Epimed"),
                ("Atendimento", "Atendimento hospitalar")
            ]
        )

        self.assertEqual(len(presented_candidates), 1)
        self.assertEqual(
            presented_candidates[0].additional_values,
            (
                (
                    "Atendimento",
                    "101",
                    "Atendimento hospitalar",
                    "101"
                ),
            )
        )
        result = self._read_crossing_result(output_file)
        self.assertEqual(
            result["Resultado Cultura"].iloc[0],
            "Positivo"
        )
        self.assertTrue(pd.isna(result["Resultado Cultura"].iloc[1]))

    def test_unapproved_linkage_candidate_remains_not_found(self):
        output_file = self._execute_linkage(
            "linkage_rejeitado.xlsx",
            lambda _candidates: []
        )

        result = self._read_crossing_result(output_file)
        self.assertEqual(
            result["Paciente"].tolist(),
            ["JOSE ROBERTO SANTANA DA SILV"]
        )
        self.assertTrue(result["Resultado Cultura"].isna().all())
        not_found = pd.read_excel(
            output_file,
            sheet_name="REGISTROS_NAO_ENCONTRADOS"
        )
        self.assertEqual(
            not_found["Paciente"].tolist(),
            ["JOSE ROBERTO SANTANA DA SILV"]
        )

    def test_cancelling_linkage_review_does_not_create_output(self):
        output_file = self._execute_linkage(
            "linkage_cancelado.xlsx",
            lambda _candidates: None
        )

        self.assertIsNone(output_file)
        self.assertFalse(
            (self.root / "linkage_cancelado.xlsx").exists()
        )

    def test_linkage_rejects_multiple_approvals_for_same_epimed_name(self):
        with self.assertRaisesRegex(
            ValueError,
            "Só é permitido aprovar uma sugestão por paciente da Base B"
        ):
            self._execute_linkage(
                "linkage_conflitante.xlsx",
                lambda candidates: [candidates[0], candidates[0]]
            )


class MergeServiceConsolidationTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.root = Path(self.temp_dir.name)
        self.cultura_files = []
        patient_names = [
            "ANA SILVA",
            "BRUNO SOUZA",
            "CARLA LIMA"
        ]
        for month, patient_name in zip(
            ("Ago", "Set", "Out"),
            patient_names
        ):
            cultura_file = self.root / f"Cultura_{month}2026.xlsx"
            pd.DataFrame(
                {
                    "Paciente": [patient_name],
                    "Resultado Cultura": [f"Resultado {month}"]
                }
            ).to_excel(
                cultura_file,
                index=False
            )
            self.cultura_files.append(cultura_file)

        self.epimed_file = (
            self.root / "Pacientes_Epimed_Jul_Out_2026.xlsx"
        )
        pd.DataFrame(
            {
                "Paciente": [
                    *patient_names,
                    "PACIENTE SEM CULTURA"
                ],
                "Atendimento hospitalar": [101, 102, 103, 104]
            }
        ).to_excel(
            self.epimed_file,
            sheet_name="Dados",
            index=False
        )
        self.service = MergeService()

    def test_single_non_monthly_epimed_source_merges_all_cultura_files(
        self
    ):
        cultura_columns, epimed_columns = (
            self.service.get_crossing_columns(
                self.cultura_files,
                self.root,
                epimed_files=[self.epimed_file]
            )
        )

        self.assertIn("Paciente", cultura_columns)
        self.assertIn("Paciente", epimed_columns)

        output_file = self.service.execute(
            cultura_folder=self.root,
            epimed_xlsx_folder=self.root,
            output_folder=self.root,
            cultura_files=self.cultura_files,
            cultura_column="Paciente",
            epimed_column="Paciente",
            epimed_files=[self.epimed_file],
            output_filename="resultado.xlsx"
        )

        with pd.ExcelFile(output_file) as workbook:
            result_sheets = [
                sheet_name
                for sheet_name in workbook.sheet_names
                if sheet_name not in {
                    "LOG",
                    "REGISTROS_NAO_ENCONTRADOS"
                }
            ]
        self.assertEqual(result_sheets, ["CRUZAMENTO"])
        result = pd.read_excel(
            output_file,
            sheet_name="CRUZAMENTO"
        )
        self.assertEqual(
            result["Resultado Cultura"].iloc[:3].tolist(),
            [
                "Resultado Ago",
                "Resultado Set",
                "Resultado Out"
            ]
        )
        self.assertEqual(
            result["Paciente"].iloc[-1],
            "PACIENTE SEM CULTURA"
        )
        self.assertTrue(pd.isna(result["Resultado Cultura"].iloc[-1]))
        not_found = pd.read_excel(
            output_file,
            sheet_name="REGISTROS_NAO_ENCONTRADOS"
        )
        self.assertEqual(
            not_found["Paciente"].tolist(),
            ["PACIENTE SEM CULTURA"]
        )

    def test_single_monthly_epimed_source_is_not_used_for_other_months(
        self
    ):
        cultura_file = self.root / "Cultura_Set2026.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["ANA SILVA"],
                "Resultado Cultura": ["Resultado Set"]
            }
        ).to_excel(
            cultura_file,
            index=False
        )
        epimed_file = self.root / "Epimed_Ago2026.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["ANA SILVA"],
                "Atendimento hospitalar": [101]
            }
        ).to_excel(
            epimed_file,
            index=False
        )

        with self.assertRaisesRegex(
            ValueError,
            "Não encontrei arquivos ou abas da Base B selecionados"
        ):
            self.service.get_crossing_columns(
                [cultura_file],
                self.root,
                epimed_files=[epimed_file]
            )


class MergeServiceHeaderInferenceAndCompositeKeyTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp_dir.cleanup)
        self.root = Path(self.temp_dir.name)
        self.service = MergeService()

    def _create_monthly_cultura_files(self):
        files = []
        for month, date_value in (
            ("Janeiro", "01/01/2026"),
            ("Fevereiro", "01/02/2026")
        ):
            file = self.root / f"Cultura_{month}2026.xlsx"
            pd.DataFrame(
                {
                    "Paciente": ["ANA SILVA"],
                    "Atendimento": [101],
                    "Data": [date_value],
                    "Resultado": [f"Resultado {month}"]
                }
            ).to_excel(file, index=False)
            files.append(file)
        return files

    def test_infers_header_from_one_matching_epimed_file(self):
        months = (
            "Janeiro",
            "Fevereiro",
            "Março",
            "Abril",
            "Maio",
            "Junho",
            "Julho",
            "Agosto",
            "Setembro",
            "Outubro"
        )
        cultura_files = []
        epimed_files = []
        for index, month in enumerate(months):
            cultura_file = self.root / f"Cultura_{month}2026.xlsx"
            pd.DataFrame(
                {
                    "Paciente": ["ANA SILVA"],
                    "Atendimento": [101],
                    "Data": [f"01/{index + 1:02d}/2026"],
                    "Resultado": [f"Resultado {month}"]
                }
            ).to_excel(cultura_file, index=False)
            cultura_files.append(cultura_file)

            epimed_file = self.root / f"Epimed_{month}2026.xlsx"
            if month == "Agosto":
                pd.DataFrame(
                    [["ANA SILVA", 101, "01/08/2026"]]
                ).to_excel(
                    epimed_file,
                    header=False,
                    index=False
                )
            else:
                pd.DataFrame(
                    {
                        "Paciente": ["ANA SILVA"],
                        "Atendimento": [101],
                        "Data": [f"01/{index + 1:02d}/2026"]
                    }
                ).to_excel(epimed_file, index=False)
            epimed_files.append(epimed_file)
        epimed_headerless_file = epimed_files[7]

        cultura_columns, epimed_columns = (
            self.service.get_crossing_columns(
                cultura_files,
                self.root,
                epimed_files=epimed_files
            )
        )

        self.assertIn("Paciente", cultura_columns)
        self.assertEqual(
            epimed_columns,
            ["Paciente", "Atendimento", "Data"]
        )
        self.assertEqual(
            self.service._epimed_header_fallbacks[
                (epimed_headerless_file, 0)
            ],
            epimed_columns
        )

        output_file = self.service.execute(
            cultura_folder=self.root,
            epimed_xlsx_folder=self.root,
            output_folder=self.root,
            cultura_files=cultura_files,
            epimed_files=epimed_files,
            output_filename="cabecalho_inferido.xlsx",
            column_pairs=[("Paciente", "Paciente")]
        )
        result = pd.read_excel(
            output_file,
            sheet_name="Cultura_Agosto2026"
        )
        self.assertEqual(result["Resultado"].iloc[0], "Resultado Agosto")

    def test_rejects_epimed_files_with_different_column_names_or_counts(self):
        cultura_files = self._create_monthly_cultura_files()
        january = self.root / "Epimed_Janeiro2026.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["ANA SILVA"],
                "Atendimento": [101]
            }
        ).to_excel(january, index=False)
        february = self.root / "Epimed_Fevereiro2026.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["ANA SILVA"],
                "Identificador": [101],
                "Data": ["01/02/2026"]
            }
        ).to_excel(february, index=False)

        with self.assertRaisesRegex(ValueError, "está fora do padrão"):
            self.service.get_crossing_columns(
                cultura_files,
                self.root,
                epimed_files=[january, february]
            )

    def test_crossing_uses_all_selected_column_pairs(self):
        cultura_file = self.root / "Cultura_Janeiro2026.xlsx"
        pd.DataFrame(
            {
                "Paciente": ["ANA SILVA"],
                "Atendimento": [101],
                "Resultado": ["Positivo"]
            }
        ).to_excel(cultura_file, index=False)
        epimed_file = self.root / "Epimed_Janeiro2026.xlsx"
        pd.DataFrame(
            {
                "Nome Epimed": ["ANA SILVA", "ANA SILVA"],
                "Identificador": [101, 202]
            }
        ).to_excel(epimed_file, index=False)

        output_file = self.service.execute(
            cultura_folder=self.root,
            epimed_xlsx_folder=self.root,
            output_folder=self.root,
            cultura_files=[cultura_file],
            epimed_files=[epimed_file],
            output_filename="cruzamento_multicoluna.xlsx",
            column_pairs=[
                ("Paciente", "Nome Epimed"),
                ("Atendimento", "Identificador")
            ]
        )
        result = pd.read_excel(
            output_file,
            sheet_name="Cultura_Janeiro2026"
        )

        self.assertEqual(result["Resultado"].iloc[0], "Positivo")
        self.assertTrue(pd.isna(result["Resultado"].iloc[1]))


if __name__ == "__main__":
    unittest.main()
