from collections.abc import Callable
from dataclasses import dataclass
from datetime import date
import json
from pathlib import Path
import re
from unidecode import unidecode
import pandas as pd
from rapidfuzz import fuzz, process

from cultura_epimed.domain.execution_log import ExecutionLog
from cultura_epimed.domain.name_normalizer import NameNormalizer


@dataclass(frozen=True)
class LinkageCandidate:
    group_index: int
    group_name: str
    epimed_key: str
    cultura_key: str
    epimed_name: str
    cultura_name: str
    score: float
    additional_values: tuple[tuple[str, str, str, str], ...] = ()


class MergeService:

    LINKAGE_MINIMUM_SCORE = 80
    LINKAGE_CANDIDATES_PER_PATIENT = 3

    MESES = [
        "JANEIRO",
        "FEVEREIRO",
        "MARCO",
        "ABRIL",
        "MAIO",
        "JUNHO",
        "JULHO",
        "AGOSTO",
        "SETEMBRO",
        "OUTUBRO",
        "NOVEMBRO",
        "DEZEMBRO"
    ]

    ABREVIACOES_MESES = {
        "JANEIRO": {"JAN"},
        "FEVEREIRO": {"FEV"},
        "MARCO": {"MAR"},
        "ABRIL": {"ABR"},
        "MAIO": {"MAI"},
        "JUNHO": {"JUN"},
        "JULHO": {"JUL"},
        "AGOSTO": {"AGO"},
        "SETEMBRO": {"SET"},
        "OUTUBRO": {"OUT"},
        "NOVEMBRO": {"NOV"},
        "DEZEMBRO": {"DEZ"}
    }

    def __init__(self):

        self.normalizer = NameNormalizer()

        self.logs = []

        self.nao_encontrados_geral = []
        self._epimed_sheet_cache = {}
        self._epimed_header_fallbacks = {}

    @staticmethod
    def get_output_filename() -> str:
        return f"Cruzamento_Bases_{date.today():%d_%m_%Y}.xlsx"

    def _find_cultura_file(
        self,
        cultura_folder: Path
    ):

        arquivos = list(
            cultura_folder.glob("*.xlsx")
        )

        if not arquivos:

            raise Exception(
                "Nenhum arquivo XLSX encontrado na pasta da Base A."
            )

        return arquivos[0]

    def get_cultura_columns(
        self,
        cultura_files: Path | list[Path],
        progress_callback: Callable[[int], None] | None = None
    ):
        files = (
            [cultura_files]
            if isinstance(cultura_files, Path)
            else cultura_files
        )
        frames = self._read_cultura_frames(
            files,
            progress_callback=progress_callback
        )
        self._validate_patient_column_headers(frames)
        columns = self._common_columns(frames)
        if not columns:
            raise ValueError(
                "Para cruzar os dados, as planilhas precisam estar "
                "padronizadas. Revise o cabeçalho, principalmente o nome "
                "do campo identificador, que é usado no cruzamento "
                "das bases."
            )
        return columns

    def _validate_patient_column_headers(
        self,
        frames
    ):
        patient_headers_by_source = [
            (
                source,
                [
                    column
                    for column in self._named_columns(df)
                    if self._is_patient_column(column)
                ]
            )
            for source, df in frames
        ]
        if not any(
            headers
            for _, headers in patient_headers_by_source
        ):
            return

        common_headers = set(patient_headers_by_source[0][1])
        for _, headers in patient_headers_by_source[1:]:
            common_headers.intersection_update(headers)
        if common_headers:
            return

        header_details = "; ".join(
            f"{source}: {', '.join(headers) or 'não identificada'}"
            for source, headers in patient_headers_by_source
        )
        raise ValueError(
            "Para cruzar os dados, as planilhas precisam estar "
            "padronizadas. Revise o cabeçalho, principalmente o nome "
            "do campo identificador, que é usado no cruzamento "
            "das bases. "
            f"Cabeçalhos identificadores encontrados: {header_details}."
        )

    def _read_cultura_frames(
        self,
        cultura_files: list[Path],
        progress_callback: Callable[[int], None] | None = None
    ):
        frames = []
        for index, cultura_file in enumerate(cultura_files, start=1):
            for sheet_name, df in self._read_cultura_sheets(cultura_file):
                frames.append(
                    (
                        f"{cultura_file.name} / {sheet_name}",
                        df
                    )
                )
            if progress_callback is not None:
                progress_callback(
                    round(index * 90 / len(cultura_files))
                )

        if not frames:
            raise ValueError(
                "Não encontrei abas processáveis nas planilhas da Base A."
            )

        return frames

    def _read_cultura_sheets(
        self,
        cultura_file: Path
    ):
        try:
            with pd.ExcelFile(
                cultura_file,
                engine="openpyxl"
            ) as workbook:
                sheets = []
                for sheet_name in workbook.sheet_names:
                    if self._is_export_sheet(sheet_name):
                        continue
                    df = self._read_sheet_with_header_detection(
                        workbook,
                        sheet_name
                    )
                    unnamed_columns = [
                        str(column).strip()
                        for column in df.columns
                        if str(column).strip().casefold().startswith(
                            "unnamed"
                        )
                    ]
                    if unnamed_columns:
                        raise ValueError(
                            "O cabeçalho está sem título, por favor "
                            "realize a correção manualmente. "
                            f"Arquivo '{cultura_file.name}', "
                            f"aba '{sheet_name}'."
                        )
                    sheets.append(
                        (
                            sheet_name,
                            self._clean_columns(df)
                        )
                    )
        except Exception as ex:
            raise ValueError(
                f"Não foi possível ler a planilha da Base A "
                f"'{cultura_file.name}': {ex}"
            ) from ex

        if not sheets:
            raise ValueError(
                f"Não encontrei abas processáveis na planilha da Base A "
                f"'{cultura_file.name}'."
            )

        return sheets

    def _read_sheet_with_header_detection(
        self,
        workbook,
        sheet_name: str
    ):
        first_row_header = pd.read_excel(
            workbook,
            sheet_name=sheet_name,
            header=0
        )
        worksheet = (
            workbook.book[sheet_name]
            if isinstance(sheet_name, str)
            else workbook.book.worksheets[sheet_name]
        )
        if worksheet.max_row is None or worksheet.max_row < 2:
            return first_row_header
        second_row_header = pd.read_excel(
            workbook,
            sheet_name=sheet_name,
            header=1
        )
        if len(self._named_columns(second_row_header)) > len(
            self._named_columns(first_row_header)
        ):
            return second_row_header
        return first_row_header

    def _read_epimed_sheet(
        self,
        epimed_file: Path,
        sheet_name,
        fallback_columns: list[str] | None = None
    ):
        selected_sheet = sheet_name or 0
        if fallback_columns is not None:
            df = pd.read_excel(
                epimed_file,
                sheet_name=selected_sheet,
                header=None,
                engine="openpyxl"
            )
            if len(df.columns) != len(fallback_columns):
                raise ValueError(
                    f"a estrutura sem cabeçalho possui {len(df.columns)} "
                    f"colunas, mas os outros meses possuem "
                    f"{len(fallback_columns)}"
                )
            df.columns = fallback_columns
        else:
            with pd.ExcelFile(
                epimed_file,
                engine="openpyxl"
            ) as workbook:
                df = self._read_sheet_with_header_detection(
                    workbook,
                    selected_sheet
                )

        return self._clean_columns(df)

    def _header_looks_like_data(
        self,
        df
    ):
        columns = self._named_columns(df)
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

    def _common_columns(
        self,
        frames
    ):
        first_frame = frames[0][1]
        common_columns = self._named_columns(first_frame)

        for frame in frames[1:]:
            df = frame[1]
            available_columns = set(self._named_columns(df))
            common_columns = [
                column
                for column in common_columns
                if column in available_columns
            ]

        return common_columns

    def _named_columns(
        self,
        df
    ):
        return [
            str(column).strip()
            for column in df.columns
            if str(column).strip()
            and not str(column).strip().lower().startswith("unnamed")
        ]

    @staticmethod
    def _is_patient_column(
        column: str
    ) -> bool:
        normalized = " ".join(
            re.sub(
                r"[^A-Z0-9]+",
                " ",
                unidecode(str(column)).upper()
            ).split()
        )
        return (
            "PACIENTE" in normalized.split()
            or normalized == "DIP MASCULINA"
        )

    def _is_export_sheet(
        self,
        sheet_name: str
    ):
        return "EXPORT" in unidecode(sheet_name).upper()

    def get_crossing_columns(
        self,
        cultura_files: list[Path],
        epimed_xlsx_folder: Path,
        epimed_files: list[Path] | None = None,
        progress_callback: Callable[[int], None] | None = None
    ):
        cultura_columns = None
        epimed_columns = None
        epimed_schemas = []
        epimed_schema_sources = []
        headerless_sources = []
        matched_epimed_sources = set()
        missing_epimed_references = []
        self._epimed_sheet_cache.clear()
        self._epimed_header_fallbacks.clear()
        epimed_source_files = (
            epimed_files
            if epimed_files is not None
            else list(epimed_xlsx_folder.glob("*.xlsx"))
        )
        total_epimed_files = len(
            {
                Path(file).resolve()
                for file in epimed_source_files
            }
        )
        processed_epimed_files = set()
        cultura_sources = []

        for cultura_file in cultura_files:
            cultura_sheets = self._read_cultura_sheets(cultura_file)

            for sheet_name, df_cultura in cultura_sheets:
                columns = self._named_columns(df_cultura)
                if cultura_columns is None:
                    cultura_columns = columns
                else:
                    available = set(columns)
                    cultura_columns = [
                        column
                        for column in cultura_columns
                        if column in available
                    ]

                reference_name = (
                    sheet_name
                    if self._extract_month(sheet_name)
                    else cultura_file.stem
                )
                cultura_sources.append(
                    (reference_name, df_cultura)
                )

        if not cultura_columns:
            raise ValueError(
                "As planilhas da Base A não têm colunas comuns para "
                "selecionar. Confira os cabeçalhos de todas as abas."
            )

        consolidated_epimed_source = (
            self._get_consolidated_epimed_source(
                [
                    reference_name
                    for reference_name, _ in cultura_sources
                ],
                epimed_files
            )
        )

        for reference_name, _ in cultura_sources:
            if consolidated_epimed_source is not None:
                epimed_file, epimed_sheet = consolidated_epimed_source
            else:
                epimed_file, epimed_sheet = self._find_epimed_source(
                    epimed_xlsx_folder,
                    reference_name,
                    epimed_files
                )
            if epimed_file is None:
                if epimed_files is not None:
                    missing_epimed_references.append(reference_name)
                continue

            source_key = (epimed_file, epimed_sheet or 0)
            if source_key in matched_epimed_sources:
                continue
            matched_epimed_sources.add(source_key)

            try:
                df_epimed = self._read_epimed_sheet(
                    epimed_file,
                    epimed_sheet
                )
            except Exception as ex:
                raise ValueError(
                    f"Não foi possível ler os dados da Base B "
                    f"'{epimed_file.name}': {ex}"
                ) from ex

            resolved_epimed_file = epimed_file.resolve()
            if resolved_epimed_file not in processed_epimed_files:
                processed_epimed_files.add(resolved_epimed_file)
                if progress_callback is not None and total_epimed_files:
                    progress_callback(
                        round(
                            len(processed_epimed_files)
                            * 90
                            / total_epimed_files
                        )
                    )

            if self._header_looks_like_data(df_epimed):
                headerless_sources.append(
                    (
                        source_key,
                        epimed_file,
                        epimed_sheet,
                        df_epimed
                    )
                )
                continue

            columns = self._named_columns(df_epimed)
            epimed_schemas.append(columns)
            epimed_schema_sources.append(
                (epimed_file, epimed_sheet, columns)
            )
            if epimed_columns is None:
                epimed_columns = columns
            else:
                available = set(columns)
                epimed_columns = [
                    column
                    for column in epimed_columns
                    if column in available
                ]

        if epimed_schema_sources:
            reference_file, reference_sheet, reference_schema = (
                epimed_schema_sources[0]
            )
            for epimed_file, epimed_sheet, columns in (
                epimed_schema_sources[1:]
            ):
                if (
                    len(columns) != len(reference_schema)
                    or set(columns) != set(reference_schema)
                ):
                    source_name = epimed_file.name
                    if epimed_sheet:
                        source_name += f" / aba '{epimed_sheet}'"
                    reference_name = reference_file.name
                    if reference_sheet:
                        reference_name += (
                            f" / aba '{reference_sheet}'"
                        )
                    missing_columns = [
                        column
                        for column in reference_schema
                        if column not in columns
                    ]
                    additional_columns = [
                        column
                        for column in columns
                        if column not in reference_schema
                    ]
                    differences = []
                    if missing_columns:
                        differences.append(
                            "ausentes: " + ", ".join(missing_columns)
                        )
                    if additional_columns:
                        differences.append(
                            "extras: " + ", ".join(additional_columns)
                        )
                    if len(columns) != len(reference_schema):
                        differences.append(
                            f"{len(columns)} colunas, esperado "
                            f"{len(reference_schema)}"
                        )
                    raise ValueError(
                        f"O arquivo da Base B '{source_name}' está fora do "
                        f"padrão em relação a '{reference_name}': "
                        f"{'; '.join(differences)}. Padronize os nomes e "
                        "a quantidade de colunas antes de continuar."
                    )

        if missing_epimed_references:
            missing_months = ", ".join(
                dict.fromkeys(missing_epimed_references)
            )
            raise ValueError(
                "Não encontrei arquivos ou abas da Base B selecionados para "
                f"todos os períodos da Base A. Sem correspondência para: "
                f"{missing_months}."
            )

        if not matched_epimed_sources:
            raise ValueError(
                "Não encontrei arquivos ou abas da Base B correspondentes "
                "às planilhas da Base A."
            )

        if headerless_sources:
            if not epimed_schemas:
                raise ValueError(
                    "Há um arquivo da Base B sem cabeçalho identificável, mas "
                    "não existe outro arquivo com cabeçalho para inferir "
                    "os nomes das colunas."
                )

            reference_schema = epimed_schemas[0]
            if any(
                schema != reference_schema
                for schema in epimed_schemas[1:]
            ):
                raise ValueError(
                    "Há um arquivo da Base B sem cabeçalho identificável, e "
                    "os cabeçalhos dos outros arquivos não têm a mesma ordem. "
                    "Não é seguro inferir as colunas."
                )

            for (
                source_key,
                epimed_file,
                epimed_sheet,
                df_epimed
            ) in headerless_sources:
                raw_df = pd.read_excel(
                    epimed_file,
                    sheet_name=epimed_sheet or 0,
                    header=None,
                    engine="openpyxl"
                )
                if len(raw_df.columns) != len(reference_schema):
                    raise ValueError(
                        f"O arquivo da Base B '{epimed_file.name}' parece "
                        f"estar sem cabeçalho e possui "
                        f"{len(raw_df.columns)} colunas, enquanto os outros "
                        f"meses possuem {len(reference_schema)}. Não é "
                        "seguro inferir os campos. Corrija o arquivo de "
                        "origem para incluir cabeçalhos compatíveis com os "
                        "outros meses e gere novamente o XLSX."
                    )
                self._epimed_header_fallbacks[source_key] = (
                    reference_schema
                )
                if epimed_columns is None:
                    epimed_columns = reference_schema
                else:
                    available = set(reference_schema)
                    epimed_columns = [
                        column
                        for column in epimed_columns
                        if column in available
                    ]

        if not epimed_columns:
            raise ValueError(
                "Os arquivos ou abas da Base B correspondentes não têm uma "
                "coluna comum. Confira os cabeçalhos."
            )

        return cultura_columns, epimed_columns

    def _clean_columns(
        self,
        df
    ):

        df.columns = (
            df.columns
            .astype(str)
            .str.strip()
        )

        return df

    def _create_key(
        self,
        df,
        column_names: str | list[str]
    ):
        columns = (
            [column_names]
            if isinstance(column_names, str)
            else column_names
        )
        normalized_columns = [
            df[column].apply(self.normalizer.normalize)
            for column in columns
        ]
        if len(normalized_columns) == 1:
            df["CHAVE"] = normalized_columns[0]
        else:
            df["CHAVE"] = [
                self._serialize_key(values)
                if all(values)
                else ""
                for values in zip(*normalized_columns)
            ]

        return df

    @staticmethod
    def _serialize_key(values: tuple[str, ...]) -> str:
        if len(values) == 1:
            return values[0]
        return json.dumps(
            values,
            ensure_ascii=False,
            separators=(",", ":")
        )

    def _extract_month(
        self,
        sheet_name
    ):

        normalized = unidecode(sheet_name).upper()
        tokens = set(
            re.findall(
                r"[A-Z]+",
                normalized
            )
        )

        for mes in self.MESES:

            if (
                mes in normalized
                or tokens.intersection(
                    self.ABREVIACOES_MESES[mes]
                )
            ):
                return mes

        return None

    def _epimed_sheet_names(
        self,
        epimed_file: Path
    ):
        if epimed_file not in self._epimed_sheet_cache:
            try:
                with pd.ExcelFile(
                    epimed_file,
                    engine="openpyxl"
                ) as workbook:
                    self._epimed_sheet_cache[epimed_file] = (
                        workbook.sheet_names
                    )
            except Exception as ex:
                raise ValueError(
                    f"Não foi possível ler o arquivo da Base B "
                    f"'{epimed_file.name}': {ex}"
                ) from ex

        return self._epimed_sheet_cache[epimed_file]

    def _find_epimed_sheet(
        self,
        epimed_file: Path,
        month: str
    ):
        for sheet_name in self._epimed_sheet_names(epimed_file):
            if self._extract_month(sheet_name) == month:
                return sheet_name

        return None

    def _find_epimed_source(
        self,
        xlsx_folder: Path,
        reference_name: str,
        epimed_files: list[Path] | None = None
    ):
        month = self._extract_month(reference_name)
        if not month:
            return None, None

        aliases = self.ABREVIACOES_MESES[month] | {month}
        files = sorted(
            (
                epimed_files
                if epimed_files is not None
                else xlsx_folder.glob("*.xlsx")
            ),
            key=lambda file: file.name.casefold()
        )

        named_candidates = []
        for epimed_file in files:
            tokens = set(
                re.findall(
                    r"[A-Z]+",
                    unidecode(epimed_file.stem).upper()
                )
            )
            if tokens.intersection(aliases):
                named_candidates.append(epimed_file)

        for epimed_file in files:
            sheet_name = self._find_epimed_sheet(epimed_file, month)
            if sheet_name:
                return epimed_file, sheet_name

        if named_candidates:
            return named_candidates[0], None

        return None, None

    def _get_consolidated_epimed_source(
        self,
        cultura_references,
        epimed_files: list[Path] | None
    ):
        if epimed_files is None:
            return None

        unique_files = {}
        for epimed_file in epimed_files:
            path = Path(epimed_file)
            unique_files.setdefault(path.resolve(), path)
        if len(unique_files) != 1:
            return None

        epimed_file = next(iter(unique_files.values()))
        file_tokens = set(
            re.findall(
                r"[A-Z]+",
                unidecode(epimed_file.stem).upper()
            )
        )
        file_months = {
            month
            for month in self.MESES
            if month in unidecode(epimed_file.stem).upper()
            or file_tokens.intersection(
                self.ABREVIACOES_MESES[month]
            )
        }
        if len(file_months) == 1:
            return None

        sheet_names = [
            sheet_name
            for sheet_name in self._epimed_sheet_names(epimed_file)
            if not self._is_export_sheet(sheet_name)
        ]
        if (
            len(sheet_names) != 1
            or self._extract_month(sheet_names[0]) is not None
        ):
            return None

        has_unmatched_reference = any(
            self._find_epimed_source(
                epimed_file.parent,
                reference_name,
                [epimed_file]
            )[0] is None
            for reference_name in cultura_references
        )
        if not has_unmatched_reference:
            return None

        return epimed_file, sheet_names[0]

    def _find_epimed_file(
        self,
        xlsx_folder: Path,
        sheet_name: str
    ):
        epimed_file, _ = self._find_epimed_source(
            xlsx_folder,
            sheet_name
        )
        return epimed_file

    def _unique_sheet_name(
        self,
        requested_name: str,
        existing_names: set[str]
    ):
        base_name = re.sub(
            r"[\[\]:*?/\\]",
            "_",
            requested_name
        ).strip().strip("'")[:31]

        if not base_name:
            base_name = "Dados"

        candidate = base_name
        suffix_number = 2
        while candidate.casefold() in existing_names:
            suffix = f"_{suffix_number}"
            candidate = f"{base_name[:31 - len(suffix)]}{suffix}"
            suffix_number += 1

        existing_names.add(candidate.casefold())
        return candidate

    def _find_linkage_candidates(
        self,
        prepared_abas: list[tuple[str, str, pd.DataFrame, pd.DataFrame | None]],
        cultura_columns: list[str],
        epimed_columns: list[str]
    ) -> list[LinkageCandidate]:
        candidates = []

        def keyed_values(df, columns):
            records = {}
            source_values = [
                df[column].tolist()
                for column in columns
            ]
            for values in zip(*source_values):
                normalized = tuple(
                    self.normalizer.normalize(value)
                    for value in values
                )
                if not all(normalized):
                    continue
                key = self._serialize_key(normalized)
                records.setdefault(
                    key,
                    (
                        normalized[0],
                        str(values[0]).strip(),
                        normalized[1:],
                        tuple(
                            str(value).strip()
                            for value in values[1:]
                        )
                    )
                )
            return records

        for group_index, (
            _,
            group_name,
            df_cultura,
            df_epimed
        ) in enumerate(prepared_abas):
            if df_epimed is None:
                continue

            cultura_records = keyed_values(
                df_cultura,
                cultura_columns
            )
            if not cultura_records:
                continue

            cultura_names_by_secondary = {}
            for key, (
                primary_key,
                display_name,
                secondary,
                secondary_display
            ) in (
                cultura_records.items()
            ):
                cultura_names_by_secondary.setdefault(
                    secondary,
                    {}
                ).setdefault(
                    primary_key,
                    (key, display_name, secondary_display)
                )

            epimed_records = keyed_values(
                df_epimed,
                epimed_columns
            )
            for epimed_key, (
                primary_key,
                epimed_name,
                secondary,
                secondary_display
            ) in epimed_records.items():
                if epimed_key in cultura_records:
                    continue

                cultura_names = cultura_names_by_secondary.get(
                    secondary,
                    {}
                )
                if not cultura_names:
                    continue

                matches = process.extract(
                    primary_key,
                    list(cultura_names),
                    scorer=fuzz.token_sort_ratio,
                    limit=self.LINKAGE_CANDIDATES_PER_PATIENT,
                    score_cutoff=self.LINKAGE_MINIMUM_SCORE
                )
                candidates.extend(
                    LinkageCandidate(
                        group_index=group_index,
                        group_name=group_name,
                        epimed_key=epimed_key,
                        cultura_key=cultura_names[cultura_key][0],
                        epimed_name=epimed_name,
                        cultura_name=cultura_names[cultura_key][1],
                        score=float(score),
                        additional_values=tuple(
                            (
                                cultura_column,
                                cultura_value,
                                epimed_column,
                                epimed_value
                            )
                            for (
                                cultura_column,
                                cultura_value,
                                epimed_column,
                                epimed_value
                            ) in zip(
                                cultura_columns[1:],
                                cultura_names[cultura_key][2],
                                epimed_columns[1:],
                                secondary_display
                            )
                        )
                    )
                    for cultura_key, score, _ in matches
                )

        return candidates

    def execute(
        self,
        cultura_folder: Path,
        epimed_xlsx_folder: Path,
        output_folder: Path,
        cultura_file: Path | None = None,
        cultura_column: str = "INICIAL DO PACIENTE",
        cultura_files: list[Path] | None = None,
        epimed_column: str = "Paciente",
        epimed_files: list[Path] | None = None,
        progress_callback: Callable[[int], None] | None = None,
        output_filename: str | None = None,
        match_mode: str = "exact",
        linkage_review_callback: (
            Callable[
                [list[LinkageCandidate]],
                list[LinkageCandidate] | None
            ]
            | None
        ) = None,
        column_pairs: list[tuple[str, str]] | None = None
    ) -> Path | None:
        if match_mode not in {"exact", "linkage"}:
            raise ValueError(
                "O modo de cruzamento deve ser 'exact' ou 'linkage'."
            )
        if match_mode == "linkage" and linkage_review_callback is None:
            raise ValueError(
                "O modo Linkage requer a revisão manual dos candidatos."
            )

        if cultura_files is not None:
            files = [Path(file) for file in cultura_files]
        elif cultura_file is None:
            files = [self._find_cultura_file(cultura_folder)]
        else:
            files = [Path(cultura_file)]

        files = list(
            dict.fromkeys(file.resolve() for file in files)
        )
        if not files:
            raise ValueError(
                "Nenhum arquivo XLSX da Base A foi informado."
            )

        selected_column_pairs = (
            column_pairs
            if column_pairs is not None
            else [(cultura_column, epimed_column)]
        )
        if not selected_column_pairs:
            raise ValueError(
                "Selecione ao menos um par de colunas para o cruzamento."
            )
        if any(
            len(pair) != 2 or not pair[0] or not pair[1]
            for pair in selected_column_pairs
        ):
            raise ValueError(
                "Cada par de cruzamento deve conter uma coluna da Base A "
                "e uma coluna da Base B."
            )
        selected_cultura_columns = [
            pair[0]
            for pair in selected_column_pairs
        ]
        selected_epimed_columns = [
            pair[1]
            for pair in selected_column_pairs
        ]

        def culture_file_sort_key(file):
            month = self._extract_month(file.stem)
            month_index = (
                self.MESES.index(month)
                if month
                else len(self.MESES)
            )
            return month_index, file.name.casefold()

        files.sort(key=culture_file_sort_key)
        cultura_abas = []

        for file_index, cultura_file in enumerate(files, start=1):
            abas = self._read_cultura_sheets(cultura_file)

            for sheet_name, df_hj in abas:
                missing_columns = [
                    column
                    for column in selected_cultura_columns
                    if column not in df_hj.columns
                ]
                if missing_columns:
                    available_columns = ", ".join(
                        str(column)
                        for column in df_hj.columns
                    )
                    raise ValueError(
                        f"As colunas selecionadas da Base A "
                        f"({', '.join(missing_columns)}) não foram "
                        f"encontradas na planilha '{cultura_file.name}', "
                        f"aba '{sheet_name}'. Colunas disponíveis: "
                        f"{available_columns or 'nenhuma'}."
                    )

                sheet_month = self._extract_month(sheet_name)
                reference_name = (
                    sheet_name
                    if sheet_month
                    else cultura_file.stem
                )
                output_sheet_name = (
                    sheet_name
                    if sheet_month
                    else cultura_file.stem
                )
                cultura_abas.append(
                    (
                        reference_name,
                        output_sheet_name,
                        df_hj
                    )
                )
            if progress_callback is not None:
                progress_callback(
                    round(file_index * 25 / len(files))
                )

        if not cultura_abas:
            raise ValueError(
                "Não encontrei abas processáveis nas planilhas da Base A."
            )

        self._epimed_sheet_cache.clear()
        consolidated_epimed_source = (
            self._get_consolidated_epimed_source(
                [
                    reference_name
                    for reference_name, _, _ in cultura_abas
                ],
                epimed_files
            )
        )
        if consolidated_epimed_source is not None:
            combined_cultura = pd.concat(
                [
                    df_cultura
                    for _, _, df_cultura in cultura_abas
                ],
                ignore_index=True,
                sort=False
            )
            cultura_abas = [
                (
                    "GERAL",
                    "CRUZAMENTO",
                    combined_cultura
                )
            ]

        prepared_abas = []
        total_abas = len(cultura_abas)
        for aba_index, (
            reference_name,
            output_sheet_name,
            df_hj
        ) in enumerate(cultura_abas, start=1):
            if consolidated_epimed_source is not None:
                epimed_file, epimed_sheet = (
                    consolidated_epimed_source
                )
            else:
                epimed_file, epimed_sheet = self._find_epimed_source(
                    epimed_xlsx_folder,
                    reference_name,
                    epimed_files
                )

            if epimed_file is None:
                prepared_abas.append(
                    (
                        reference_name,
                        output_sheet_name,
                        df_hj,
                        None
                    )
                )
                if progress_callback is not None:
                    progress_callback(
                        25 + round(30 * aba_index / total_abas)
                    )
                continue

            try:
                source_key = (epimed_file, epimed_sheet or 0)
                fallback_columns = self._epimed_header_fallbacks.get(
                    source_key
                )
                df_epi = self._read_epimed_sheet(
                    epimed_file,
                    epimed_sheet,
                    fallback_columns=fallback_columns
                )
            except Exception as ex:
                raise ValueError(
                    f"Não foi possível ler os dados da Base B "
                    f"'{epimed_file.name}': {ex}"
                ) from ex

            df_epi = self._clean_columns(df_epi)
            if (
                fallback_columns is None
                and self._header_looks_like_data(df_epi)
            ):
                raise ValueError(
                    f"O arquivo da Base B '{epimed_file.name}' parece estar "
                    "sem cabeçalho. Execute novamente a identificação dos "
                    "campos antes de gerar a base."
                )
            missing_columns = [
                column
                for column in selected_epimed_columns
                if column not in df_epi.columns
            ]
            if missing_columns:
                epimed_tab = (
                    f", aba '{epimed_sheet}'"
                    if epimed_sheet
                    else ""
                )
                raise ValueError(
                    f"As colunas selecionadas da Base B "
                    f"({', '.join(missing_columns)}) não foram "
                    f"encontradas no arquivo '{epimed_file.name}'"
                    f"{epimed_tab}."
                )

            prepared_abas.append(
                (
                    reference_name,
                    output_sheet_name,
                    df_hj,
                    df_epi
                )
            )
            if progress_callback is not None:
                progress_callback(
                    25 + round(30 * aba_index / total_abas)
                )

        approved_linkage = {}
        if match_mode == "linkage":
            candidates = self._find_linkage_candidates(
                prepared_abas,
                selected_cultura_columns,
                selected_epimed_columns
            )
            approved_candidates = linkage_review_callback(candidates)
            if approved_candidates is None:
                return None

            candidate_set = set(candidates)
            for candidate in approved_candidates:
                if candidate not in candidate_set:
                    raise ValueError(
                        "A revisão retornou um candidato que não foi "
                        "apresentado para aprovação."
                    )

                linkage_key = (
                    candidate.group_index,
                    candidate.epimed_key
                )
                if linkage_key in approved_linkage:
                    raise ValueError(
                        "Só é permitido aprovar uma sugestão por paciente "
                        "da Base B."
                    )
                approved_linkage[linkage_key] = candidate.cultura_key

        if progress_callback is not None:
            progress_callback(55)

        output_file = output_folder / (
            output_filename or self.get_output_filename()
        )

        self.logs.clear()

        self.nao_encontrados_geral.clear()

        used_sheet_names = {
            "log",
            "registros_nao_encontrados"
        }
        quantidade_abas = 0

        with pd.ExcelWriter(
            output_file,
            engine="openpyxl"
        ) as writer:

            for aba_index, (
                _reference_name,
                requested_sheet_name,
                df_hj,
                df_epi
            ) in enumerate(prepared_abas, start=1):
                if df_epi is None:
                    self.logs.append(
                        ExecutionLog(
                            mes=requested_sheet_name,
                            total_epimed=0,
                            encontrados=0,
                            nao_encontrados=0
                        )
                    )

                    if progress_callback is not None:
                        progress_callback(
                            55 + round(40 * aba_index / len(prepared_abas))
                        )
                    continue

                sheet_name = self._unique_sheet_name(
                    requested_sheet_name,
                    used_sheet_names
                )

                df_hj = (
                    self._create_key(
                        df_hj,
                        selected_cultura_columns
                    )
                )

                df_epi = (
                    self._create_key(
                        df_epi,
                        selected_epimed_columns
                    )
                )
                epimed_linkage = {
                    epimed_key: cultura_key
                    for (group_index, epimed_key), cultura_key
                    in approved_linkage.items()
                    if group_index == aba_index - 1
                }
                if epimed_linkage:
                    df_epi["CHAVE"] = df_epi["CHAVE"].replace(
                        epimed_linkage
                    )

                match_column = "__CULTURA_MATCH__"
                while (
                    match_column in df_hj.columns
                    or match_column in df_epi.columns
                ):
                    match_column += "_"

                df_hj[match_column] = df_hj["CHAVE"].ne("")

                df_hj = df_hj[
                    df_hj["CHAVE"] != ""
                ]

                df_epi = df_epi[
                    df_epi["CHAVE"] != ""
                ]

                resultado = pd.merge(
                    df_epi,
                    df_hj,
                    how="left",
                    on="CHAVE",
                    suffixes=(
                        "",
                        "_CULTURA"
                    )
                )

                matched_mask = (
                    resultado[match_column]
                    .astype("boolean")
                    .fillna(False)
                )
                nao_encontrados = resultado.loc[
                    ~matched_mask
                ].copy()

                nao_encontrados[
                    "MES"
                ] = sheet_name

                if (
                    len(
                        nao_encontrados
                    ) > 0
                ):

                    self.nao_encontrados_geral.append(
                        nao_encontrados
                    )

                encontrados = int(matched_mask.sum())

                self.logs.append(

                    ExecutionLog(
                        mes=sheet_name,
                        total_epimed=len(
                            resultado
                        ),
                        encontrados=encontrados,
                        nao_encontrados=len(
                            nao_encontrados
                        )
                    )
                )

                resultado.drop(
                    columns=["CHAVE", match_column],
                    errors="ignore",
                    inplace=True
                )
                resultado.to_excel(
                    writer,
                    sheet_name=sheet_name[:31],
                    index=False
                )

                quantidade_abas += 1
                if progress_callback is not None:
                    progress_callback(
                        55 + round(40 * aba_index / len(prepared_abas))
                    )

            self._create_log_sheet(
                writer
            )

            self._create_not_found_sheet(
                writer
            )

            if quantidade_abas == 0:

                pd.DataFrame(
                    {
                        "Mensagem": [
                            "Nenhuma aba processada."
                        ]
                    }
                ).to_excel(
                    writer,
                    sheet_name="LOG"
                )

        if progress_callback is not None:
            progress_callback(100)

        return output_file

    def _create_log_sheet(
        self,
        writer
    ):

        if not self.logs:
            return

        data = []

        for item in self.logs:

            data.append(
                {
                    "Mes": item.mes,
                    "Total Base B": item.total_epimed,
                    "Encontrados": item.encontrados,
                    "Nao Encontrados": item.nao_encontrados
                }
            )

        pd.DataFrame(
            data
        ).to_excel(
            writer,
            sheet_name="LOG",
            index=False
        )

    def _create_not_found_sheet(
        self,
        writer
    ):

        if not self.nao_encontrados_geral:
            return

        df = pd.concat(
            self.nao_encontrados_geral,
            ignore_index=True
        )

        df.to_excel(
            writer,
            sheet_name="REGISTROS_NAO_ENCONTRADOS",
            index=False
        )