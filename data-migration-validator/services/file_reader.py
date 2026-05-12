"""File reading service for Excel and CSV uploads."""

from io import BytesIO

import pandas as pd

from utils.logger import setup_logger

logger = setup_logger(__name__)

_CSV_ENCODINGS = ["utf-8", "utf-8-sig", "latin-1", "cp1252"]


class FileReader:
    """Reads uploaded files (Excel / CSV) into pandas DataFrames."""

    def read_file(self, uploaded_file) -> pd.DataFrame:
        """
        Dispatch to the correct reader based on file extension.

        Returns a DataFrame with original dtypes inferred by pandas
        (NOT forced to str, so validators can do type-aware comparison).
        """
        name = uploaded_file.name.lower()
        logger.info("Reading file: %s", uploaded_file.name)

        if name.endswith(".csv"):
            return self._read_csv(uploaded_file)

        if name.endswith((".xlsx", ".xls")):
            return self._read_excel(uploaded_file)

        raise ValueError(f"Formato não suportado: '{uploaded_file.name}'. Use .xlsx, .xls ou .csv.")

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _read_excel(self, uploaded_file) -> pd.DataFrame:
        content = uploaded_file.read()
        buf = BytesIO(content)

        try:
            xl = pd.ExcelFile(buf)
        except Exception as exc:
            raise ValueError(f"Não foi possível abrir o arquivo Excel: {exc}") from exc

        sheet = xl.sheet_names[0]
        if len(xl.sheet_names) > 1:
            logger.info(
                "Arquivo com múltiplas abas; usando a primeira: '%s'", sheet
            )

        # Reuse the open ExcelFile object to avoid reading the buffer a second time
        df = xl.parse(sheet)
        df.columns = [str(c).strip() for c in df.columns]
        logger.info("Lidos %d registros, %d colunas da aba '%s'", len(df), len(df.columns), sheet)
        return df

    def _read_csv(self, uploaded_file) -> pd.DataFrame:
        content = uploaded_file.read()

        for enc in _CSV_ENCODINGS:
            try:
                df = pd.read_csv(BytesIO(content), encoding=enc)
                df.columns = [str(c).strip() for c in df.columns]
                logger.info(
                    "Lidos %d registros, %d colunas (encoding=%s)", len(df), len(df.columns), enc
                )
                return df
            except UnicodeDecodeError:
                continue
            except Exception as exc:
                raise ValueError(f"Erro ao ler CSV: {exc}") from exc

        raise ValueError(
            "Não foi possível decodificar o CSV. Tente salvar com codificação UTF-8."
        )
