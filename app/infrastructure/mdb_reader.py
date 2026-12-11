from contextlib import asynccontextmanager, closing
from pathlib import Path
from typing import AsyncIterator
import tempfile

from fastapi import UploadFile
import pandas as pd
import pyodbc

from app.config import (
    ACCESS_ODBC_DRIVER,
    ALLOWED_EXTENSIONS,
    MAX_UPLOAD_SIZE_BYTES,
    WORK_BASE_COLUMNS,
    WORK_COLUMNS,
)


class MdbReadError(Exception):
    """Erro ao conectar ou ler dados de um arquivo Microsoft Access (.MDB)."""


class MdbInvalidFormatError(MdbReadError):
    """Erro de validação quando o arquivo enviado não é um .MDB/.ACCDB válido."""


def _fetch_table(cursor: pyodbc.Cursor, table_name: str) -> pd.DataFrame:
    cursor.execute(f"SELECT * FROM [{table_name}]")
    columns = [col[0] for col in cursor.description]
    rows = cursor.fetchall()
    return pd.DataFrame.from_records(rows, columns=columns)


def ler_tabelas_mdb(caminho_arquivo: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Lê as tabelas WORK e Status de um banco Access e retorna seus DataFrames."""
    if not caminho_arquivo.exists():
        raise MdbInvalidFormatError(f"Arquivo não encontrado: {caminho_arquivo}")

    conn_str = f"Driver={{{ACCESS_ODBC_DRIVER}}};DBQ={caminho_arquivo};"

    try:
        with closing(pyodbc.connect(conn_str)) as conexao:
            with closing(conexao.cursor()) as cursor:
                df_work = _fetch_table(cursor, "WORK")
                df_status = _fetch_table(cursor, "Status")
    except pyodbc.Error as exc:
        raise MdbReadError(
            f"Falha ao ler o banco Access '{caminho_arquivo.name}': {exc}"
        ) from exc

    if len(df_work.columns) == len(WORK_BASE_COLUMNS):
        df_work.columns = WORK_BASE_COLUMNS
        df_work["Item"] = None
    elif len(df_work.columns) == len(WORK_COLUMNS):
        df_work.columns = WORK_COLUMNS
    else:
        raise MdbInvalidFormatError(
            f"A tabela WORK possui {len(df_work.columns)} colunas; "
            f"eram esperadas {len(WORK_BASE_COLUMNS)} ou {len(WORK_COLUMNS)}."
        )

    return df_work, df_status


@asynccontextmanager
async def salvar_upload_temporario(upload: UploadFile) -> AsyncIterator[Path]:
    """Valida e salva o arquivo .MDB enviado em um caminho temporário, limpando ao final."""
    filename = upload.filename or ""
    suffix = Path(filename).suffix.lower()

    if suffix not in ALLOWED_EXTENSIONS:
        raise MdbInvalidFormatError(
            f"Formato inválido '{suffix or 'sem extensão'}'. "
            f"Envie um arquivo {', '.join(ALLOWED_EXTENSIONS)}."
        )

    conteudo = await upload.read()
    if not conteudo:
        raise MdbInvalidFormatError("O arquivo enviado está vazio.")

    if len(conteudo) > MAX_UPLOAD_SIZE_BYTES:
        limite_mb = MAX_UPLOAD_SIZE_BYTES // (1024 * 1024)
        raise MdbInvalidFormatError(
            f"O arquivo excede o limite máximo permitido de {limite_mb} MB."
        )

    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp_file:
            tmp_file.write(conteudo)
            tmp_path = Path(tmp_file.name)
        yield tmp_path
    finally:
        if tmp_path is not None and tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
