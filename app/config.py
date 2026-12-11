import os

APP_TITLE = "Development System API"
APP_DESCRIPTION = (
    "API REST para análise de projetos de marcenaria a partir de arquivos .MDB "
    "(Microsoft Access), retornando dados estruturados para gráficos, dashboards "
    "e listagens de impressão."
)
APP_VERSION = "2.0.0"

# CORS: em produção, configure CORS_ORIGINS="https://seu-front.com,http://localhost:5173"
_raw_origins = os.getenv("CORS_ORIGINS", "*")
CORS_ORIGINS: list[str] = [
    origin.strip() for origin in _raw_origins.split(",") if origin.strip()
]

# Banco Access / Upload
ACCESS_ODBC_DRIVER = os.getenv(
    "ACCESS_ODBC_DRIVER",
    "Microsoft Access Driver (*.mdb, *.accdb)",
)
ALLOWED_EXTENSIONS = (".mdb", ".accdb")
MAX_UPLOAD_SIZE_BYTES = int(os.getenv("MAX_UPLOAD_SIZE_MB", "50")) * 1024 * 1024

# Estrutura esperada da tabela WORK
WORK_BASE_COLUMNS = [
    "Progressivo",
    "ID",
    "Nivel",
    "Tipo",
    "Ordem",
    "Codigo",
    "Descricao",
    "Quantidade",
    "Largura",
    "Profundidade",
    "Altura",
    "Preco",
]
WORK_COLUMNS = [*WORK_BASE_COLUMNS, "Item"]

# Regras de negócio: Módulos (Tipo 0)
MODULO_DESCRICAO_EXCLUIR = ("GEOMETRIA", "BANCADA", "PERFIL")
MODULO_CODIGO_EXCLUIR = ("TM1",)

# Regras de negócio: Chapas (Tipo 2)
AREA_CHAPA_M2 = 5.06
CHAPA_SUBSTITUICOES = {
    "LACA_FOSCA": "BEIGE",
    "LACA_BRILHANTE": "BEIGE",
}
CHAPA_CODIGO_EXCLUIR = ("30_", "33_", "36_", "45_", "54_", "60_", "SOBRA")

# Regras de negócio: ABS / Fita de Borda (Tipo 3)
ABS_CODIGO_EXCLUIR = ("PERFIL", "FRISO")
ABS_SUBSTITUICOES = {
    "FITA": "ABS",
}

# Regras de negócio: Ferragens (Tipo 4)
FERRAGEM_CODIGO_EXCLUIR = (
    "PERFIL",
    "VIDRO_4MM",
    "CABIDEIRO",
    "LACA_FOSCA_XZ",
    "TESTEIRA",
    "RAFFINATA",
    "CURVO",
    "RITRATO",
    "USINAGEM",
    "RIPA",
    "EZDOOR_707100505N",
    "EZDOOR_707300506N",
    "METALON",
    "TRILHO_PORTA_PASSAGEM",
)
FERRAGEM_PREFIXOS_REMOVER = ("43570_",)
FERRAGEM_EXIBIR_MEDIDAS = ("DIVISOR", "STUCCO", "ESTUCO")

# Regras de negócio: Perfis e Puxadores
PERFIL_CODIGO_INCLUIR = ("PERFIL", "CABIDE", "CABIDEIRO", "ALINEATTO/VOLARE")
PERFIL_DESCRICAO_INCLUIR = ("TRILHO",)
PERFIL_DESCRICAO_EXCLUIR = ("PENTEADEIRA", "3446")
PERFIL_SAPATEIRA_ACRESCIMO_MM = 3

# Regras de negócio: Portas e Frentes de MDF (Tipo 1)
PORTA_MDF_PREFIXOS = ("PORTA",)
FRENTE_MDF_PREFIXOS = ("FRENTE",)
PORTA_MDF_DESCRICAO_EXCLUIR = (
    "REGUA",
    "BATENTE",
    "TRILHO",
    "GUIA",
    "CAPA",
    "DOBRADICA",
    "DOBRADIÇA",
    "PERFIL",
)

# Regras de negócio: Portas em Perfil (Verticale)
PORTA_PERFIL_CODIGO_INCLUIR = (
    "3446",
    "PERFIL_3345_X",
    "PERFIL_3345_Z",
    "VIDRO",
    "VEGAS",
    "DONOSTIA",
    "NEO 22",
)
PORTA_VIDRO_DESCRICAO_FILTRO = "VIDRO"
PORTA_VIDRO_ESPESSURAS_REMOVER = (" 4MM", " 6MM", " 8MM")
