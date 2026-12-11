from fastapi import APIRouter, File, Form, UploadFile

from app.config import APP_VERSION
from app.infrastructure.mdb_reader import salvar_upload_temporario
from app.schemas import HealthResponse, InspecaoResponse, ProjetoAnaliseResponse
from app.services.analyzer import analisar_mdb, inspecionar_mdb

router = APIRouter()


@router.get("/health", response_model=HealthResponse, tags=["Sistema"])
def health_check() -> HealthResponse:
    """Verifica se a API está ativa e respondendo."""
    return HealthResponse(status="ok", version=APP_VERSION)


@router.post(
    "/api/v1/projetos/inspecionar",
    response_model=InspecaoResponse,
    tags=["Projetos"],
    summary="Inspeciona o arquivo .MDB antes da análise completa",
)
async def inspecionar_projeto(
    arquivo: UploadFile = File(..., description="Arquivo .MDB ou .ACCDB do projeto."),
) -> InspecaoResponse:
    """
    Lê rapidamente o ambiente e verifica se o arquivo possui `PERFIL ESPECIAL`
    ou `VIDRO ESPECIAL`. Útil para o front-end exibir campos extras somente quando necessário.
    """
    async with salvar_upload_temporario(arquivo) as caminho_temporario:
        return inspecionar_mdb(caminho_temporario)


@router.post(
    "/api/v1/projetos/analisar",
    response_model=ProjetoAnaliseResponse,
    tags=["Projetos"],
    summary="Analisa o arquivo .MDB e retorna dados prontos para gráficos e impressão",
)
async def analisar_projeto(
    arquivo: UploadFile = File(..., description="Arquivo .MDB ou .ACCDB do projeto."),
    cliente: str = Form(default="", description="Nome do cliente para o cabeçalho."),
    cor_especial: str | None = Form(
        default=None,
        description="Cor aplicada quando o projeto possui PERFIL ESPECIAL (opcional).",
    ),
    cor_vidro_especial: str | None = Form(
        default=None,
        description="Cor aplicada quando há VIDRO ESPECIAL em portas Verticale (opcional).",
    ),
) -> ProjetoAnaliseResponse:
    """
    Processa o arquivo `.MDB` e retorna:
    - `cabecalho`: ambiente, cliente, valores totais e cor do puxador;
    - `resumo`: contadores agregados para cards do dashboard;
    - `chapas` e `abs`: itens com percentual calculado para gráficos;
    - `modulos`, `ferragens`, `perfis`: listagens prontas para impressão;
    - `portas_mdf`: todas as portas e frentes de gaveta em MDF;
    - `portas_perfil`: todas as portas de perfil Verticale (vidro, vidro especial e MDF).
    """
    async with salvar_upload_temporario(arquivo) as caminho_temporario:
        return analisar_mdb(
            caminho_temporario,
            cliente=cliente,
            cor_especial=cor_especial,
            cor_vidro_especial=cor_vidro_especial,
        )
