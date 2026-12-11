from typing import Literal
from pydantic import BaseModel, Field


class HealthResponse(BaseModel):
    status: str = "ok"
    version: str


class InspecaoResponse(BaseModel):
    ambiente: str = Field(..., description="Nome do ambiente extraído da tabela Status.")
    possui_perfil_especial: bool = Field(
        ...,
        description="Indica se o projeto contém PERFIL ESPECIAL e precisa de definição de cor.",
    )
    possui_vidro_especial: bool = Field(
        ...,
        description="Indica se o projeto contém VIDRO ESPECIAL nas portas de perfil.",
    )
    total_registros: int = Field(..., description="Quantidade total de registros na tabela WORK.")


class AmbienteCabecalho(BaseModel):
    ambiente: str = Field(..., description="Nome do ambiente (WorkCommessa).")
    cliente: str = Field(..., description="Nome do cliente em caixa alta.")
    valor_total: float = Field(..., description="Valor total bruto dos itens Tipo 0.")
    valor_total_modulos: float = Field(..., description="Valor total dos módulos filtrados.")
    cor_puxador: list[str] = Field(
        default_factory=list,
        description="Cores de perfil/puxador identificadas no projeto.",
    )
    requer_cor_especial: bool = Field(
        ...,
        description="Indica se há PERFIL ESPECIAL ainda sem cor definida.",
    )
    cor_especial_aplicada: str | None = Field(
        default=None,
        description="Cor aplicada ao PERFIL ESPECIAL, quando informada.",
    )
    requer_cor_vidro_especial: bool = Field(
        ...,
        description="Indica se há VIDRO ESPECIAL nas portas de perfil ainda sem cor definida.",
    )
    cor_vidro_especial_aplicada: str | None = Field(
        default=None,
        description="Cor aplicada ao VIDRO ESPECIAL, quando informada.",
    )


class ResumoProjeto(BaseModel):
    total_modulos: int
    total_chapas: float
    total_area_chapas_m2: float
    total_abs_metros: float
    total_ferragens_tipos: int
    total_ferragens_unidades: int
    total_perfis_pecas: int
    total_portas_mdf: int
    total_frentes_mdf: int
    total_portas_perfil: int


class ModuloItem(BaseModel):
    item: int | None = Field(
        default=None,
        description="Número do item/módulo na produção (coluna Item do .MDB).",
    )
    codigo: str
    quantidade: int
    largura: int
    profundidade: int
    altura: int
    preco: float


class ChapaItem(BaseModel):
    chapa: str
    area_m2: float = Field(..., description="Área total calculada em m².")
    quantidade: float = Field(..., description="Quantidade estimada de chapas (área / 5.06).")
    percentual: float = Field(
        ...,
        description="Participação percentual desta chapa sobre a área total (pronto para gráficos).",
    )


class AbsItem(BaseModel):
    codigo: str
    metragem: float = Field(..., description="Metragem total em metros.")
    percentual: float = Field(
        ...,
        description="Participação percentual desta fita ABS sobre a metragem total.",
    )


class FerragemItem(BaseModel):
    codigo: str
    descricao: str
    quantidade: int
    largura: int | None = Field(
        default=None, description="Largura em mm (preenchida para Divisor e Protetor Stucco)."
    )
    profundidade: int | None = Field(
        default=None,
        description="Profundidade em mm (preenchida para Divisor e Protetor Stucco).",
    )
    altura: int | None = Field(
        default=None, description="Altura em mm (preenchida para Divisor e Protetor Stucco)."
    )
    medidas: str | None = Field(
        default=None,
        description="Resumo formatado das medidas válidas (ex.: '750 x 480 mm').",
    )


class PerfilItem(BaseModel):
    codigo: str
    descricao: str
    quantidade: int
    largura: int


class PortaMdfItem(BaseModel):
    tipo: Literal["PORTA", "FRENTE"] = Field(
        ..., description="Classificação da peça: PORTA ou FRENTE (gaveta/falsa)."
    )
    codigo: str
    descricao: str
    quantidade: int
    altura: int = Field(..., description="Medida no sentido do veio / altura da peça (mm).")
    largura: int = Field(..., description="Medida transversal / largura da peça (mm).")
    espessura: int = Field(..., description="Espessura da chapa MDF (mm).")
    material: str | None = Field(
        default=None,
        description="Chapa/cor de MDF vinculada à peça (ex.: 18_ORLA).",
    )
    perfil: str | None = Field(
        default=None,
        description="Perfil/puxador vinculado à peça, quando aplicável.",
    )
    itens: list[int] = Field(
        default_factory=list,
        description="Números dos módulos (coluna Item) aos quais esta peça pertence.",
    )


class PortaPerfilItem(BaseModel):
    id: int
    item: int | None = Field(
        default=None,
        description="Número do módulo (coluna Item) ao qual esta porta Verticale pertence.",
    )
    codigo: str
    descricao: str
    quantidade: int
    largura: int
    altura: int
    acabamento: str | None = Field(
        default=None,
        description="Acabamento interno da porta Verticale (vidro, MDF ou misto).",
    )


class ProjetoAnaliseResponse(BaseModel):
    cabecalho: AmbienteCabecalho
    resumo: ResumoProjeto
    modulos: list[ModuloItem]
    chapas: list[ChapaItem]
    abs: list[AbsItem]
    ferragens: list[FerragemItem]
    perfis: list[PerfilItem]
    portas_mdf: list[PortaMdfItem] = Field(
        ..., description="Listagem completa de portas e frentes em MDF."
    )
    portas_perfil: list[PortaPerfilItem] = Field(
        ..., description="Listagem completa de portas em perfil Verticale."
    )
