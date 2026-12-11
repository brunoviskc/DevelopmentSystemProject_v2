from pathlib import Path
import pandas as pd

from app.infrastructure.mdb_reader import ler_tabelas_mdb
from app.schemas import (
    AbsItem,
    AmbienteCabecalho,
    ChapaItem,
    FerragemItem,
    InspecaoResponse,
    ModuloItem,
    PerfilItem,
    PortaMdfItem,
    PortaPerfilItem,
    ProjetoAnaliseResponse,
    ResumoProjeto,
)
from app.services.extractors import (
    extrair_abs,
    extrair_chapas,
    extrair_ferragens,
    extrair_modulos,
    extrair_nome_ambiente,
    extrair_perfis_e_cor_puxador,
    extrair_portas_e_frentes_mdf,
    extrair_portas_perfil,
    extrair_valor_total,
    possui_perfil_especial,
    possui_vidro_especial,
)


def inspecionar_dataframes(
    df_work: pd.DataFrame, df_status: pd.DataFrame
) -> InspecaoResponse:
    return InspecaoResponse(
        ambiente=extrair_nome_ambiente(df_status),
        possui_perfil_especial=possui_perfil_especial(df_work),
        possui_vidro_especial=possui_vidro_especial(df_work),
        total_registros=int(len(df_work)),
    )


def analisar_dataframes(
    df_work: pd.DataFrame,
    df_status: pd.DataFrame,
    cliente: str = "",
    cor_especial: str | None = None,
    cor_vidro_especial: str | None = None,
) -> ProjetoAnaliseResponse:
    ambiente = extrair_nome_ambiente(df_status)
    valor_total = extrair_valor_total(df_work)
    cor_limpa = cor_especial.strip().upper() if cor_especial and cor_especial.strip() else None
    cor_vidro_limpa = (
        cor_vidro_especial.strip().upper()
        if cor_vidro_especial and cor_vidro_especial.strip()
        else None
    )

    modulos_raw, valor_total_modulos = extrair_modulos(df_work)
    chapas_raw, total_chapas, total_area_chapas_m2 = extrair_chapas(df_work)
    abs_raw, total_abs_metros = extrair_abs(df_work)
    ferragens_raw = extrair_ferragens(df_work)
    cores_puxador, perfis_raw, tem_especial = extrair_perfis_e_cor_puxador(
        df_work, cor_especial=cor_limpa
    )
    portas_mdf_raw = extrair_portas_e_frentes_mdf(df_work, cor_especial=cor_limpa)
    portas_perfil_raw, tem_vidro_especial = extrair_portas_perfil(
        df_work, cor_especial=cor_limpa, cor_vidro_especial=cor_vidro_limpa
    )

    cabecalho = AmbienteCabecalho(
        ambiente=ambiente,
        cliente=cliente.strip().upper(),
        valor_total=valor_total,
        valor_total_modulos=valor_total_modulos,
        cor_puxador=cores_puxador,
        requer_cor_especial=tem_especial and cor_limpa is None,
        cor_especial_aplicada=cor_limpa if tem_especial else None,
        requer_cor_vidro_especial=tem_vidro_especial and cor_vidro_limpa is None,
        cor_vidro_especial_aplicada=cor_vidro_limpa if tem_vidro_especial else None,
    )

    resumo = ResumoProjeto(
        total_modulos=sum(item["quantidade"] for item in modulos_raw),
        total_chapas=total_chapas,
        total_area_chapas_m2=total_area_chapas_m2,
        total_abs_metros=total_abs_metros,
        total_ferragens_tipos=len(ferragens_raw),
        total_ferragens_unidades=sum(item["quantidade"] for item in ferragens_raw),
        total_perfis_pecas=sum(item["quantidade"] for item in perfis_raw),
        total_portas_mdf=sum(
            item["quantidade"] for item in portas_mdf_raw if item["tipo"] == "PORTA"
        ),
        total_frentes_mdf=sum(
            item["quantidade"] for item in portas_mdf_raw if item["tipo"] == "FRENTE"
        ),
        total_portas_perfil=sum(item["quantidade"] for item in portas_perfil_raw),
    )

    return ProjetoAnaliseResponse(
        cabecalho=cabecalho,
        resumo=resumo,
        modulos=[ModuloItem(**item) for item in modulos_raw],
        chapas=[ChapaItem(**item) for item in chapas_raw],
        abs=[AbsItem(**item) for item in abs_raw],
        ferragens=[FerragemItem(**item) for item in ferragens_raw],
        perfis=[PerfilItem(**item) for item in perfis_raw],
        portas_mdf=[PortaMdfItem(**item) for item in portas_mdf_raw],
        portas_perfil=[PortaPerfilItem(**item) for item in portas_perfil_raw],
    )


def inspecionar_mdb(caminho_arquivo: Path) -> InspecaoResponse:
    df_work, df_status = ler_tabelas_mdb(caminho_arquivo)
    return inspecionar_dataframes(df_work, df_status)


def analisar_mdb(
    caminho_arquivo: Path,
    cliente: str = "",
    cor_especial: str | None = None,
    cor_vidro_especial: str | None = None,
) -> ProjetoAnaliseResponse:
    df_work, df_status = ler_tabelas_mdb(caminho_arquivo)
    return analisar_dataframes(
        df_work,
        df_status,
        cliente=cliente,
        cor_especial=cor_especial,
        cor_vidro_especial=cor_vidro_especial,
    )
