import asyncio
from pathlib import Path
import httpx
import pandas as pd
import pytest

from app.config import WORK_BASE_COLUMNS, WORK_COLUMNS
from app.main import app
from app.services.analyzer import analisar_dataframes
from app.services.extractors import possui_perfil_especial

SAMPLE_MDB = Path(__file__).resolve().parent.parent / "data" / "COSTPROCE.MDB"
SAMPLE_MDB_COM_ITEM = Path(__file__).resolve().parent.parent / "data" / "COSTPROCE_ITEM.MDB"


def _request(method: str, url: str, **kwargs) -> httpx.Response:
    async def _send() -> httpx.Response:
        transport = httpx.ASGITransport(app=app)
        async with httpx.AsyncClient(transport=transport, base_url="http://test") as client:
            return await client.request(method, url, **kwargs)

    return asyncio.run(_send())


def _criar_df_work_exemplo() -> pd.DataFrame:
    linhas = [
        # Módulos (Tipo 0) - itens fora de ordem para validar ordenação crescente por Item
        (1, 10, 0, 0, 1, "PA01", "PAINEL SIMPLES", 1, 1000, 15, 2000, 300.0, 3),
        (2, 11, 0, 0, 2, "TM10", "TAMPO", 1, 1000, 600, 30, 200.0, 2),
        (3, 12, 0, 0, 3, "GE01", "GEOMETRIA PAREDE", 1, 1000, 15, 2000, 100.0, 4),
        (4, 13, 0, 0, 4, "BA01", "BALCAO SIMPLES", 1, 800, 500, 700, 200.0, 1),
        # Peças que NÃO devem entrar em portas_mdf
        (5, 20, 1, 1, 1, "REGUAPO005300180800", "REGUA PORTA 2_5", 1, 620, 35, 18, 0.0, 2),
        (6, 20, 1, 1, 2, "FRONTAL0105000150045", "FRONTAL VER 2_4C_5", 1, 65, 560, 18, 0.0, 2),
        # Porta de MDF + filhos (Tipo 2 e Tipo 3)
        (7, 20, 1, 1, 3, "PORTADI064600180795", "PORTA DIR TURIM 2_3_5", 1, 570, 292, 18, 0.0, 2),
        (8, 20, 2, 2, 1, "15_LACA_FOSCA", "15_LACA_FOSCA", 1, 2000, 1000, 15, 0.0, 2),
        (9, 20, 2, 3, 1, "PERFIL ESPECIAL", "PERFIL ESPECIAL", 1, 292, 0, 0, 0.0, 2),
        # Duas frentes de gaveta MDF idênticas em itens diferentes (devem agrupar com quantidade=2 e itens=[2, 4])
        (10, 20, 1, 1, 4, "FRENTEG018000180584", "FRENTE GAVETA 2_3_5", 1, 180, 584, 18, 0.0, 4),
        (11, 20, 2, 2, 1, "15_BEIGE", "15_BEIGE", 1, 3060, 1000, 15, 0.0, 4),
        (12, 20, 2, 3, 1, "PERFIL ESPECIAL", "PERFIL ESPECIAL", 1, 584, 0, 0, 0.0, 4),
        (13, 21, 1, 1, 5, "FRENTEG018000180584", "FRENTE GAVETA 2_3_5", 1, 180, 584, 18, 0.0, 2),
        (14, 21, 2, 2, 1, "15_BEIGE", "15_BEIGE", 1, 0, 0, 15, 0.0, 2),
        (15, 21, 2, 3, 1, "PERFIL ESPECIAL", "PERFIL ESPECIAL", 1, 584, 0, 0, 0.0, 2),
        # Chapas extras (Tipo 2)
        (16, 22, 2, 2, 1, "18_PAU_FERRO", "CHAPA PAU FERRO", 1, 5060, 1000, 18, 0.0, 1),
        (17, 23, 2, 2, 1, "30_BEIGE", "CHAPA EXCLUIDA", 1, 2000, 1000, 30, 0.0, 1),
        # ABS (Tipo 3)
        (18, 30, 2, 3, 1, "FITA_BEIGE_22", "FITA BEIGE", 1, 3000, 0, 0, 0.0, 1),
        (19, 31, 2, 3, 2, "ABS_PAU_FERRO_22", "ABS PAU FERRO", 1, 1000, 0, 0, 0.0, 1),
        # Ferragens e Perfis (Tipo 4)
        (20, 40, 1, 4, 1, "43570_PARAFUSO_4x40", "PARAFUSO 4x40", 10, 40, 4, 4, 0.0, 5),
        (21, 41, 1, 4, 2, "43570_PARAFUSO_4x40", "PARAFUSO 4x40", 5, 40, 4, 4, 0.0, 2),
        (22, 42, 1, 4, 3, "22564_PERFIL_6504_ESPECIAL", "PERFIL ELEGANCE 6504 ESPECIAL", 2, 500, 0, 0, 0.0, 3),
        (23, 45, 1, 4, 1, "DIVISOR_ACRILICO", "DIVISOR DE ACRILICO", 1, 800, 450, 50, 0.0, 4),
        (24, 46, 1, 4, 1, "DIVISOR_ACRILICO", "DIVISOR DE ACRILICO", 1, 600, 450, 50, 0.0, 2),
        (25, 47, 1, 4, 1, "METAL_DESIGN_PROT_ESTUCO_PISO_15MM", "PROTETOR DE ESTUCO PISO 15MM", 1, 750, 480, 0, 0.0, 1),
        (26, 48, 1, 4, 1, "METAL_DESIGN_PROT_ESTUCO_PISO_15MM", "PROTETOR DE ESTUCO PISO 15MM", 1, 750, 480, 0, 0.0, 3),
        # Porta Verticale #1 (ID 43): com VIDRO ESPECIAL (Item 4)
        (27, 43, 1, 4, 4, "PERFIL_DONOSTIA_X_ESPECIAL", "PERFIL DONOSTIA EM X ESPECIAL", 4, 800, 0, 0, 0.0, 4),
        (28, 43, 1, 4, 5, "PERFIL_DONOSTIA_Z_ESPECIAL", "PERFIL DONOSTIA EM Z ESPECIAL", 4, 0, 0, 2200, 0.0, 4),
        (29, 43, 1, 4, 6, "VIDRO_4MM_ESPECIAL", "VIDRO 4MM ESPECIAL", 2, 800, 0, 2200, 0.0, 4),
        # Porta Verticale #2 (ID 44): com enchimento em MDF (sem vidro, Item 2)
        (30, 44, 1, 4, 1, "PERFIL_DONOSTIA_X_ESPECIAL", "PERFIL DONOSTIA EM X ESPECIAL", 2, 700, 0, 0, 0.0, 2),
        (31, 44, 1, 4, 2, "PERFIL_DONOSTIA_Z_ESPECIAL", "PERFIL DONOSTIA EM Z ESPECIAL", 2, 0, 0, 2100, 0.0, 2),
        (32, 44, 2, 2, 1, "6_PAU_FERRO", "6_PAU_FERRO", 1, 0, 0, 6, 0.0, 2),
    ]
    return pd.DataFrame(linhas, columns=WORK_COLUMNS)


def test_analise_regras_de_negocio_unitaria():
    df_work = _criar_df_work_exemplo()
    df_status = pd.DataFrame({"WorkCommessa": ["COZINHA_TESTE"]})

    resultado = analisar_dataframes(
        df_work,
        df_status,
        cliente="maria silva",
        cor_especial="champagne",
        cor_vidro_especial="reflecta prata",
    )

    assert resultado.cabecalho.ambiente == "COZINHA_TESTE"
    assert resultado.cabecalho.cliente == "MARIA SILVA"
    assert resultado.cabecalho.valor_total == 800.0
    assert resultado.cabecalho.valor_total_modulos == 500.0
    assert resultado.cabecalho.cor_puxador == ["PERFIL COR CHAMPAGNE"]
    assert resultado.cabecalho.requer_cor_especial is False
    assert resultado.cabecalho.cor_especial_aplicada == "CHAMPAGNE"
    assert resultado.cabecalho.requer_cor_vidro_especial is False
    assert resultado.cabecalho.cor_vidro_especial_aplicada == "REFLECTA PRATA"

    # Módulos filtram TM1 e GEOMETRIA e ordenam por Item crescente
    assert [m.item for m in resultado.modulos] == [1, 3]
    assert [m.codigo for m in resultado.modulos] == ["BA01", "PA01"]

    # Chapas somam percentuais em 100%
    assert len(resultado.chapas) >= 2
    assert sum(c.percentual for c in resultado.chapas) == pytest.approx(100.0, abs=0.05)

    # ABS converte FITA -> ABS e calcula percentual
    assert len(resultado.abs) == 2
    assert resultado.abs[0].codigo == "ABS_BEIGE_22"
    assert resultado.abs[0].metragem == 3.0
    assert resultado.abs[0].percentual == 75.0

    # Ferragens: parafusos sem medidas; divisor e protetor stucco com medidas agrupadas por dimensão
    assert len(resultado.ferragens) == 4
    parafuso = next(f for f in resultado.ferragens if f.codigo == "PARAFUSO_4x40")
    assert parafuso.quantidade == 15
    assert parafuso.medidas is None

    divisores = [f for f in resultado.ferragens if f.codigo == "DIVISOR_ACRILICO"]
    assert len(divisores) == 2
    assert [d.medidas for d in divisores] == ["600 x 450 x 50 mm", "800 x 450 x 50 mm"]

    stucco = next(f for f in resultado.ferragens if f.codigo == "METAL_DESIGN_PROT_ESTUCO_PISO_15MM")
    assert stucco.quantidade == 2
    assert stucco.largura == 750
    assert stucco.profundidade == 480
    assert stucco.altura is None
    assert stucco.medidas == "750 x 480 mm"

    # Perfis aplicam SAPATEIRA (+3mm) e cor especial
    sapateira = next(p for p in resultado.perfis if "SAPATEIRA" in p.descricao)
    assert sapateira.largura == 503
    assert "CHAMPAGNE" in sapateira.codigo

    # Lista 1: Portas e Frentes em MDF (ignora REGUA PORTA e FRONTAL VER)
    assert len(resultado.portas_mdf) == 2
    assert resultado.resumo.total_portas_mdf == 1
    assert resultado.resumo.total_frentes_mdf == 2

    porta_mdf = resultado.portas_mdf[0]
    assert porta_mdf.tipo == "PORTA"
    assert porta_mdf.altura == 570
    assert porta_mdf.largura == 292
    assert porta_mdf.espessura == 18
    assert porta_mdf.material == "15_LACA_FOSCA"
    assert porta_mdf.perfil == "PERFIL CHAMPAGNE"
    assert porta_mdf.itens == [2]

    frente_mdf = resultado.portas_mdf[1]
    assert frente_mdf.tipo == "FRENTE"
    assert frente_mdf.quantidade == 2
    assert frente_mdf.material == "15_BEIGE"
    assert frente_mdf.perfil == "PERFIL CHAMPAGNE"
    assert frente_mdf.itens == [2, 4]

    # Lista 2: Portas em Perfil Verticale (vidro especial + MDF) ordenadas por Item
    assert len(resultado.portas_perfil) == 2
    assert resultado.resumo.total_portas_perfil == 3
    assert [p.item for p in resultado.portas_perfil] == [2, 4]

    porta_vidro = next(p for p in resultado.portas_perfil if p.id == 43)
    assert porta_vidro.item == 4
    assert porta_vidro.codigo == "PERFIL_DONOSTIA_CHAMPAGNE"
    assert porta_vidro.quantidade == 2
    assert porta_vidro.largura == 800
    assert porta_vidro.altura == 2200
    assert porta_vidro.acabamento == "VIDRO REFLECTA PRATA"

    porta_perfil_mdf = next(p for p in resultado.portas_perfil if p.id == 44)
    assert porta_perfil_mdf.item == 2
    assert porta_perfil_mdf.quantidade == 1
    assert porta_perfil_mdf.largura == 700
    assert porta_perfil_mdf.altura == 2100
    assert porta_perfil_mdf.acabamento == "MDF 6_PAU_FERRO"


def test_compatibilidade_sem_coluna_item():
    df_sem_item = _criar_df_work_exemplo()[WORK_BASE_COLUMNS].copy()
    df_status = pd.DataFrame({"WorkCommessa": ["COZINHA_LEGADO"]})

    resultado = analisar_dataframes(df_sem_item, df_status)

    assert len(resultado.modulos) == 2
    assert all(m.item is None for m in resultado.modulos)
    assert all(p.itens == [] for p in resultado.portas_mdf)
    assert all(p.item is None for p in resultado.portas_perfil)


def test_porta_wave_perfil_3345():
    linhas = [
        # Porta Wave sem sufixo de cor (Item 3, ID 50)
        (1, 50, 1, 4, 1, "PERFIL_3345_X", "PERFIL 3345 EM X", 2, 750, 0, 0, 0.0, 3),
        (2, 50, 1, 4, 2, "PERFIL_3345_Z", "PERFIL 3345 EM Z", 2, 0, 0, 2150, 0.0, 3),
        (3, 50, 1, 4, 3, "VIDRO_4MM_ARGENTO", "VIDRO 4MM ARGENTO", 1, 750, 0, 2150, 0.0, 3),
        # Porta Wave com sufixo ESPECIAL (Item 1, ID 51)
        (4, 51, 1, 4, 1, "PERFIL_3345_X_ESPECIAL", "PERFIL 3345 EM X ESPECIAL", 4, 900, 0, 0, 0.0, 1),
        (5, 51, 1, 4, 2, "PERFIL_3345_Z_ESPECIAL", "PERFIL 3345 EM Z ESPECIAL", 4, 0, 0, 2300, 0.0, 1),
        (6, 51, 2, 2, 1, "6_BEIGE", "6_BEIGE", 1, 0, 0, 6, 0.0, 1),
    ]
    df_work = pd.DataFrame(linhas, columns=WORK_COLUMNS)
    df_status = pd.DataFrame({"WorkCommessa": ["PORTA_WAVE"]})

    assert possui_perfil_especial(df_work) is True

    resultado = analisar_dataframes(df_work, df_status, cor_especial="champagne")

    assert len(resultado.portas_perfil) == 2
    assert [p.item for p in resultado.portas_perfil] == [1, 3]

    porta_especial = resultado.portas_perfil[0]
    assert porta_especial.id == 51
    assert porta_especial.codigo == "PERFIL_3345_CHAMPAGNE"
    assert porta_especial.quantidade == 2
    assert porta_especial.largura == 900
    assert porta_especial.altura == 2300
    assert porta_especial.acabamento == "MDF 6_BEIGE"

    porta_wave = resultado.portas_perfil[1]
    assert porta_wave.id == 50
    assert porta_wave.codigo == "PERFIL_3345"
    assert porta_wave.quantidade == 1
    assert porta_wave.largura == 750
    assert porta_wave.altura == 2150
    assert porta_wave.acabamento == "VIDRO ARGENTO"


def test_health_endpoint():
    resp = _request("GET", "/health")
    assert resp.status_code == 200
    body = resp.json()
    assert body["status"] == "ok"


def test_upload_extensao_invalida():
    resp = _request(
        "POST",
        "/api/v1/projetos/analisar",
        files={"arquivo": ("teste.txt", b"conteudo invalido", "text/plain")},
    )
    assert resp.status_code == 400
    assert "Formato inválido" in resp.json()["detail"]


def test_upload_arquivo_vazio():
    resp = _request(
        "POST",
        "/api/v1/projetos/analisar",
        files={"arquivo": ("vazio.mdb", b"", "application/octet-stream")},
    )
    assert resp.status_code == 400
    assert "vazio" in resp.json()["detail"]


@pytest.mark.skipif(not SAMPLE_MDB.exists(), reason="COSTPROCE.MDB não encontrado")
def test_integracao_mdb_real():
    conteudo = SAMPLE_MDB.read_bytes()

    resp_inspecao = _request(
        "POST",
        "/api/v1/projetos/inspecionar",
        files={"arquivo": ("COSTPROCE.MDB", conteudo, "application/octet-stream")},
    )
    assert resp_inspecao.status_code == 200
    inspecao = resp_inspecao.json()
    assert inspecao["ambiente"] == "BANHO_SERVICO"
    assert inspecao["possui_perfil_especial"] is True
    assert inspecao["possui_vidro_especial"] is False
    assert inspecao["total_registros"] > 0

    resp_analise = _request(
        "POST",
        "/api/v1/projetos/analisar",
        files={"arquivo": ("COSTPROCE.MDB", conteudo, "application/octet-stream")},
        data={"cliente": "Cliente Teste", "cor_especial": "CHAMPAGNE"},
    )
    assert resp_analise.status_code == 200
    dados = resp_analise.json()

    assert dados["cabecalho"]["ambiente"] == "BANHO_SERVICO"
    assert dados["cabecalho"]["cliente"] == "CLIENTE TESTE"
    assert dados["cabecalho"]["valor_total"] > 0
    assert dados["cabecalho"]["requer_cor_especial"] is False
    assert dados["cabecalho"]["cor_especial_aplicada"] == "CHAMPAGNE"
    assert len(dados["modulos"]) > 0
    assert len(dados["chapas"]) > 0
    assert sum(c["percentual"] for c in dados["chapas"]) == pytest.approx(100.0, abs=0.1)
    assert len(dados["abs"]) > 0
    assert sum(a["percentual"] for a in dados["abs"]) == pytest.approx(100.0, abs=0.1)
    assert len(dados["ferragens"]) > 0

    # Verifica as duas portas reais em MDF do COSTPROCE.MDB
    assert dados["resumo"]["total_portas_mdf"] == 2
    assert len(dados["portas_mdf"]) == 2
    assert all(p["tipo"] == "PORTA" for p in dados["portas_mdf"])
    assert all(p["material"] == "18_ORLA" for p in dados["portas_mdf"])
    assert all(p["perfil"] == "PERFIL CHAMPAGNE" for p in dados["portas_mdf"])
    assert all(m["item"] is None for m in dados["modulos"])
    assert dados["portas_perfil"] == []


@pytest.mark.skipif(not SAMPLE_MDB_COM_ITEM.exists(), reason="COSTPROCE_ITEM.MDB não encontrado")
def test_integracao_mdb_com_item():
    conteudo = SAMPLE_MDB_COM_ITEM.read_bytes()

    resp_inspecao = _request(
        "POST",
        "/api/v1/projetos/inspecionar",
        files={"arquivo": ("COSTPROCE_ITEM.MDB", conteudo, "application/octet-stream")},
    )
    assert resp_inspecao.status_code == 200
    inspecao = resp_inspecao.json()
    assert inspecao["ambiente"] == "CostHide"
    assert inspecao["total_registros"] == 72

    resp_analise = _request(
        "POST",
        "/api/v1/projetos/analisar",
        files={"arquivo": ("COSTPROCE_ITEM.MDB", conteudo, "application/octet-stream")},
        data={"cliente": "Cliente Item"},
    )
    assert resp_analise.status_code == 200
    dados = resp_analise.json()

    assert [m["item"] for m in dados["modulos"]] == [1, 2, 3, 4]
    assert [m["codigo"] for m in dados["modulos"]] == ["TA01", "BHIL01", "AV13", "BHIL01"]

    assert len(dados["portas_mdf"]) == 3
    assert [p["itens"] for p in dados["portas_mdf"]] == [[4], [2], [4]]

    parafuso = next(f for f in dados["ferragens"] if f["codigo"] == "PARAFUSO_4x40")
    assert parafuso["quantidade"] == 32
