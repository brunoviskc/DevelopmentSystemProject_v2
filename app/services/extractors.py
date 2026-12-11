import re
import pandas as pd

from app.config import (
    ABS_CODIGO_EXCLUIR,
    ABS_SUBSTITUICOES,
    AREA_CHAPA_M2,
    CHAPA_CODIGO_EXCLUIR,
    CHAPA_SUBSTITUICOES,
    FERRAGEM_CODIGO_EXCLUIR,
    FERRAGEM_EXIBIR_MEDIDAS,
    FERRAGEM_PREFIXOS_REMOVER,
    FRENTE_MDF_PREFIXOS,
    MODULO_CODIGO_EXCLUIR,
    MODULO_DESCRICAO_EXCLUIR,
    PERFIL_CODIGO_INCLUIR,
    PERFIL_DESCRICAO_EXCLUIR,
    PERFIL_DESCRICAO_INCLUIR,
    PERFIL_SAPATEIRA_ACRESCIMO_MM,
    PORTA_MDF_DESCRICAO_EXCLUIR,
    PORTA_MDF_PREFIXOS,
    PORTA_PERFIL_CODIGO_INCLUIR,
    PORTA_VIDRO_DESCRICAO_FILTRO,
    PORTA_VIDRO_ESPESSURAS_REMOVER,
)


def _regex_or(termos: tuple[str, ...]) -> str:
    return "|".join(re.escape(termo) for termo in termos)


def _normalizar_cor(cor: str | None) -> str | None:
    if cor is None:
        return None
    limpa = cor.strip().upper()
    return limpa or None


def _normalizar_item(valor) -> int | None:
    if valor is None or isinstance(valor, bool) or pd.isna(valor):
        return None
    try:
        numero = int(float(str(valor).strip()))
    except (ValueError, TypeError):
        return None
    return numero if numero > 0 else None


def _filtrar_perfis_base(df_work: pd.DataFrame) -> pd.DataFrame:
    mascara_incluir = df_work["Codigo"].astype(str).str.contains(
        _regex_or(PERFIL_CODIGO_INCLUIR), case=False, na=False
    ) | df_work["Descricao"].astype(str).str.contains(
        _regex_or(PERFIL_DESCRICAO_INCLUIR), case=False, na=False
    )
    df_perfil = df_work[mascara_incluir].copy()
    df_perfil = df_perfil[
        ~df_perfil["Descricao"]
        .astype(str)
        .str.contains(_regex_or(PERFIL_DESCRICAO_EXCLUIR), case=False, na=False)
    ]
    df_perfil["Descricao"] = (
        df_perfil["Descricao"].astype(str).str.replace("CAVA I ", "CAVA C ", regex=False)
    )
    return df_perfil


def _filtrar_verticale_base(df_work: pd.DataFrame) -> pd.DataFrame:
    pedidos = df_work[
        df_work["Codigo"]
        .astype(str)
        .str.contains(_regex_or(PORTA_PERFIL_CODIGO_INCLUIR), case=False, na=False)
    ].copy()
    return pedidos[["Codigo", "Descricao", "Quantidade", "Largura", "Altura", "ID"]]


def _filtrar_vidros_porta(df_work: pd.DataFrame) -> pd.DataFrame:
    return df_work[
        (df_work["Tipo"] == 4)
        & df_work["Descricao"]
        .astype(str)
        .str.contains(PORTA_VIDRO_DESCRICAO_FILTRO, case=False, na=False)
    ][["Codigo", "Descricao", "ID"]].copy()


def _limpar_descricao_vidro(descricao: str, cor_vidro: str | None) -> str:
    texto = descricao.strip()
    for espessura in PORTA_VIDRO_ESPESSURAS_REMOVER:
        texto = re.sub(re.escape(espessura), "", texto, flags=re.IGNORECASE)
    if cor_vidro and "ESPECIAL" in texto.upper():
        texto = re.sub("ESPECIAL", cor_vidro, texto, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", texto).strip()


def extrair_nome_ambiente(df_status: pd.DataFrame) -> str:
    if "WorkCommessa" not in df_status.columns:
        return ""
    valores = df_status["WorkCommessa"].dropna().astype(str).str.strip()
    valores = valores[valores != ""]
    return str(valores.iloc[0]) if not valores.empty else ""


def possui_perfil_especial(df_work: pd.DataFrame) -> bool:
    df_perfil = _filtrar_perfis_base(df_work)
    pedidos_verticale = _filtrar_verticale_base(df_work)
    return bool(
        df_perfil["Codigo"].astype(str).str.contains("ESPECIAL", case=False, na=False).any()
        or pedidos_verticale["Codigo"]
        .astype(str)
        .str.contains("ESPECIAL", case=False, na=False)
        .any()
    )


def possui_vidro_especial(df_work: pd.DataFrame) -> bool:
    df_vidros = _filtrar_vidros_porta(df_work)
    if df_vidros.empty:
        return False
    return bool(
        df_vidros["Codigo"].astype(str).str.contains("ESPECIAL", case=False, na=False).any()
        or df_vidros["Descricao"].astype(str).str.contains("ESPECIAL", case=False, na=False).any()
    )


def extrair_valor_total(df_work: pd.DataFrame) -> float:
    df_tipo_0 = df_work[df_work["Tipo"] == 0]
    if df_tipo_0.empty:
        return 0.0
    return round(float(df_tipo_0["Preco"].fillna(0).sum()), 2)


def extrair_modulos(df_work: pd.DataFrame) -> tuple[list[dict], float]:
    df_mod = df_work[df_work["Tipo"] == 0].copy()
    df_mod = df_mod[
        ~df_mod["Descricao"]
        .astype(str)
        .str.contains(_regex_or(MODULO_DESCRICAO_EXCLUIR), case=False, na=False)
    ]
    df_mod = df_mod[
        ~df_mod["Codigo"]
        .astype(str)
        .str.contains(_regex_or(MODULO_CODIGO_EXCLUIR), case=False, na=False)
    ]

    if df_mod.empty:
        return [], 0.0

    if "Item" not in df_mod.columns:
        df_mod["Item"] = None

    df_mod = df_mod[
        ["Codigo", "Quantidade", "Largura", "Profundidade", "Altura", "Preco", "Item"]
    ].reset_index(drop=True)
    valor_total_modulos = round(float(df_mod["Preco"].fillna(0).sum()), 2)

    itens = [
        {
            "item": _normalizar_item(row.Item),
            "codigo": str(row.Codigo).strip(),
            "quantidade": int(row.Quantidade),
            "largura": int(row.Largura),
            "profundidade": int(row.Profundidade),
            "altura": int(row.Altura),
            "preco": round(float(row.Preco), 2),
        }
        for row in df_mod.itertuples(index=False)
    ]
    itens.sort(key=lambda m: (m["item"] is None, m["item"] or 0))
    return itens, valor_total_modulos


def extrair_chapas(
    df_work: pd.DataFrame, area_chapa_m2: float = AREA_CHAPA_M2
) -> tuple[list[dict], float, float]:
    df_chapas = df_work[df_work["Tipo"] == 2].copy()
    if df_chapas.empty:
        return [], 0.0, 0.0

    df_chapas["Area"] = (
        df_chapas["Largura"].fillna(0) * df_chapas["Profundidade"].fillna(0)
    ) / 1_000_000

    codigos = df_chapas["Codigo"].astype(str)
    for origem, destino in CHAPA_SUBSTITUICOES.items():
        codigos = codigos.str.replace(origem, destino, regex=False)
    df_chapas["Codigo"] = codigos

    agrupado = df_chapas.groupby("Codigo", as_index=False)["Area"].sum()
    agrupado = agrupado[
        ~agrupado["Codigo"]
        .astype(str)
        .str.contains(_regex_or(CHAPA_CODIGO_EXCLUIR), case=False, na=False)
    ]

    if agrupado.empty:
        return [], 0.0, 0.0

    agrupado["Area"] = agrupado["Area"].round(2)
    agrupado["Quantidade"] = (agrupado["Area"] / area_chapa_m2).round(1)
    agrupado = agrupado.sort_values(
        by=["Quantidade", "Codigo"], ascending=[False, True]
    ).reset_index(drop=True)

    total_area_m2 = round(float(agrupado["Area"].sum()), 2)
    total_chapas = round(float(agrupado["Quantidade"].sum()), 1)

    itens = [
        {
            "chapa": str(row.Codigo).strip(),
            "area_m2": float(row.Area),
            "quantidade": float(row.Quantidade),
            "percentual": round((float(row.Area) / total_area_m2) * 100, 2)
            if total_area_m2 > 0
            else 0.0,
        }
        for row in agrupado.itertuples(index=False)
    ]
    return itens, total_chapas, total_area_m2


def extrair_abs(df_work: pd.DataFrame) -> tuple[list[dict], float]:
    df_abs = df_work[df_work["Tipo"] == 3][["Codigo", "Largura"]].copy()
    df_abs = df_abs[
        ~df_abs["Codigo"]
        .astype(str)
        .str.contains(_regex_or(ABS_CODIGO_EXCLUIR), case=False, na=False)
    ]

    if df_abs.empty:
        return [], 0.0

    codigos = df_abs["Codigo"].astype(str)
    for origem, destino in ABS_SUBSTITUICOES.items():
        codigos = codigos.str.replace(origem, destino, regex=False)
    df_abs["Codigo"] = codigos

    agrupado = df_abs.groupby("Codigo", as_index=False)["Largura"].sum()
    agrupado["Metragem"] = (agrupado["Largura"].astype(int) / 1000).round(2)
    agrupado = agrupado.sort_values(
        by=["Metragem", "Codigo"], ascending=[False, True]
    ).reset_index(drop=True)

    total_metros = round(float(agrupado["Metragem"].sum()), 2)

    itens = [
        {
            "codigo": str(row.Codigo).strip(),
            "metragem": float(row.Metragem),
            "percentual": round((float(row.Metragem) / total_metros) * 100, 2)
            if total_metros > 0
            else 0.0,
        }
        for row in agrupado.itertuples(index=False)
    ]
    return itens, total_metros


def _formatar_medidas(largura: int | None, profundidade: int | None, altura: int | None) -> str | None:
    partes = [str(v) for v in (largura, profundidade, altura) if v is not None and v > 0]
    if not partes:
        return None
    return f"{' x '.join(partes)} mm"


def extrair_ferragens(df_work: pd.DataFrame) -> list[dict]:
    df_fer = df_work[df_work["Tipo"] == 4].copy()
    df_fer = df_fer[
        ~df_fer["Codigo"]
        .astype(str)
        .str.contains(_regex_or(FERRAGEM_CODIGO_EXCLUIR), case=False, na=False)
    ]

    if df_fer.empty:
        return []

    codigos = df_fer["Codigo"].astype(str)
    for prefixo in FERRAGEM_PREFIXOS_REMOVER:
        codigos = codigos.str.replace(prefixo, "", regex=False)
    df_fer["Codigo"] = codigos.str.strip()
    df_fer["Descricao"] = df_fer["Descricao"].astype(str).str.strip()

    padrao_medidas = _regex_or(FERRAGEM_EXIBIR_MEDIDAS)
    mascara_medidas = df_fer["Codigo"].str.contains(
        padrao_medidas, case=False, na=False
    ) | df_fer["Descricao"].str.contains(padrao_medidas, case=False, na=False)

    itens: list[dict] = []

    df_sem_medidas = df_fer[~mascara_medidas]
    if not df_sem_medidas.empty:
        agrupado_sem = (
            df_sem_medidas[["Codigo", "Descricao", "Quantidade"]]
            .groupby(["Codigo", "Descricao"], as_index=False)["Quantidade"]
            .sum()
        )
        for row in agrupado_sem.itertuples(index=False):
            itens.append(
                {
                    "codigo": str(row.Codigo),
                    "descricao": str(row.Descricao),
                    "quantidade": int(row.Quantidade),
                    "largura": None,
                    "profundidade": None,
                    "altura": None,
                    "medidas": None,
                }
            )

    df_com_medidas = df_fer[mascara_medidas].copy()
    if not df_com_medidas.empty:
        for col in ("Largura", "Profundidade", "Altura"):
            df_com_medidas[col] = df_com_medidas[col].fillna(0).round().astype(int)

        agrupado_com = (
            df_com_medidas[
                ["Codigo", "Descricao", "Largura", "Profundidade", "Altura", "Quantidade"]
            ]
            .groupby(["Codigo", "Descricao", "Largura", "Profundidade", "Altura"], as_index=False)[
                "Quantidade"
            ]
            .sum()
        )
        for row in agrupado_com.itertuples(index=False):
            largura = int(row.Largura) if int(row.Largura) > 0 else None
            profundidade = int(row.Profundidade) if int(row.Profundidade) > 0 else None
            altura = int(row.Altura) if int(row.Altura) > 0 else None
            itens.append(
                {
                    "codigo": str(row.Codigo),
                    "descricao": str(row.Descricao),
                    "quantidade": int(row.Quantidade),
                    "largura": largura,
                    "profundidade": profundidade,
                    "altura": altura,
                    "medidas": _formatar_medidas(largura, profundidade, altura),
                }
            )

    itens.sort(
        key=lambda item: (
            item["descricao"],
            item["codigo"],
            item["largura"] or 0,
            item["profundidade"] or 0,
            item["altura"] or 0,
        )
    )
    return itens


def extrair_perfis_e_cor_puxador(
    df_work: pd.DataFrame, cor_especial: str | None = None
) -> tuple[list[str], list[dict], bool]:
    cor_aplicada = _normalizar_cor(cor_especial)
    df_perfil = _filtrar_perfis_base(df_work)
    tem_especial = possui_perfil_especial(df_work)

    if tem_especial and cor_aplicada:
        df_perfil["Codigo"] = df_perfil["Codigo"].astype(str).str.replace(
            "ESPECIAL", cor_aplicada, regex=False
        )
        df_perfil["Descricao"] = df_perfil["Descricao"].astype(str).str.replace(
            "ESPECIAL", cor_aplicada, regex=False
        )

    df_cor = df_perfil[df_perfil["Tipo"] == 3].copy()
    if df_cor.empty:
        cores_puxador: list[str] = []
    else:
        cores_series = (
            df_cor["Codigo"]
            .astype(str)
            .str.replace("PERFIL", "PERFIL COR", regex=False)
            .str.strip()
            .drop_duplicates()
            .sort_values()
        )
        cores_puxador = cores_series.tolist()

    df_tipo_4 = df_perfil[df_perfil["Tipo"] == 4].copy()
    if df_tipo_4.empty:
        return cores_puxador, [], tem_especial

    df_tipo_4["Codigo"] = (
        df_tipo_4["Codigo"]
        .astype(str)
        .str.replace("15X15", "PAINEL", regex=False)
        .str.replace("_V_", "_Z_", regex=False)
        .str.replace("_I_", "_Z_", regex=False)
        .str.strip()
    )
    df_tipo_4["Descricao"] = (
        df_tipo_4["Descricao"]
        .astype(str)
        .str.replace("15X15", "PAINEL", regex=False)
        .str.replace("ELEGANCE 6504", "SAPATEIRA", regex=False)
        .str.replace(" V ", " ", regex=False)
        .str.replace(" EM Z ", " ", regex=False)
        .str.replace("I COM CAPA", "", regex=False)
        .str.replace("COM CAPA", "", regex=False)
        .str.strip()
    )

    medidas = ["Largura", "Profundidade", "Altura"]
    df_tipo_4.loc[
        df_tipo_4["Codigo"].str.contains("SUPORTE", case=False, na=False), medidas
    ] = 0
    df_tipo_4.loc[
        df_tipo_4["Descricao"].str.contains("SAPATEIRA", case=False, na=False), "Largura"
    ] += PERFIL_SAPATEIRA_ACRESCIMO_MM

    mascara_z = df_tipo_4["Codigo"].str.contains(r"_Z(?:_|$)", case=False, na=False, regex=True)
    df_z = df_tipo_4[mascara_z][["Codigo", "Descricao", "Quantidade", "Altura"]].rename(
        columns={"Altura": "Largura"}
    )
    df_x = df_tipo_4[~mascara_z][["Codigo", "Descricao", "Quantidade", "Largura"]]

    df_final = pd.concat([df_x, df_z], ignore_index=True)
    df_final["Largura"] = df_final["Largura"].fillna(0).astype(int)

    agrupado = (
        df_final.groupby(["Codigo", "Descricao", "Largura"], as_index=False)["Quantidade"]
        .sum()
        .sort_values(by=["Codigo", "Largura"])
        .reset_index(drop=True)
    )

    itens = [
        {
            "codigo": str(row.Codigo),
            "descricao": str(row.Descricao),
            "quantidade": int(row.Quantidade),
            "largura": int(row.Largura),
        }
        for row in agrupado.itertuples(index=False)
    ]
    return cores_puxador, itens, tem_especial


def _classificar_peca_mdf(codigo: str, descricao: str) -> str | None:
    desc_upper = descricao.upper()
    cod_upper = codigo.upper()

    if any(termo in desc_upper for termo in PORTA_MDF_DESCRICAO_EXCLUIR):
        return None

    if desc_upper.startswith(PORTA_MDF_PREFIXOS) or cod_upper.startswith(PORTA_MDF_PREFIXOS):
        return "PORTA"

    if (
        desc_upper.startswith(FRENTE_MDF_PREFIXOS)
        or cod_upper.startswith(FRENTE_MDF_PREFIXOS)
        or "FRENTE GAV" in desc_upper
        or "FRENTE DE GAV" in desc_upper
    ):
        return "FRENTE"

    return None


def extrair_portas_e_frentes_mdf(
    df_work: pd.DataFrame, cor_especial: str | None = None
) -> list[dict]:
    """Extrai todas as portas e frentes de gaveta em MDF (Tipo 1) com chapa e perfil filhos."""
    if df_work.empty:
        return []

    cor_aplicada = _normalizar_cor(cor_especial)
    df_ord = df_work.reset_index(drop=True)
    registros = list(df_ord.itertuples(index=False))
    total = len(registros)

    agrupados: dict[tuple, int] = {}
    itens_por_chave: dict[tuple, set[int]] = {}

    for idx, row in enumerate(registros):
        if row.Tipo != 1:
            continue

        codigo = str(row.Codigo).strip() if pd.notna(row.Codigo) else ""
        descricao = re.sub(r"\s+", " ", str(row.Descricao).strip()) if pd.notna(row.Descricao) else ""
        tipo_peca = _classificar_peca_mdf(codigo, descricao)
        if tipo_peca is None:
            continue

        material: str | None = None
        perfil: str | None = None

        j = idx + 1
        while j < total:
            filho = registros[j]
            if filho.ID != row.ID or filho.Nivel <= row.Nivel:
                break

            cod_filho = str(filho.Codigo).strip() if pd.notna(filho.Codigo) else ""
            if filho.Tipo == 2 and material is None and cod_filho:
                material = cod_filho
            elif filho.Tipo == 3 and "PERFIL" in cod_filho.upper() and perfil is None:
                if cor_aplicada and "ESPECIAL" in cod_filho.upper():
                    cod_filho = re.sub("ESPECIAL", cor_aplicada, cod_filho, flags=re.IGNORECASE)
                perfil = cod_filho
            j += 1

        chave = (
            tipo_peca,
            codigo,
            descricao,
            int(row.Largura) if pd.notna(row.Largura) else 0,
            int(row.Profundidade) if pd.notna(row.Profundidade) else 0,
            int(row.Altura) if pd.notna(row.Altura) else 0,
            material,
            perfil,
        )
        agrupados[chave] = agrupados.get(chave, 0) + (
            int(row.Quantidade) if pd.notna(row.Quantidade) else 1
        )
        item_num = _normalizar_item(getattr(row, "Item", None))
        if item_num is not None:
            itens_por_chave.setdefault(chave, set()).add(item_num)

    ordenados = sorted(
        agrupados.items(),
        key=lambda par: (0 if par[0][0] == "PORTA" else 1, par[0][2], par[0][3], par[0][4]),
    )

    return [
        {
            "tipo": chave[0],
            "codigo": chave[1],
            "descricao": chave[2],
            "quantidade": qtd,
            "altura": chave[3],
            "largura": chave[4],
            "espessura": chave[5],
            "material": chave[6],
            "perfil": chave[7],
            "itens": sorted(itens_por_chave.get(chave, set())),
        }
        for chave, qtd in ordenados
    ]


def _extrair_chapa_mdf_porta_perfil(df_work: pd.DataFrame, id_porta: int) -> str | None:
    """Identifica chapa MDF usada como enchimento em uma porta Verticale do mesmo ID."""
    df_id = df_work[df_work["ID"] == id_porta].reset_index(drop=True)
    if df_id.empty:
        return None

    registros = list(df_id.itertuples(index=False))
    # 1) Procura peça Tipo 1 de enchimento/porta MDF com filho Tipo 2
    for idx, row in enumerate(registros):
        if row.Tipo != 1:
            continue
        desc_upper = str(row.Descricao).upper() if pd.notna(row.Descricao) else ""
        if any(p in desc_upper for p in ("ENCHIMENTO", "MDF", "PAINEL PORTA", "PORTA")):
            j = idx + 1
            while j < len(registros) and registros[j].Nivel > row.Nivel:
                if registros[j].Tipo == 2 and pd.notna(registros[j].Codigo):
                    chapa = str(registros[j].Codigo).strip()
                    if "SOBRA" not in chapa.upper():
                        return chapa
                j += 1

    # 2) Fallback: chapa Tipo 2 diretamente vinculada ao ID (ex.: porta Verticale isolada com MDF)
    df_chapas = df_id[
        (df_id["Tipo"] == 2)
        & ~df_id["Codigo"].astype(str).str.contains("SOBRA", case=False, na=False)
    ]
    if not df_chapas.empty:
        return str(df_chapas.iloc[0]["Codigo"]).strip()

    return None


def extrair_portas_perfil(
    df_work: pd.DataFrame,
    cor_especial: str | None = None,
    cor_vidro_especial: str | None = None,
) -> tuple[list[dict], bool]:
    """Extrai todas as portas em perfil Verticale (vidro comum, vidro especial e MDF)."""
    cor_aplicada = _normalizar_cor(cor_especial)
    cor_vidro_aplicada = _normalizar_cor(cor_vidro_especial)
    tem_vidro_especial = possui_vidro_especial(df_work)

    pedidos = _filtrar_verticale_base(df_work)
    if pedidos.empty:
        return [], tem_vidro_especial

    pedidos["Codigo"] = (
        pedidos["Codigo"]
        .astype(str)
        .str.replace("_V_", "_Z_", regex=False)
        .str.replace("_I_", "_Z_", regex=False)
    )

    if cor_aplicada and pedidos["Codigo"].str.contains("ESPECIAL", case=False, na=False).any():
        pedidos["Codigo"] = pedidos["Codigo"].str.replace("ESPECIAL", cor_aplicada, regex=False)
        pedidos["Descricao"] = pedidos["Descricao"].astype(str).str.replace(
            "ESPECIAL", cor_aplicada, regex=False
        )

    portas_x = pedidos[
        pedidos["Codigo"].str.contains(r"_X(?:_|$)", case=False, na=False, regex=True)
    ].copy()
    if not portas_x.empty:
        portas_x["Altura"] = 0
        portas_x["Quantidade"] = (portas_x["Quantidade"] // 2).clip(lower=1)
        portas_x["Descricao"] = (
            portas_x["Descricao"].astype(str).str.replace(" EM X", "", regex=False).str.strip()
        )
        portas_x["Codigo"] = (
            portas_x["Codigo"]
            .astype(str)
            .str.replace(r"_X_", "_", case=False, regex=True)
            .str.replace(r"_X$", "", case=False, regex=True)
            .str.strip()
        )
        portas_x = portas_x.groupby("ID", as_index=False).agg(
            {
                "Codigo": "first",
                "Descricao": "first",
                "Largura": "max",
                "Altura": "first",
                "Quantidade": "sum",
            }
        )

    portas_z = pedidos[
        pedidos["Codigo"].str.contains(r"_Z(?:_|$)", case=False, na=False, regex=True)
    ].copy()
    if not portas_z.empty:
        portas_z["Largura"] = 0
        portas_z["Quantidade"] = (portas_z["Quantidade"] // 2).clip(lower=1)
        portas_z["Descricao"] = (
            portas_z["Descricao"]
            .astype(str)
            .str.replace(" EM Z", "", regex=False)
            .str.replace(" V ", " ", regex=False)
            .str.strip()
        )
        portas_z["Codigo"] = (
            portas_z["Codigo"]
            .astype(str)
            .str.replace(r"_Z_", "_", case=False, regex=True)
            .str.replace(r"_Z$", "", case=False, regex=True)
            .str.strip()
        )
        portas_z = portas_z.groupby("ID", as_index=False).agg(
            {
                "Codigo": "first",
                "Descricao": "first",
                "Largura": "first",
                "Altura": "max",
                "Quantidade": "sum",
            }
        )

    partes = [df_p for df_p in (portas_x, portas_z) if not df_p.empty]
    if not partes:
        return [], tem_vidro_especial

    portas_final = pd.concat(partes, ignore_index=True)
    portas_final = portas_final.groupby("ID", as_index=False).agg(
        {
            "Codigo": "first",
            "Descricao": "first",
            "Largura": "sum",
            "Altura": "sum",
            "Quantidade": "max",
        }
    )
    portas_final["Largura"] = portas_final["Largura"].fillna(0).astype(int)
    portas_final["Altura"] = portas_final["Altura"].fillna(0).astype(int)
    portas_final = portas_final.sort_values(by="ID").reset_index(drop=True)

    df_vidro = _filtrar_vidros_porta(df_work).drop_duplicates(subset=["ID"])
    vidros_por_id = {
        int(row.ID): _limpar_descricao_vidro(str(row.Descricao), cor_vidro_aplicada)
        for row in df_vidro.itertuples(index=False)
    }

    item_por_id: dict[int, int] = {}
    if "Item" in df_work.columns:
        for row_id, row_item in df_work[["ID", "Item"]].itertuples(index=False, name=None):
            if pd.isna(row_id):
                continue
            id_int = int(row_id)
            if id_int in item_por_id:
                continue
            item_num = _normalizar_item(row_item)
            if item_num is not None:
                item_por_id[id_int] = item_num

    itens = []
    for row in portas_final.itertuples(index=False):
        id_porta = int(row.ID)
        acabamento = vidros_por_id.get(id_porta)

        if acabamento is None:
            chapa_mdf = _extrair_chapa_mdf_porta_perfil(df_work, id_porta)
            if chapa_mdf:
                acabamento = f"MDF {chapa_mdf}"
        else:
            # Verifica se há peça explícita de enchimento MDF na mesma porta (porta mista)
            df_id_enchimento = df_work[
                (df_work["ID"] == id_porta)
                & (df_work["Tipo"] == 1)
                & df_work["Descricao"]
                .astype(str)
                .str.contains("ENCHIMENTO|MDF", case=False, na=False)
            ]
            if not df_id_enchimento.empty:
                chapa_mdf = _extrair_chapa_mdf_porta_perfil(df_work, id_porta)
                if chapa_mdf:
                    acabamento = f"{acabamento} + MDF {chapa_mdf}"

        itens.append(
            {
                "id": id_porta,
                "item": item_por_id.get(id_porta),
                "codigo": str(row.Codigo).strip(),
                "descricao": re.sub(r"\s+", " ", str(row.Descricao).strip()),
                "quantidade": int(row.Quantidade),
                "largura": int(row.Largura),
                "altura": int(row.Altura),
                "acabamento": acabamento,
            }
        )
    itens.sort(key=lambda p: (p["item"] is None, p["item"] or 0, p["id"]))
    return itens, tem_vidro_especial
