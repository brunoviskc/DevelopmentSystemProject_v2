# DevelopmentSystemProject_v2 — API REST

API REST em **FastAPI** para leitura e análise de arquivos `.MDB` (Microsoft Access) de projetos de marcenaria, retornando dados limpos e estruturados para consumo em front-end (cabeçalho do ambiente, gráficos de porcentagem de chapas/ABS e listagens prontas para impressão).

## Estrutura do Projeto

```text
DevelopmentSystemProject_v2/
├── app/
│   ├── api/
│   │   └── routes.py          # Endpoints REST
│   ├── infrastructure/
│   │   └── mdb_reader.py      # Leitura segura do Access (.MDB) via pyodbc
│   ├── services/
│   │   ├── analyzer.py        # Orquestração da análise e montagem do contrato
│   │   └── extractors.py      # Regras de negócio puras (módulos, chapas, ABS, ferragens, perfis, portas)
│   ├── config.py              # Constantes, filtros e configurações (CORS, driver ODBC)
│   ├── main.py                # Aplicação FastAPI, CORS e tratamento de erros
│   └── schemas.py             # Modelos Pydantic (contrato JSON da API)
├── data/
│   └── COSTPROCE.MDB          # Arquivo .MDB de exemplo para testes
├── frontend/                  # Interface React + Vite + Bootstrap 5 + Chart.js
│   ├── src/
│   │   ├── components/        # Upload inteligente, cabeçalho, gráficos e tabelas imprimíveis
│   │   ├── services/          # Cliente HTTP para a API FastAPI
│   │   └── styles/            # Estilos Bootstrap + @media print
│   └── package.json
├── tests/
│   └── test_api.py            # Testes unitários e de integração
├── main.py                    # Ponto de entrada local (Uvicorn)
└── requirements.txt           # Dependências do projeto
```

## Requisitos

- Windows com **Microsoft Access Database Engine (ODBC Driver `*.mdb, *.accdb`)** instalado (64-bit compatível com o Python).
- Python 3.11+

## Instalação e Execução

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
```

Ou diretamente com Uvicorn:

```powershell
uvicorn app.main:app --reload --port 8000
```

- Documentação interativa (Swagger): `http://localhost:8000/docs`
- Healthcheck: `GET http://localhost:8000/health`

## Endpoints para o Front-end

### 1. Inspecionar arquivo (pré-checagem)
`POST /api/v1/projetos/inspecionar` (`multipart/form-data`)

- **Campo**: `arquivo` (`.mdb` ou `.accdb`)
- **Uso no front-end**: chamar assim que o usuário selecionar o arquivo para preencher o nome do ambiente e saber se deve exibir os campos de **Cor do Perfil Especial** e/ou **Cor do Vidro Especial**.

```json
{
  "ambiente": "SUITE_MASTER",
  "possui_perfil_especial": true,
  "possui_vidro_especial": false,
  "total_registros": 842
}
```

### 2. Analisar projeto completo
`POST /api/v1/projetos/analisar` (`multipart/form-data`)

- **Campos**:
  - `arquivo` (obrigatório): arquivo `.mdb` ou `.accdb`
  - `cliente` (opcional): nome do cliente para o cabeçalho
  - `cor_especial` (opcional): cor para substituir `ESPECIAL` nos perfis e portas
  - `cor_vidro_especial` (opcional): cor para substituir `ESPECIAL` nos vidros de portas Verticale

**Resposta (estrutura resumida):**

```json
{
  "cabecalho": {
    "ambiente": "SUITE_MASTER",
    "cliente": "BRUNO",
    "valor_total": 161149.54,
    "valor_total_modulos": 160844.27,
    "cor_puxador": ["PERFIL COR CHAMPAGNE"],
    "requer_cor_especial": false,
    "cor_especial_aplicada": "CHAMPAGNE",
    "requer_cor_vidro_especial": false,
    "cor_vidro_especial_aplicada": null
  },
  "resumo": {
    "total_modulos": 59,
    "total_chapas": 24.4,
    "total_area_chapas_m2": 123.51,
    "total_abs_metros": 327.98,
    "total_ferragens_tipos": 18,
    "total_ferragens_unidades": 467,
    "total_perfis_pecas": 89,
    "total_portas_mdf": 12,
    "total_frentes_mdf": 8,
    "total_portas_perfil": 7
  },
  "modulos": [
    { "codigo": "PA01", "quantidade": 1, "largura": 1090, "profundidade": 15, "altura": 1405, "preco": 1196.84 }
  ],
  "chapas": [
    { "chapa": "15_BEIGE", "area_m2": 67.82, "quantidade": 13.4, "percentual": 54.91 }
  ],
  "abs": [
    { "codigo": "ABS_PAU_FERRO_22", "metragem": 167.12, "percentual": 50.95 }
  ],
  "ferragens": [
    { "codigo": "PARAFUSO_4x40", "descricao": "PARAFUSO 4x40", "quantidade": 305 }
  ],
  "perfis": [
    { "codigo": "PERFIL_PAINEL_CHAMPAGNE", "descricao": "PERFIL PAINEL CHAMPAGNE", "quantidade": 1, "largura": 1090 }
  ],
  "portas_mdf": [
    { "tipo": "PORTA", "codigo": "PORTADI064600180795", "descricao": "PORTA DIR TURIM 2_3_5", "quantidade": 1, "altura": 570, "largura": 292, "espessura": 18, "material": "18_ORLA", "perfil": "PERFIL CHAMPAGNE" },
    { "tipo": "FRENTE", "codigo": "FRENTEG018000180584", "descricao": "FRENTE GAVETA 2_3_5", "quantidade": 3, "altura": 180, "largura": 584, "espessura": 18, "material": "18_ORLA", "perfil": "PERFIL CHAMPAGNE" }
  ],
  "portas_perfil": [
    { "id": 182, "codigo": "PERFIL_DONOSTIA_CHAMPAGNE", "descricao": "PERFIL DONOSTIA CHAMPAGNE", "quantidade": 2, "largura": 1140, "altura": 2347, "acabamento": "VIDRO ESPELHO BRONZE" }
  ]
}
```

## Variáveis de Ambiente (opcionais)

| Variável | Padrão | Descrição |
| :--- | :--- | :--- |
| `CORS_ORIGINS` | `*` | Origens permitidas separadas por vírgula (ex.: `http://localhost:5173,https://app.suaempresa.com`) |
| `ACCESS_ODBC_DRIVER` | `Microsoft Access Driver (*.mdb, *.accdb)` | Nome do driver ODBC do Access |
| `MAX_UPLOAD_SIZE_MB` | `50` | Tamanho máximo permitido no upload |

## Front-end (React + Vite + Bootstrap)

Com a API rodando na porta `8000`, inicie o front-end em outro terminal:

```powershell
cd frontend
npm install
npm run dev
```

Acesse `http://localhost:5173`. O Vite já faz proxy automático de `/api` e `/health` para `http://localhost:8000`.

## Testes

```powershell
pytest -v
```
