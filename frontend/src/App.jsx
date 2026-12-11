import { useEffect, useState } from 'react';
import AmbienteHeader from './components/AmbienteHeader';
import ChapasChartSection from './components/ChapasChartSection';
import {
  AbsTable,
  ChapasTable,
  FerragensTable,
  ModulosTable,
  PerfisTable,
  PortasMdfTable,
  PortasVerticaleTable,
} from './components/ReportTables';
import SummaryCards from './components/SummaryCards';
import UploadPanel from './components/UploadPanel';
import {
  analisarProjetoMdb,
  inspecionarProjetoMdb,
  verificarSaudeApi,
} from './services/api';

const TITULO_PADRAO = 'Development System — Análise de Projetos .MDB';

const ABAS = [
  { id: 'resumo', label: 'Visão Geral & Gráficos', icone: 'bi-pie-chart-fill' },
  { id: 'modulos', label: 'Módulos', icone: 'bi-boxes' },
  { id: 'chapas', label: 'Chapas', icone: 'bi-layers-fill' },
  { id: 'abs', label: 'ABS', icone: 'bi-rulers' },
  { id: 'ferragens', label: 'Ferragens', icone: 'bi-tools' },
  { id: 'perfis', label: 'Perfis', icone: 'bi-distribute-horizontal' },
  { id: 'portas_mdf', label: 'Portas & Frentes MDF', icone: 'bi-door-closed-fill' },
  { id: 'portas_perfil', label: 'Portas Verticale', icone: 'bi-window-sidebar' },
];

export default function App() {
  const [apiOnline, setApiOnline] = useState(null);
  const [arquivo, setArquivo] = useState(null);
  const [inspecao, setInspecao] = useState(null);
  const [inspecionando, setInspecionando] = useState(false);
  const [analisando, setAnalisando] = useState(false);

  const [cliente, setCliente] = useState('');
  const [corEspecial, setCorEspecial] = useState('');
  const [corVidroEspecial, setCorVidroEspecial] = useState('');

  const [dados, setDados] = useState(null);
  const [erro, setErro] = useState('');
  const [abaAtiva, setAbaAtiva] = useState('resumo');
  const [filtro, setFiltro] = useState('');
  const [ocultarValores, setOcultarValores] = useState(false);
  const [modoImpressao, setModoImpressao] = useState(null); // null | 'aba' | 'tudo'

  useEffect(() => {
    verificarSaudeApi()
      .then(() => setApiOnline(true))
      .catch(() => setApiOnline(false));
  }, []);

  useEffect(() => {
    function handleAfterPrint() {
      setModoImpressao(null);
      document.title = TITULO_PADRAO;
    }
    window.addEventListener('afterprint', handleAfterPrint);
    return () => window.removeEventListener('afterprint', handleAfterPrint);
  }, []);

  async function handleSelecionarArquivo(file) {
    setArquivo(file);
    setErro('');
    setInspecao(null);
    setDados(null);
    setInspecionando(true);

    try {
      const resultado = await inspecionarProjetoMdb(file);
      setInspecao(resultado);
    } catch (err) {
      setErro(err.message || 'Não foi possível inspecionar o arquivo .MDB.');
    } finally {
      setInspecionando(false);
    }
  }

  async function handleAnalisar() {
    if (!arquivo) return;
    setErro('');
    setAnalisando(true);

    try {
      const resultado = await analisarProjetoMdb({
        arquivo,
        cliente,
        corEspecial,
        corVidroEspecial,
      });
      setDados(resultado);
      setAbaAtiva('resumo');
      setFiltro('');
    } catch (err) {
      setErro(err.message || 'Falha ao analisar o projeto.');
    } finally {
      setAnalisando(false);
    }
  }

  function handleLimpar() {
    setArquivo(null);
    setInspecao(null);
    setDados(null);
    setErro('');
    setCorEspecial('');
    setCorVidroEspecial('');
    setFiltro('');
    setAbaAtiva('resumo');
  }

  function acionarImpressao(modo, abaEspecifica = null) {
    const abaAlvo = abaEspecifica || abaAtiva;
    if (abaEspecifica) {
      setAbaAtiva(abaEspecifica);
    }

    const nomeAmbiente = (dados?.cabecalho?.ambiente || 'RELATORIO')
      .replace(/[\\/:*?"<>|]/g, '_')
      .trim();

    if (modo === 'tudo') {
      document.title = nomeAmbiente;
    } else {
      const labelAba = ABAS.find((a) => a.id === abaAlvo)?.label;
      document.title = labelAba ? `${nomeAmbiente} - ${labelAba}` : nomeAmbiente;
    }

    setModoImpressao(modo);
    requestAnimationFrame(() => {
      requestAnimationFrame(() => {
        window.print();
      });
    });
  }

  const imprimirTudo = modoImpressao === 'tudo';
  const abaInfo = ABAS.find((a) => a.id === abaAtiva);

  return (
    <div className="min-vh-100 d-flex flex-column">
      <nav className="navbar navbar-dark bg-dark shadow-sm no-print">
        <div className="container-xl">
          <span className="navbar-brand navbar-brand-title d-flex align-items-center gap-2">
            <i className="bi bi-grid-1x2-fill text-warning" />
            Development System
            <span className="badge text-bg-secondary fw-normal small">v2.0</span>
          </span>

          <div className="d-flex align-items-center gap-2">
            {apiOnline === true && (
              <span className="badge text-bg-success">
                <i className="bi bi-circle-fill me-1" style={{ fontSize: 8 }} />
                API Online
              </span>
            )}
            {apiOnline === false && (
              <span className="badge text-bg-danger">
                <i className="bi bi-exclamation-circle-fill me-1" />
                API Offline (porta 8000)
              </span>
            )}
          </div>
        </div>
      </nav>

      <main className="container-xl py-4 flex-grow-1">
        <UploadPanel
          arquivo={arquivo}
          inspecao={inspecao}
          inspecionando={inspecionando}
          analisando={analisando}
          cliente={cliente}
          corEspecial={corEspecial}
          corVidroEspecial={corVidroEspecial}
          erro={erro}
          onSelecionarArquivo={handleSelecionarArquivo}
          onChangeCliente={setCliente}
          onChangeCorEspecial={setCorEspecial}
          onChangeCorVidroEspecial={setCorVidroEspecial}
          onAnalisar={handleAnalisar}
          onLimpar={handleLimpar}
        />

        {dados && (
          <>
            <AmbienteHeader
              cabecalho={dados.cabecalho}
              resumo={dados.resumo}
              tituloImpressao={imprimirTudo ? 'Relatório Completo' : abaInfo?.label}
              ocultarValores={ocultarValores}
            />

            {/* Barra de abas, busca e botões de impressão */}
            <div className="section-card p-3 mb-4 no-print">
              <div className="d-flex flex-wrap justify-content-between align-items-center gap-2 mb-3">
                <ul className="nav nav-pills flex-wrap gap-1">
                  {ABAS.map((aba) => (
                    <li className="nav-item" key={aba.id}>
                      <button
                        type="button"
                        className={`nav-link btn-sm py-1 px-3 ${abaAtiva === aba.id ? 'active' : ''}`}
                        onClick={() => {
                          setAbaAtiva(aba.id);
                          setFiltro('');
                        }}
                      >
                        <i className={`bi ${aba.icone} me-1`} />
                        {aba.label}
                      </button>
                    </li>
                  ))}
                </ul>

                <div className="d-flex flex-wrap gap-2">
                  <button
                    type="button"
                    className={`btn btn-sm ${ocultarValores ? 'btn-warning' : 'btn-outline-secondary'}`}
                    onClick={() => setOcultarValores((atual) => !atual)}
                    title={ocultarValores ? 'Mostrar valores monetários' : 'Ocultar valores monetários'}
                  >
                    <i className={`bi ${ocultarValores ? 'bi-eye-slash-fill' : 'bi-eye-fill'} me-1`} />
                    {ocultarValores ? 'Valores ocultos' : 'Ocultar valores'}
                  </button>
                  <button
                    type="button"
                    className="btn btn-outline-dark btn-sm"
                    onClick={() => acionarImpressao('aba')}
                  >
                    <i className="bi bi-printer me-1" />
                    Imprimir aba atual
                  </button>
                  <button
                    type="button"
                    className="btn btn-dark btn-sm"
                    onClick={() => acionarImpressao('tudo')}
                  >
                    <i className="bi bi-printer-fill me-1" />
                    Imprimir tudo
                  </button>
                </div>
              </div>

              {abaAtiva !== 'resumo' && (
                <div className="input-group input-group-sm" style={{ maxWidth: 380 }}>
                  <span className="input-group-text bg-light">
                    <i className="bi bi-search" />
                  </span>
                  <input
                    type="text"
                    className="form-control"
                    placeholder={`Filtrar em ${abaInfo?.label}...`}
                    value={filtro}
                    onChange={(e) => setFiltro(e.target.value)}
                  />
                  {filtro && (
                    <button
                      type="button"
                      className="btn btn-outline-secondary"
                      onClick={() => setFiltro('')}
                    >
                      Limpar
                    </button>
                  )}
                </div>
              )}
            </div>

            {/* Visão Geral & Gráficos */}
            {(imprimirTudo || abaAtiva === 'resumo') && (
              <>
                <SummaryCards resumo={dados.resumo} />
                <ChapasChartSection
                  chapas={dados.chapas}
                  abs={dados.abs}
                  resumo={dados.resumo}
                  modoImpressao={imprimirTudo}
                />
              </>
            )}

            {/* Módulos */}
            {((imprimirTudo && dados.modulos.length > 0) || (!imprimirTudo && abaAtiva === 'modulos')) && (
              <ModulosTable
                modulos={dados.modulos}
                valorTotal={dados.cabecalho.valor_total_modulos}
                filtro={imprimirTudo ? '' : filtro}
                ocultarValores={ocultarValores}
                onImprimir={() => acionarImpressao('aba', 'modulos')}
              />
            )}

            {/* Chapas (no "Imprimir tudo", já está completa junto ao gráfico acima) */}
            {!imprimirTudo && abaAtiva === 'chapas' && (
              <ChapasTable
                chapas={dados.chapas}
                resumo={dados.resumo}
                filtro={filtro}
                onImprimir={() => acionarImpressao('aba', 'chapas')}
              />
            )}

            {/* ABS (no "Imprimir tudo", já está completa junto ao gráfico acima) */}
            {!imprimirTudo && abaAtiva === 'abs' && (
              <AbsTable
                abs={dados.abs}
                totalMetros={dados.resumo.total_abs_metros}
                filtro={filtro}
                onImprimir={() => acionarImpressao('aba', 'abs')}
              />
            )}

            {/* Ferragens */}
            {((imprimirTudo && dados.ferragens.length > 0) || (!imprimirTudo && abaAtiva === 'ferragens')) && (
              <FerragensTable
                ferragens={dados.ferragens}
                resumo={dados.resumo}
                filtro={imprimirTudo ? '' : filtro}
                onImprimir={() => acionarImpressao('aba', 'ferragens')}
              />
            )}

            {/* Perfis */}
            {((imprimirTudo && dados.perfis.length > 0) || (!imprimirTudo && abaAtiva === 'perfis')) && (
              <PerfisTable
                perfis={dados.perfis}
                totalPecas={dados.resumo.total_perfis_pecas}
                filtro={imprimirTudo ? '' : filtro}
                onImprimir={() => acionarImpressao('aba', 'perfis')}
              />
            )}

            {/* Portas e Frentes MDF */}
            {((imprimirTudo && dados.portas_mdf.length > 0) || (!imprimirTudo && abaAtiva === 'portas_mdf')) && (
              <PortasMdfTable
                portasMdf={dados.portas_mdf}
                resumo={dados.resumo}
                filtro={imprimirTudo ? '' : filtro}
                onImprimir={() => acionarImpressao('aba', 'portas_mdf')}
              />
            )}

            {/* Portas Verticale */}
            {((imprimirTudo && dados.portas_perfil.length > 0) || (!imprimirTudo && abaAtiva === 'portas_perfil')) && (
              <PortasVerticaleTable
                portasPerfil={dados.portas_perfil}
                totalPortas={dados.resumo.total_portas_perfil}
                filtro={imprimirTudo ? '' : filtro}
                onImprimir={() => acionarImpressao('aba', 'portas_perfil')}
              />
            )}
          </>
        )}
      </main>
    </div>
  );
}
