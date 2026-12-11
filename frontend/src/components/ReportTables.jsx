import {
  formatarInteiro,
  formatarMoeda,
  formatarNumero,
  formatarPercentual,
} from '../utils/formatters';

function SectionCard({ titulo, icone, subtitulo, children, onImprimirSecao }) {
  return (
    <section className="section-card p-4 mb-4 print-section">
      <div className="d-flex flex-wrap justify-content-between align-items-center gap-2 mb-3">
        <div>
          <h5 className="fw-bold mb-0">
            <i className={`bi ${icone} me-2`} />
            {titulo}
          </h5>
          {subtitulo && <small className="text-muted">{subtitulo}</small>}
        </div>
        {onImprimirSecao && (
          <button
            type="button"
            className="btn btn-outline-dark btn-sm no-print"
            onClick={onImprimirSecao}
          >
            <i className="bi bi-printer me-1" />
            Imprimir lista
          </button>
        )}
      </div>
      {children}
    </section>
  );
}

function EmptyState({ mensagem }) {
  return <div className="text-muted text-center py-4 small">{mensagem}</div>;
}

function formatarItensModulo(itens) {
  return itens && itens.length > 0 ? itens.join(', ') : '—';
}

export function ModulosTable({ modulos, valorTotal, filtro, ocultarValores = false, onImprimir }) {
  const possuiItem = modulos.some((m) => m.item != null);
  const itens = modulos.filter((m) =>
    `${m.item ?? ''} ${m.codigo} ${m.largura} ${m.profundidade} ${m.altura}`
      .toLowerCase()
      .includes(filtro.toLowerCase()),
  );

  const subtitulo = ocultarValores
    ? `${modulos.length} itens`
    : `${modulos.length} itens • Valor total: ${formatarMoeda(valorTotal)}`;

  return (
    <SectionCard
      titulo="Listagem de Módulos"
      icone="bi-boxes text-primary"
      subtitulo={subtitulo}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhum módulo encontrado." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th>{possuiItem ? 'Item' : '#'}</th>
                <th>Código</th>
                <th className="text-center">Qtd</th>
                <th className="text-end">Largura (mm)</th>
                <th className="text-end">Profundidade (mm)</th>
                <th className="text-end">Altura (mm)</th>
                {!ocultarValores && <th className="text-end">Preço</th>}
              </tr>
            </thead>
            <tbody>
              {itens.map((item, index) => (
                <tr key={`${item.item ?? 'sem-item'}-${item.codigo}-${index}`}>
                  <td className="text-muted tabular-nums">
                    {possuiItem ? (
                      item.item != null ? (
                        <span className="badge text-bg-dark tabular-nums">{item.item}</span>
                      ) : (
                        '—'
                      )
                    ) : (
                      index + 1
                    )}
                  </td>
                  <td className="fw-semibold">{item.codigo}</td>
                  <td className="text-center tabular-nums">{formatarInteiro(item.quantidade)}</td>
                  <td className="text-end tabular-nums">{formatarInteiro(item.largura)}</td>
                  <td className="text-end tabular-nums">{formatarInteiro(item.profundidade)}</td>
                  <td className="text-end tabular-nums">{formatarInteiro(item.altura)}</td>
                  {!ocultarValores && (
                    <td className="text-end tabular-nums fw-semibold">
                      {formatarMoeda(item.preco)}
                    </td>
                  )}
                </tr>
              ))}
            </tbody>
            {!ocultarValores && (
              <tfoot>
                <tr className="table-light fw-bold">
                  <td colSpan={6} className="text-end">
                    Total dos Módulos
                  </td>
                  <td className="text-end tabular-nums">{formatarMoeda(valorTotal)}</td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      )}
    </SectionCard>
  );
}

export function ChapasTable({ chapas, resumo, filtro, onImprimir }) {
  const itens = chapas.filter((c) => c.chapa.toLowerCase().includes(filtro.toLowerCase()));

  return (
    <SectionCard
      titulo="Relação de Chapas (MDF)"
      icone="bi-layers-fill text-warning"
      subtitulo={`Total estimado: ${formatarNumero(resumo.total_chapas, 1)} chapas (${formatarNumero(resumo.total_area_chapas_m2, 2)} m²)`}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhuma chapa encontrada." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th>Chapa</th>
                <th className="text-end">Área (m²)</th>
                <th className="text-end">Quantidade (chapas)</th>
                <th className="text-end">Participação (%)</th>
              </tr>
            </thead>
            <tbody>
              {itens.map((item) => (
                <tr key={item.chapa}>
                  <td className="fw-semibold">{item.chapa}</td>
                  <td className="text-end tabular-nums">{formatarNumero(item.area_m2, 2)}</td>
                  <td className="text-end tabular-nums fw-semibold">
                    {formatarNumero(item.quantidade, 1)}
                  </td>
                  <td className="text-end tabular-nums">{formatarPercentual(item.percentual)}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="table-light fw-bold">
                <td>Total</td>
                <td className="text-end tabular-nums">
                  {formatarNumero(resumo.total_area_chapas_m2, 2)}
                </td>
                <td className="text-end tabular-nums">
                  {formatarNumero(resumo.total_chapas, 1)}
                </td>
                <td className="text-end tabular-nums">100,00%</td>
              </tr>
            </tfoot>
          </table>
        </div>
      )}
    </SectionCard>
  );
}

export function AbsTable({ abs, totalMetros, filtro, onImprimir }) {
  const itens = abs.filter((a) => a.codigo.toLowerCase().includes(filtro.toLowerCase()));

  return (
    <SectionCard
      titulo="Listagem de Fita de Borda (ABS)"
      icone="bi-rulers text-info"
      subtitulo={`Metragem total: ${formatarNumero(totalMetros, 2)} m`}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhuma fita ABS encontrada." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th>Código ABS</th>
                <th className="text-end">Metragem (m)</th>
                <th className="text-end">Participação (%)</th>
              </tr>
            </thead>
            <tbody>
              {itens.map((item) => (
                <tr key={item.codigo}>
                  <td className="fw-semibold">{item.codigo}</td>
                  <td className="text-end tabular-nums fw-semibold">
                    {formatarNumero(item.metragem, 2)} m
                  </td>
                  <td className="text-end tabular-nums">{formatarPercentual(item.percentual)}</td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="table-light fw-bold">
                <td>Total</td>
                <td className="text-end tabular-nums">{formatarNumero(totalMetros, 2)} m</td>
                <td className="text-end tabular-nums">100,00%</td>
              </tr>
            </tfoot>
          </table>
        </div>
      )}
    </SectionCard>
  );
}

export function FerragensTable({ ferragens, resumo, filtro, onImprimir }) {
  const itens = ferragens.filter((f) =>
    `${f.codigo} ${f.descricao} ${f.medidas || ''}`
      .toLowerCase()
      .includes(filtro.toLowerCase()),
  );

  return (
    <SectionCard
      titulo="Listagem de Ferragens"
      icone="bi-tools text-secondary"
      subtitulo={`${resumo.total_ferragens_tipos} itens distintos • ${formatarInteiro(resumo.total_ferragens_unidades)} unidades no total`}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhuma ferragem encontrada." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th style={{ width: 42 }} className="text-center">
                  Conf.
                </th>
                <th>Descrição</th>
                <th>Código</th>
                <th className="text-end text-nowrap">Medidas</th>
                <th className="text-end text-nowrap">Quantidade</th>
              </tr>
            </thead>
            <tbody>
              {itens.map((item, idx) => (
                <tr key={`${item.codigo}-${item.descricao}-${item.medidas || idx}`}>
                  <td className="text-center text-muted">☐</td>
                  <td className="fw-semibold">{item.descricao}</td>
                  <td className="text-muted small">{item.codigo}</td>
                  <td className="text-end tabular-nums text-nowrap">
                    {item.medidas ? (
                      <span className="fw-semibold text-dark">{item.medidas}</span>
                    ) : (
                      <span className="text-muted">—</span>
                    )}
                  </td>
                  <td className="text-end tabular-nums fw-bold text-nowrap">
                    {formatarInteiro(item.quantidade)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </SectionCard>
  );
}

export function PerfisTable({ perfis, totalPecas, filtro, onImprimir }) {
  const itens = perfis.filter((p) =>
    `${p.codigo} ${p.descricao} ${p.largura}`
      .toLowerCase()
      .includes(filtro.toLowerCase()),
  );

  return (
    <SectionCard
      titulo="Listagem de Perfis, Trilhos e Cabideiros"
      icone="bi-distribute-horizontal text-dark"
      subtitulo={`${formatarInteiro(totalPecas)} peças no total`}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhum perfil encontrado." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th style={{ width: 42 }} className="text-center">
                  Conf.
                </th>
                <th>Descrição</th>
                <th>Código</th>
                <th className="text-center">Qtd</th>
                <th className="text-end">Medida (mm)</th>
              </tr>
            </thead>
            <tbody>
              {itens.map((item, idx) => (
                <tr key={`${item.codigo}-${item.largura}-${idx}`}>
                  <td className="text-center text-muted">☐</td>
                  <td className="fw-semibold">{item.descricao}</td>
                  <td className="text-muted small">{item.codigo}</td>
                  <td className="text-center tabular-nums fw-bold">
                    {formatarInteiro(item.quantidade)}
                  </td>
                  <td className="text-end tabular-nums">
                    {item.largura > 0 ? `${formatarInteiro(item.largura)} mm` : '—'}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </SectionCard>
  );
}

export function PortasMdfTable({ portasMdf, resumo, filtro, onImprimir }) {
  const itens = portasMdf.filter((p) =>
    `${(p.itens || []).join(' ')} ${p.tipo} ${p.codigo} ${p.descricao} ${p.material || ''} ${p.perfil || ''}`
      .toLowerCase()
      .includes(filtro.toLowerCase()),
  );

  return (
    <SectionCard
      titulo="Portas e Frentes em MDF"
      icone="bi-door-closed-fill text-success"
      subtitulo={`${resumo.total_portas_mdf} portas • ${resumo.total_frentes_mdf} frentes de gaveta`}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhuma porta ou frente em MDF encontrada neste projeto." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th className="text-center text-nowrap">Item</th>
                <th className="text-nowrap">Tipo</th>
                <th>Descrição</th>
                <th className="text-nowrap">Material (MDF)</th>
                <th className="text-nowrap">Perfil / Puxador</th>
                <th className="text-center text-nowrap">Qtd</th>
                <th className="text-end text-nowrap">Altura (mm)</th>
                <th className="text-end text-nowrap">Largura (mm)</th>
                <th className="text-end text-nowrap">Esp. (mm)</th>
              </tr>
            </thead>
            <tbody>
              {itens.map((item, idx) => (
                <tr key={`${item.codigo}-${item.altura}-${item.largura}-${idx}`}>
                  <td className="text-center tabular-nums fw-semibold">
                    {formatarItensModulo(item.itens)}
                  </td>
                  <td className="text-nowrap">
                    <span
                      className={`badge ${item.tipo === 'PORTA' ? 'text-bg-success' : 'text-bg-primary'}`}
                    >
                      {item.tipo}
                    </span>
                  </td>
                  <td>
                    <div className="fw-semibold">{item.descricao}</div>
                    <div className="text-muted small">{item.codigo}</div>
                  </td>
                  <td className="fw-semibold text-nowrap">{item.material || '—'}</td>
                  <td className="text-nowrap">{item.perfil || '—'}</td>
                  <td className="text-center tabular-nums fw-bold text-nowrap">
                    {formatarInteiro(item.quantidade)}
                  </td>
                  <td className="text-end tabular-nums text-nowrap">
                    {formatarInteiro(item.altura)}
                  </td>
                  <td className="text-end tabular-nums text-nowrap">
                    {formatarInteiro(item.largura)}
                  </td>
                  <td className="text-end tabular-nums text-nowrap">
                    {formatarInteiro(item.espessura)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </SectionCard>
  );
}

export function PortasVerticaleTable({ portasPerfil, totalPortas, filtro, onImprimir }) {
  const itens = portasPerfil.filter((p) =>
    `${p.item ?? ''} ${p.id} ${p.codigo} ${p.descricao} ${p.acabamento || ''}`
      .toLowerCase()
      .includes(filtro.toLowerCase()),
  );

  return (
    <SectionCard
      titulo="Portas de Perfil (Verticale)"
      icone="bi-window-sidebar text-dark"
      subtitulo={`${formatarInteiro(totalPortas)} portas em perfil no total`}
      onImprimirSecao={onImprimir}
    >
      {itens.length === 0 ? (
        <EmptyState mensagem="Nenhuma porta de perfil Verticale encontrada neste projeto." />
      ) : (
        <div className="table-responsive">
          <table className="table table-hover table-sm align-middle mb-0">
            <thead>
              <tr>
                <th className="text-center text-nowrap">Item</th>
                <th>ID</th>
                <th>Perfil</th>
                <th>Acabamento (Vidro / MDF)</th>
                <th className="text-center">Qtd</th>
                <th className="text-end">Largura (mm)</th>
                <th className="text-end">Altura (mm)</th>
              </tr>
            </thead>
            <tbody>
              {itens.map((item) => (
                <tr key={item.id}>
                  <td className="text-center tabular-nums">
                    {item.item != null ? (
                      <span className="badge text-bg-dark tabular-nums">{item.item}</span>
                    ) : (
                      <span className="text-muted">—</span>
                    )}
                  </td>
                  <td className="text-muted tabular-nums">#{item.id}</td>
                  <td>
                    <div className="fw-semibold">{item.descricao}</div>
                    <div className="text-muted small">{item.codigo}</div>
                  </td>
                  <td className="fw-semibold">{item.acabamento || 'Não identificado'}</td>
                  <td className="text-center tabular-nums fw-bold">
                    {formatarInteiro(item.quantidade)}
                  </td>
                  <td className="text-end tabular-nums">{formatarInteiro(item.largura)}</td>
                  <td className="text-end tabular-nums">{formatarInteiro(item.altura)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </SectionCard>
  );
}
