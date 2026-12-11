import { formatarInteiro, formatarNumero } from '../utils/formatters';

export default function SummaryCards({ resumo }) {
  const cards = [
    {
      titulo: 'Módulos',
      valor: formatarInteiro(resumo.total_modulos),
      subtitulo: 'Itens filtrados',
      icone: 'bi-boxes',
      cor: 'text-primary',
    },
    {
      titulo: 'Chapas',
      valor: formatarNumero(resumo.total_chapas, 1),
      subtitulo: `${formatarNumero(resumo.total_area_chapas_m2, 2)} m² totais`,
      icone: 'bi-layers-fill',
      cor: 'text-warning',
    },
    {
      titulo: 'Fita ABS',
      valor: `${formatarNumero(resumo.total_abs_metros, 2)} m`,
      subtitulo: 'Metragem total',
      icone: 'bi-rulers',
      cor: 'text-info',
    },
    {
      titulo: 'Ferragens',
      valor: formatarInteiro(resumo.total_ferragens_unidades),
      subtitulo: `${formatarInteiro(resumo.total_ferragens_tipos)} tipos distintos`,
      icone: 'bi-tools',
      cor: 'text-secondary',
    },
    {
      titulo: 'Portas & Frentes MDF',
      valor: formatarInteiro(resumo.total_portas_mdf + resumo.total_frentes_mdf),
      subtitulo: `${resumo.total_portas_mdf} portas • ${resumo.total_frentes_mdf} frentes`,
      icone: 'bi-door-closed-fill',
      cor: 'text-success',
    },
    {
      titulo: 'Portas Verticale',
      valor: formatarInteiro(resumo.total_portas_perfil),
      subtitulo: `${formatarInteiro(resumo.total_perfis_pecas)} perfis no projeto`,
      icone: 'bi-window-sidebar',
      cor: 'text-dark',
    },
  ];

  return (
    <div className="row g-3 mb-4 kpi-grid">
      {cards.map((card) => (
        <div className="col-6 col-md-4 col-xl-2" key={card.titulo}>
          <div className="kpi-card p-3 h-100">
            <div className="d-flex justify-content-between align-items-start mb-2">
              <span className="text-muted small fw-semibold">{card.titulo}</span>
              <i className={`bi ${card.icone} ${card.cor} fs-5`} />
            </div>
            <div className="fs-4 fw-bold tabular-nums">{card.valor}</div>
            <div className="text-muted small">{card.subtitulo}</div>
          </div>
        </div>
      ))}
    </div>
  );
}
