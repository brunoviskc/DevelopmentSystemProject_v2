import {
  ArcElement,
  BarElement,
  CategoryScale,
  Chart as ChartJS,
  Legend,
  LinearScale,
  Tooltip,
} from 'chart.js';
import { Bar, Doughnut } from 'react-chartjs-2';
import { formatarNumero, formatarPercentual } from '../utils/formatters';

ChartJS.register(ArcElement, Tooltip, Legend, CategoryScale, LinearScale, BarElement);

const PALETA = [
  '#0f172a',
  '#b45309',
  '#2563eb',
  '#059669',
  '#7c3aed',
  '#dc2626',
  '#0891b2',
  '#ca8a04',
  '#475569',
  '#db2777',
];

export default function ChapasChartSection({ chapas, abs, resumo, modoImpressao = false }) {
  const chapasData = {
    labels: chapas.map((item) => item.chapa),
    datasets: [
      {
        label: 'Participação (%)',
        data: chapas.map((item) => item.percentual),
        backgroundColor: chapas.map((_, idx) => PALETA[idx % PALETA.length]),
        borderColor: '#ffffff',
        borderWidth: 2,
      },
    ],
  };

  const chapasOptions = {
    responsive: true,
    maintainAspectRatio: false,
    animation: false,
    cutout: '58%',
    plugins: {
      legend: {
        position: 'bottom',
        labels: {
          boxWidth: 12,
          padding: 12,
          font: { size: 11 },
        },
      },
      tooltip: {
        callbacks: {
          label(ctx) {
            const item = chapas[ctx.dataIndex];
            if (!item) return '';
            return ` ${item.chapa}: ${formatarPercentual(item.percentual)} (${formatarNumero(item.quantidade, 1)} chapas | ${formatarNumero(item.area_m2, 2)} m²)`;
          },
        },
      },
    },
  };

  const absData = {
    labels: abs.map((item) => item.codigo),
    datasets: [
      {
        label: 'Metragem (m)',
        data: abs.map((item) => item.metragem),
        backgroundColor: abs.map((_, idx) => PALETA[(idx + 2) % PALETA.length]),
        borderRadius: 6,
      },
    ],
  };

  const absOptions = {
    indexAxis: 'y',
    responsive: true,
    maintainAspectRatio: false,
    animation: false,
    plugins: {
      legend: { display: false },
      tooltip: {
        callbacks: {
          label(ctx) {
            const item = abs[ctx.dataIndex];
            if (!item) return '';
            return ` ${formatarNumero(item.metragem, 2)} m (${formatarPercentual(item.percentual)})`;
          },
        },
      },
    },
    scales: {
      x: {
        beginAtZero: true,
        ticks: {
          callback: (value) => `${value} m`,
        },
      },
    },
  };

  const mostrarChapas = !modoImpressao || chapas.length > 0;
  const mostrarAbs = !modoImpressao || abs.length > 0;

  if (!mostrarChapas && !mostrarAbs) {
    return null;
  }

  return (
    <div className="row g-4 mb-4 print-charts-row">
      {mostrarChapas && (
        <div className="col-lg-6 print-chart-col">
          <div className="section-card p-4 print-section chart-card">
            <div className="d-flex justify-content-between align-items-center mb-3">
              <div>
                <h6 className="fw-bold mb-0">
                  <i className="bi bi-pie-chart-fill me-2 text-warning" />
                  Distribuição Percentual de Chapas
                </h6>
                <small className="text-muted">
                  Total: {formatarNumero(resumo.total_chapas, 1)} chapas (
                  {formatarNumero(resumo.total_area_chapas_m2, 2)} m²)
                </small>
              </div>
            </div>

            {chapas.length === 0 ? (
              <div className="text-muted text-center py-5">
                Nenhuma chapa encontrada neste projeto.
              </div>
            ) : (
              <>
                <div className="chart-canvas-wrapper mb-3">
                  <Doughnut data={chapasData} options={chapasOptions} />
                </div>

                <div className="table-responsive">
                  <table className="table table-sm align-middle mb-0">
                    <thead>
                      <tr>
                        <th>Chapa</th>
                        <th className="text-end text-nowrap">Área (m²)</th>
                        <th className="text-end text-nowrap">Qtd</th>
                        <th className="text-end text-nowrap" style={{ width: 145 }}>
                          % Uso
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {chapas.map((item, idx) => (
                        <tr key={item.chapa}>
                          <td className="fw-semibold">
                            <span
                              className="d-inline-block rounded-circle me-2"
                              style={{
                                width: 10,
                                height: 10,
                                backgroundColor: PALETA[idx % PALETA.length],
                              }}
                            />
                            {item.chapa}
                          </td>
                          <td className="text-end tabular-nums text-nowrap">
                            {formatarNumero(item.area_m2, 2)}
                          </td>
                          <td className="text-end tabular-nums fw-semibold text-nowrap">
                            {formatarNumero(item.quantidade, 1)}
                          </td>
                          <td className="text-end tabular-nums text-nowrap">
                            <div className="d-flex align-items-center justify-content-end gap-2">
                              <div className="progress flex-grow-1 no-print" style={{ height: 6 }}>
                                <div
                                  className="progress-bar"
                                  style={{
                                    width: `${item.percentual}%`,
                                    backgroundColor: PALETA[idx % PALETA.length],
                                  }}
                                />
                              </div>
                              <span className="fw-semibold">
                                {formatarPercentual(item.percentual)}
                              </span>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                    <tfoot>
                      <tr className="table-light fw-bold">
                        <td>Total</td>
                        <td className="text-end tabular-nums text-nowrap">
                          {formatarNumero(resumo.total_area_chapas_m2, 2)}
                        </td>
                        <td className="text-end tabular-nums text-nowrap">
                          {formatarNumero(resumo.total_chapas, 1)}
                        </td>
                        <td className="text-end tabular-nums text-nowrap">100,00%</td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </>
            )}
          </div>
        </div>
      )}

      {mostrarAbs && (
        <div className="col-lg-6 print-chart-col">
          <div className="section-card p-4 print-section chart-card">
            <div className="d-flex justify-content-between align-items-center mb-3">
              <div>
                <h6 className="fw-bold mb-0">
                  <i className="bi bi-bar-chart-steps me-2 text-info" />
                  Consumo de Fita de Borda (ABS)
                </h6>
                <small className="text-muted">
                  Total: {formatarNumero(resumo.total_abs_metros, 2)} metros lineares
                </small>
              </div>
            </div>

            {abs.length === 0 ? (
              <div className="text-muted text-center py-5">
                Nenhuma fita ABS encontrada neste projeto.
              </div>
            ) : (
              <>
                <div className="chart-canvas-wrapper mb-3">
                  <Bar data={absData} options={absOptions} />
                </div>

                <div className="table-responsive">
                  <table className="table table-sm align-middle mb-0">
                    <thead>
                      <tr>
                        <th>Código ABS</th>
                        <th className="text-end text-nowrap">Metragem (m)</th>
                        <th className="text-end text-nowrap">% Total</th>
                      </tr>
                    </thead>
                    <tbody>
                      {abs.map((item) => (
                        <tr key={item.codigo}>
                          <td className="fw-semibold">{item.codigo}</td>
                          <td className="text-end tabular-nums fw-semibold text-nowrap">
                            {formatarNumero(item.metragem, 2)} m
                          </td>
                          <td className="text-end tabular-nums text-nowrap">
                            {formatarPercentual(item.percentual)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                    <tfoot>
                      <tr className="table-light fw-bold">
                        <td>Total</td>
                        <td className="text-end tabular-nums text-nowrap">
                          {formatarNumero(resumo.total_abs_metros, 2)} m
                        </td>
                        <td className="text-end tabular-nums text-nowrap">100,00%</td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
