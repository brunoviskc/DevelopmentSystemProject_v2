import { formatarDataAtual, formatarInteiro, formatarMoeda, formatarNumero } from '../utils/formatters';

export default function AmbienteHeader({
  cabecalho,
  resumo,
  tituloImpressao,
  ocultarValores = false,
}) {
  const emitidoEm = formatarDataAtual();

  return (
    <header className="ambiente-header-card p-4 shadow-sm mb-4">
      <div className="row g-3 align-items-center">
        <div className="col-lg-7">
          <div className="d-flex flex-wrap align-items-center gap-2 mb-1">
            <span className="badge text-bg-dark text-uppercase">Ambiente</span>
            {tituloImpressao && (
              <span className="badge text-bg-secondary print-only">{tituloImpressao}</span>
            )}
            <span className="text-muted small ms-auto ms-sm-0">
              <i className="bi bi-calendar3 me-1" />
              Emissão: {emitidoEm}
            </span>
          </div>

          <h2 className="fw-bold mb-2 text-uppercase">
            {cabecalho.ambiente || 'AMBIENTE NÃO INFORMADO'}
          </h2>

          <div className="d-flex flex-wrap gap-3 text-secondary small">
            <div>
              <strong className="text-dark">Cliente:</strong>{' '}
              {cabecalho.cliente || 'Não informado'}
            </div>

            {cabecalho.cor_puxador?.length > 0 && (
              <div>
                <strong className="text-dark">Puxador / Perfil:</strong>{' '}
                {cabecalho.cor_puxador.join(', ')}
              </div>
            )}

            {cabecalho.cor_especial_aplicada && (
              <div>
                <strong className="text-dark">Cor Especial:</strong>{' '}
                {cabecalho.cor_especial_aplicada}
              </div>
            )}

            {cabecalho.cor_vidro_especial_aplicada && (
              <div>
                <strong className="text-dark">Vidro Especial:</strong>{' '}
                {cabecalho.cor_vidro_especial_aplicada}
              </div>
            )}
          </div>
        </div>

        <div className="col-lg-5">
          {!ocultarValores && (
            <div className="row g-2 text-lg-end">
              <div className="col-6">
                <div className="p-2 px-3 rounded bg-light border">
                  <div className="text-muted small">Valor Total do Projeto</div>
                  <div className="fs-5 fw-bold text-dark tabular-nums">
                    {formatarMoeda(cabecalho.valor_total)}
                  </div>
                </div>
              </div>
              <div className="col-6">
                <div className="p-2 px-3 rounded bg-light border">
                  <div className="text-muted small">Valor dos Módulos</div>
                  <div className="fs-5 fw-bold text-success tabular-nums">
                    {formatarMoeda(cabecalho.valor_total_modulos)}
                  </div>
                </div>
              </div>
            </div>
          )}

          <div className="d-flex flex-wrap justify-content-lg-end gap-2 mt-2 small text-muted">
            <span>
              <strong>{formatarInteiro(resumo.total_modulos)}</strong> módulos
            </span>
            <span>•</span>
            <span>
              <strong>{formatarNumero(resumo.total_chapas, 1)}</strong> chapas
            </span>
            <span>•</span>
            <span>
              <strong>{formatarInteiro(resumo.total_ferragens_unidades)}</strong> ferragens
            </span>
            <span>•</span>
            <span>
              <strong>{formatarInteiro(resumo.total_portas_mdf + resumo.total_frentes_mdf)}</strong> portas/frentes MDF
            </span>
            <span>•</span>
            <span>
              <strong>{formatarInteiro(resumo.total_portas_perfil)}</strong> portas Verticale
            </span>
          </div>
        </div>
      </div>

      {(cabecalho.requer_cor_especial || cabecalho.requer_cor_vidro_especial) && (
        <div className="alert alert-warning mt-3 mb-0 py-2 small no-print">
          <i className="bi bi-info-circle-fill me-2" />
          Este projeto possui itens marcados como <strong>ESPECIAL</strong> sem cor definida.
          Preencha o campo correspondente acima e clique em <strong>Gerar Análise</strong> para atualizar os códigos.
        </div>
      )}
    </header>
  );
}
