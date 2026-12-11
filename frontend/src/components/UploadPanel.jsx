import { useRef, useState } from 'react';

export default function UploadPanel({
  arquivo,
  inspecao,
  inspecionando,
  analisando,
  cliente,
  corEspecial,
  corVidroEspecial,
  erro,
  onSelecionarArquivo,
  onChangeCliente,
  onChangeCorEspecial,
  onChangeCorVidroEspecial,
  onAnalisar,
  onLimpar,
}) {
  const inputRef = useRef(null);
  const [arrastando, setArrastando] = useState(false);

  function handleFileList(files) {
    if (files && files.length > 0) {
      onSelecionarArquivo(files[0]);
    }
  }

  function handleDrop(event) {
    event.preventDefault();
    setArrastando(false);
    handleFileList(event.dataTransfer.files);
  }

  return (
    <div className="section-card p-4 shadow-sm mb-4 no-print">
      <div className="d-flex flex-wrap justify-content-between align-items-center mb-3 gap-2">
        <div>
          <h5 className="mb-1 fw-bold">
            <i className="bi bi-database-up me-2 text-primary" />
            Importar Projeto (.MDB)
          </h5>
          <p className="text-muted small mb-0">
            Envie o arquivo do Access para gerar gráficos de chapas, resumo financeiro e listagens de impressão.
          </p>
        </div>
        {arquivo && (
          <button
            type="button"
            className="btn btn-outline-secondary btn-sm"
            onClick={onLimpar}
            disabled={analisando || inspecionando}
          >
            <i className="bi bi-arrow-counterclockwise me-1" />
            Novo arquivo
          </button>
        )}
      </div>

      <form
        onSubmit={(e) => {
          e.preventDefault();
          onAnalisar();
        }}
      >
        <div
          className={`upload-dropzone p-4 text-center mb-3 ${arrastando ? 'is-dragging' : ''}`}
          onClick={() => inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setArrastando(true);
          }}
          onDragLeave={() => setArrastando(false)}
          onDrop={handleDrop}
          role="button"
          tabIndex={0}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') inputRef.current?.click();
          }}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".mdb,.accdb"
            className="d-none"
            onChange={(e) => handleFileList(e.target.files)}
          />

          {!arquivo ? (
            <>
              <i className="bi bi-cloud-arrow-up fs-1 text-primary d-block mb-2" />
              <div className="fw-semibold">Clique ou arraste seu arquivo .MDB aqui</div>
              <div className="text-muted small">Formatos aceitos: .mdb e .accdb</div>
            </>
          ) : (
            <div className="d-flex flex-column align-items-center gap-1">
              <i className="bi bi-file-earmark-check-fill fs-2 text-success" />
              <div className="fw-semibold">{arquivo.name}</div>
              <div className="text-muted small">
                {(arquivo.size / 1024).toFixed(1)} KB
                {inspecionando && ' — Lendo ambiente...'}
                {inspecao && (
                  <>
                    {' • '}
                    <span className="badge text-bg-dark ms-1">
                      Ambiente: {inspecao.ambiente || 'Não informado'}
                    </span>
                    <span className="badge text-bg-light border ms-1">
                      {inspecao.total_registros} registros
                    </span>
                  </>
                )}
              </div>
            </div>
          )}
        </div>

        <div className="row g-3 align-items-end">
          <div className="col-md-4">
            <label htmlFor="clienteInput" className="form-label fw-semibold small mb-1">
              Nome do Cliente
            </label>
            <input
              id="clienteInput"
              type="text"
              className="form-control"
              placeholder="Ex.: BRUNO SILVA"
              value={cliente}
              onChange={(e) => onChangeCliente(e.target.value)}
            />
          </div>

          {inspecao?.possui_perfil_especial && (
            <div className="col-md-4">
              <label htmlFor="corEspecialInput" className="form-label fw-semibold small mb-1">
                Cor do Perfil Especial
                <span className="badge text-bg-warning ms-2">Detectado no MDB</span>
              </label>
              <input
                id="corEspecialInput"
                type="text"
                className="form-control border-warning"
                placeholder="Ex.: CHAMPAGNE, PRETO, DOURADO"
                value={corEspecial}
                onChange={(e) => onChangeCorEspecial(e.target.value)}
              />
            </div>
          )}

          {inspecao?.possui_vidro_especial && (
            <div className="col-md-4">
              <label htmlFor="corVidroInput" className="form-label fw-semibold small mb-1">
                Cor do Vidro Especial
                <span className="badge text-bg-info ms-2">Detectado no MDB</span>
              </label>
              <input
                id="corVidroInput"
                type="text"
                className="form-control border-info"
                placeholder="Ex.: REFLECTA BRONZE, FUMÊ"
                value={corVidroEspecial}
                onChange={(e) => onChangeCorVidroEspecial(e.target.value)}
              />
            </div>
          )}

          <div className="col-md-auto ms-auto">
            <button
              type="submit"
              className="btn btn-dark px-4"
              disabled={!arquivo || analisando || inspecionando}
            >
              {analisando ? (
                <>
                  <span className="spinner-border spinner-border-sm me-2" />
                  Processando...
                </>
              ) : (
                <>
                  <i className="bi bi-bar-chart-fill me-2" />
                  Gerar Análise
                </>
              )}
            </button>
          </div>
        </div>

        {erro && (
          <div className="alert alert-danger mt-3 mb-0 d-flex align-items-center" role="alert">
            <i className="bi bi-exclamation-triangle-fill me-2" />
            <div>{erro}</div>
          </div>
        )}
      </form>
    </div>
  );
}
