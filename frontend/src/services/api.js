const API_BASE_URL = (import.meta.env.VITE_API_URL || '').replace(/\/$/, '');

async function parseError(response) {
  try {
    const data = await response.json();
    if (data?.detail) {
      return typeof data.detail === 'string'
        ? data.detail
        : JSON.stringify(data.detail);
    }
  } catch {
    // fallback para erro de texto simples
  }
  return `Erro na requisição (HTTP ${response.status}).`;
}

export async function verificarSaudeApi() {
  const response = await fetch(`${API_BASE_URL}/health`);
  if (!response.ok) {
    throw new Error(await parseError(response));
  }
  return response.json();
}

export async function inspecionarProjetoMdb(arquivo) {
  const formData = new FormData();
  formData.append('arquivo', arquivo);

  const response = await fetch(`${API_BASE_URL}/api/v1/projetos/inspecionar`, {
    method: 'POST',
    body: formData,
  });

  if (!response.ok) {
    throw new Error(await parseError(response));
  }
  return response.json();
}

export async function analisarProjetoMdb({
  arquivo,
  cliente = '',
  corEspecial = '',
  corVidroEspecial = '',
}) {
  const formData = new FormData();
  formData.append('arquivo', arquivo);
  formData.append('cliente', cliente);

  if (corEspecial.trim()) {
    formData.append('cor_especial', corEspecial.trim());
  }
  if (corVidroEspecial.trim()) {
    formData.append('cor_vidro_especial', corVidroEspecial.trim());
  }

  const response = await fetch(`${API_BASE_URL}/api/v1/projetos/analisar`, {
    method: 'POST',
    body: formData,
  });

  if (!response.ok) {
    throw new Error(await parseError(response));
  }
  return response.json();
}
