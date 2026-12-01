// Localiza as colunas da aba "Quadro" de forma tolerante a mudanças de cabeçalho
// (acentos, maiúsculas/minúsculas e nomes alternativos como CHAPA1 / Coluna 1).

function normalizar(txt) {
  return String(txt || '')
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-zA-Z0-9]/g, '')
    .toUpperCase();
}

const CANDIDATOS = {
  matricula: ['CHAPA1', 'CHAPA', 'Coluna 1', 'MATRICULA', 'MATRÍCULA'],
  nome:      ['NOME', 'NOME COLABORADOR', 'COLABORADOR'],
  funcao:    ['Função que atua', 'FUNCAO', 'FUNÇÃO', 'FUNÇÃO NO RM', 'CARGO'],
};

function mapearColunas(headerValues) {
  const porNorm = {};
  (headerValues || []).forEach(h => {
    const n = normalizar(h);
    if (n && !(n in porNorm)) porNorm[n] = h;
  });
  const mapa = {};
  for (const [campo, nomes] of Object.entries(CANDIDATOS)) {
    mapa[campo] = null;
    for (const nome of nomes) {
      const real = porNorm[normalizar(nome)];
      if (real) { mapa[campo] = real; break; }
    }
  }
  return mapa;
}

async function lerQuadro(sheet) {
  const rows = await sheet.getRows();
  const mapa = mapearColunas(sheet.headerValues);
  console.log('[QUADRO] Colunas mapeadas:', mapa);
  const val = (row, col) => (col ? String(row.get(col) ?? '').trim() : '');
  return rows.map(row => ({
    matricula: val(row, mapa.matricula),
    nome:      val(row, mapa.nome),
    funcao:    val(row, mapa.funcao),
  }));
}

module.exports = { lerQuadro, mapearColunas, normalizar };
