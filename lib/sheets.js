const { GoogleSpreadsheet } = require('google-spreadsheet');
const { JWT } = require('google-auth-library');

function parsePrivateKey(raw) {
  let key = raw.replace(/^["']+|["']+$/g, '').trim();
  key = key.replace(/\\n/g, '\n');
  const BEGIN = '-----BEGIN PRIVATE KEY-----';
  const END = '-----END PRIVATE KEY-----';
  const bi = key.indexOf(BEGIN);
  const ei = key.indexOf(END);
  if (bi !== -1 && ei !== -1) {
    const body = key.substring(bi + BEGIN.length, ei).replace(/\s+/g, '');
    const lines = body.match(/.{1,64}/g) || [];
    key = `${BEGIN}\n${lines.join('\n')}\n${END}\n`;
  }
  return key;
}

class SheetsService {
  constructor() {
    this.doc = null;
    this.initialized = false;

    this.cache = {};
    this.cacheTTL = {
      default:      60  * 1000,
      quadro:       5  * 60 * 1000,
      qlp:          5  * 60 * 1000,
      mapaCarga:    60 * 1000,
      buffer:       10 * 1000,
      base:         30 * 1000,
      usuarios:     10 * 60 * 1000,
    };
  }

  // ===== HELPERS DE CACHE =====

  getCached(key) {
    const item = this.cache[key];
    if (!item) return null;
    const ttl = this.cacheTTL[key.split(':')[0]] || this.cacheTTL.default;
    if (Date.now() - item.timestamp < ttl) {
      console.log(`[CACHE HIT] ${key}`);
      return item.data;
    }
    delete this.cache[key];
    return null;
  }

  setCache(key, data) {
    this.cache[key] = { data, timestamp: Date.now() };
    console.log(`[CACHE SET] ${key}`);
  }

  invalidateCache(key) {
    if (key) {
      Object.keys(this.cache).forEach(k => {
        if (k.startsWith(key)) delete this.cache[k];
      });
      console.log(`[CACHE INVALIDADO] ${key}*`);
    } else {
      this.cache = {};
      console.log('[CACHE LIMPO] Total');
    }
  }

  // ===== CONEXÃO =====

  async init() {
    if (this.initialized) return this.doc;
    try {
      const clientEmail = process.env.GOOGLE_SHEETS_CLIENT_EMAIL;
      const rawKey = process.env.GOOGLE_SHEETS_PRIVATE_KEY;
      const sheetId = process.env.GOOGLE_SHEETS_ID;

      if (!clientEmail) throw new Error('Variável GOOGLE_SHEETS_CLIENT_EMAIL não configurada');
      if (!rawKey) throw new Error('Variável GOOGLE_SHEETS_PRIVATE_KEY não configurada');
      if (!sheetId) throw new Error('Variável GOOGLE_SHEETS_ID não configurada');

      const privateKey = parsePrivateKey(rawKey);

      const serviceAccountAuth = new JWT({
        email: clientEmail,
        key: privateKey,
        scopes: ['https://www.googleapis.com/auth/spreadsheets'],
      });
      this.auth = serviceAccountAuth;
      this.spreadsheetId = sheetId;
      this.doc = new GoogleSpreadsheet(sheetId, serviceAccountAuth);
      await this.doc.loadInfo();
      this.initialized = true;
      return this.doc;
    } catch (error) {
      throw new Error('Falha na conexão: ' + error.message);
    }
  }

  // ===== HELPER: Data no fuso de Manaus (GMT-4) =====
  // O servidor roda em UTC. Sem ajuste de fuso, meia-noite UTC ainda é
  // 20h do dia anterior em Manaus, gerando datas erradas.
  getDataHojeBR() {
    const agora = new Date();
    return agora.toLocaleDateString('pt-BR', { timeZone: 'America/Manaus' });
  }

  // ===== HELPERS DE PLANILHA (cabeçalhos tolerantes a acento/espaço) =====

  // Tira acentos, espaços extras e maiúsculas: "Função " == "FUNCAO"
  _norm(s) {
    return String(s || '')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .toLowerCase().replace(/\s+/g, ' ').trim();
  }

  // Acha o nome real do cabeçalho na aba, aceitando variações
  _col(sheet, ...candidatos) {
    const alvo = candidatos.map(c => this._norm(c));
    return (sheet.headerValues || []).find(h => alvo.includes(this._norm(h))) || null;
  }

  // Lê uma célula como texto aparado
  _v(row, col) {
    return col ? String(row.get(col) || '').trim() : '';
  }

  // Garante que todas as colunas necessárias existem na aba
  _exigir(aba, cols) {
    const faltando = Object.entries(cols).filter(([, v]) => !v).map(([k]) => k);
    if (faltando.length) {
      throw new Error(`Aba ${aba}: cabeçalho não encontrado para: ${faltando.join(', ')}`);
    }
  }

  // "1/12/2026" e "01/12/2026" passam a ser iguais
  _normData(s) {
    const m = String(s || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (!m) return String(s || '').trim();
    const ano = m[3].length === 2 ? '20' + m[3] : m[3];
    return `${m[1].padStart(2, '0')}/${m[2].padStart(2, '0')}/${ano}`;
  }

  async _carregarLista() {
    await this.init();
    const sheet = this.doc.sheetsByTitle['Lista'];
    if (!sheet) return null;
    const rows = await sheet.getRows();
    const c = {
      sup:    this._col(sheet, 'Supervisor'),
      grupo:  this._col(sheet, 'Grupo', 'Aba'),
      mat:    this._col(sheet, 'matricula'),
      nome:   this._col(sheet, 'Nome'),
      funcao: this._col(sheet, 'Função', 'Funcao'),
      status: this._col(sheet, 'status'),
      desvio: this._col(sheet, 'desvio'),
    };
    this._exigir('Lista', c);
    return { sheet, rows, c };
  }

  // matrícula -> função, a partir da aba Quadro (já vem em cache)
  async _mapaFuncoes() {
    const quadro = await this.buscarColaboradores('');
    return new Map(quadro.map(q => [q.matricula, q.funcao]));
  }

  // ===== AUTH =====

  async validarLogin(usuario, senha) {
    try {
      await this.init();

      const cacheKey = 'usuarios:todos';
      let rows = this.getCached(cacheKey);

      if (!rows) {
        const sheet = this.doc.sheetsByTitle['Usuarios'];
        if (!sheet) return { ok: false, msg: 'Aba Usuarios não encontrada' };
        rows = await sheet.getRows();
        this.setCache(cacheKey, rows.map(r => ({
          usuario: String(r.get('Usuario') || '').trim(),
          senha:   String(r.get('Senha')   || '').trim(),
          aba:     String(r.get('Aba')     || '').trim(),
        })));
      }

      const rowsData = this.getCached(cacheKey);
      const abas = rowsData
        .filter(r => r.usuario === usuario && r.senha === senha && r.aba)
        .map(r => r.aba);

      const unicas = [...new Set(abas)];
      return unicas.length > 0
        ? { ok: true, usuario, abas: unicas }
        : { ok: false, msg: 'Login inválido' };

    } catch (error) {
      return { ok: false, msg: error.message };
    }
  }

  // ===== COLABORADORES =====
  // Lê os cabeçalhos do Quadro tolerando acento/espaço.

  async buscarColaboradores(filtro = '') {
    try {
      await this.init();

      const cacheKey = 'quadro:todos';
      let lista = this.getCached(cacheKey);

      if (!lista) {
        const sheet = this.doc.sheetsByTitle['Quadro'];
        if (!sheet) return [];
        const rows = await sheet.getRows();

        const cMat  = this._col(sheet, 'Coluna 1', 'Matricula');
        const cNome = this._col(sheet, 'NOME');
        // ordem de prioridade para a função
        const cFuncs = ['Função que atua', 'FUNÇÃO NO RM', 'Função', 'Cargo']
          .map(n => this._col(sheet, n)).filter(Boolean);

        lista = rows.map(row => ({
          matricula: this._v(row, cMat),
          nome:      this._v(row, cNome),
          funcao:    cFuncs.map(col => this._v(row, col)).find(Boolean) || '',
        })).filter(c => c.nome);
        this.setCache(cacheKey, lista);
      }

      if (!filtro) return lista;

      const f = filtro.toLowerCase();
      return lista.filter(c =>
        c.nome.toLowerCase().includes(f) ||
        c.matricula.toLowerCase().includes(f)
      );

    } catch (error) {
      console.error('Erro busca:', error);
      return [];
    }
  }

  // ===== BUFFER (Lista) =====
  // Regra: UMA linha por matrícula + grupo na aba Lista (vale o último envio).

  async adicionarBuffer(supervisor, aba, colaborador) {
    try {
      console.log('[SHEETS] Adicionando ao buffer:', { supervisor, aba, colaborador });
      const L = await this._carregarLista();
      if (!L) return { ok: false, msg: 'Aba Lista não encontrada' };
      const { sheet, rows, c } = L;

      const mat  = String(colaborador.matricula).trim();
      const nome = String(colaborador.nome || '').trim();
      let funcao = String(colaborador.funcao || '').trim();
      if (!funcao) funcao = (await this._mapaFuncoes()).get(mat) || '';

      // chave da Lista: matrícula + grupo
      const doColab = rows.filter(r =>
        this._v(r, c.mat) === mat && this._v(r, c.grupo) === aba
      );

      // Não existe: cria
      if (doColab.length === 0) {
        await sheet.addRow({
          [c.sup]: supervisor, [c.grupo]: aba, [c.mat]: mat,
          [c.nome]: nome, [c.funcao]: funcao, [c.status]: '', [c.desvio]: ''
        });
        this.invalidateCache('buffer:');
        return { ok: true };
      }

      // Já existe: a última ocorrência é a mais recente; as outras são duplicatas
      const atual   = doColab[doColab.length - 1];
      const antigas = doColab.slice(0, -1);

      const novos = {};
      if (this._v(atual, c.sup) !== supervisor) {
        // envio diferente do último (outro supervisor): substitui e zera status/desvio
        novos[c.sup] = supervisor;
        novos[c.status] = '';
        novos[c.desvio] = '';
      }
      if (nome && this._v(atual, c.nome) !== nome) novos[c.nome] = nome;
      if (funcao && this._v(atual, c.funcao) !== funcao) novos[c.funcao] = funcao;

      const mudou = Object.keys(novos).length > 0;
      if (mudou) {
        Object.entries(novos).forEach(([col, val]) => atual.set(col, val));
        await atual.save();
      }

      // apaga duplicatas antigas de baixo para cima (a linha não se desloca)
      for (const r of antigas.sort((a, b) => b.rowNumber - a.rowNumber)) {
        await r.delete();
      }

      this.invalidateCache('buffer:');
      return {
        ok: true,
        msg: mudou ? 'Registro atualizado'
          : antigas.length ? 'Duplicatas removidas'
          : 'Colaborador já está na lista'
      };

    } catch (error) {
      console.error('[SHEETS] Erro ao adicionar:', error);
      return { ok: false, msg: error.message };
    }
  }

  async getBuffer(supervisor, aba) {
    try {
      await this.init();

      const cacheKey = `buffer:${supervisor}:${aba}`;
      const cached = this.getCached(cacheKey);
      if (cached) return cached;

      const L = await this._carregarLista();
      if (!L) return [];
      const { rows, c } = L;

      // um item por matrícula (se ainda sobrar duplicata, a última vence)
      const porMat = new Map();
      rows.forEach(row => {
        if (this._v(row, c.sup) !== supervisor || this._v(row, c.grupo) !== aba) return;
        const mat = this._v(row, c.mat);
        if (!mat) return;
        porMat.set(mat, {
          matricula: mat,
          nome:      this._v(row, c.nome),
          funcao:    this._v(row, c.funcao),
          status:    this._v(row, c.status),
          desvio:    this._v(row, c.desvio),
        });
      });

      let buffer = [...porMat.values()];

      // Função vazia na Lista? completa pelo Quadro usando a matrícula
      if (buffer.some(b => !b.funcao)) {
        const mapa = await this._mapaFuncoes();
        buffer = buffer.map(b => ({ ...b, funcao: b.funcao || mapa.get(b.matricula) || '' }));
      }

      this.setCache(cacheKey, buffer);
      return buffer;

    } catch (error) {
      console.error('[SHEETS] Erro ao buscar buffer:', error);
      return [];
    }
  }

  // Localiza as linhas do colaborador na Lista da "chave" (grupo ou supervisor)
  async _acharNaLista(chave, matricula) {
    const L = await this._carregarLista();
    if (!L) return null;
    const mat = String(matricula).trim();
    const candidatas = L.rows.filter(r =>
      this._v(r, L.c.mat) === mat &&
      (this._v(r, L.c.grupo) === chave || this._v(r, L.c.sup) === chave)
    );
    return { ...L, candidatas };
  }

  async _atualizarCampoLista(chave, matricula, campo, valor) {
    try {
      const f = await this._acharNaLista(chave, matricula);
      if (!f) return { ok: false, msg: 'Aba Lista não encontrada' };
      if (f.candidatas.length === 0) return { ok: false, msg: 'Colaborador não encontrado' };

      // a mais recente
      const row = f.candidatas[f.candidatas.length - 1];
      const novo = String(valor || '').trim();
      // só grava se mudou
      if (this._v(row, f.c[campo]) !== novo) {
        row.set(f.c[campo], novo);
        await row.save();
      }
      this.invalidateCache('buffer:');
      return { ok: true };

    } catch (error) {
      return { ok: false, msg: error.message };
    }
  }

  async atualizarStatusBufferPorAba(chave, matricula, status) {
    return this._atualizarCampoLista(chave, matricula, 'status', status);
  }

  async atualizarDesvioBufferPorAba(chave, matricula, desvio) {
    return this._atualizarCampoLista(chave, matricula, 'desvio', desvio);
  }

  async removerBufferPorAba(chave, matricula) {
    try {
      const f = await this._acharNaLista(chave, matricula);
      if (!f) return { ok: false, msg: 'Aba Lista não encontrada' };
      if (f.candidatas.length === 0) return { ok: false, msg: 'Colaborador não encontrado' };

      for (const r of f.candidatas.sort((a, b) => b.rowNumber - a.rowNumber)) {
        await r.delete();
      }
      this.invalidateCache('buffer:');
      return { ok: true };

    } catch (error) {
      return { ok: false, msg: error.message };
    }
  }

  // ===== SALVAR NA BASE =====
  // Regras:
  // - UMA linha por matrícula por dia; só grava o que mudou
  // - Novas linhas vão para a primeira linha livre depois do último dado
  //   (não depende de "append", que era enganado pelas fórmulas da coluna L)
  // - Nunca escreve em colunas com fórmula (ex.: "Truno") e nunca apaga a linha
  //   da planilha: remover = limpar as células; a ordenação compacta tudo
  // - No fim, ordena por Data, Nome, Supervisor (só as colunas antes da fórmula)

  // Chamada direta à API do Google Sheets (usa a mesma credencial do JWT)
  async _api(method, path, { params, data } = {}) {
    const url = `https://sheets.googleapis.com/v4/spreadsheets/${this.spreadsheetId}${path}`;
    const res = await this.auth.request({ url, method, params, data });
    return res.data;
  }

  // índice de coluna (0 = A) -> letra(s)
  _letra(n) {
    let s = '';
    n += 1;
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  _nomeAba(sheet) {
    return `'${String(sheet.title).replace(/'/g, "''")}'`;
  }

  // intervalo A{ini}:{última coluna}{fim}; colFim = número de colunas (exclusivo)
  _a1(sheet, linhaIni, linhaFim, colFim) {
    return `${this._nomeAba(sheet)}!A${linhaIni}:${this._letra(colFim - 1)}${linhaFim}`;
  }

  _a1Celula(sheet, linha, colIdx) {
    return `${this._nomeAba(sheet)}!${this._letra(colIdx)}${linha}`;
  }

  // Quantas colunas (a partir de A) são "dados". Para na primeira coluna com
  // fórmula (detectada nas primeiras linhas) ou chamada "Truno".
  async _fimDadosBase(sheet) {
    const headers = sheet.headerValues || [];
    let fim = headers.length;

    const protegidas = ['Truno'].map(n => this._norm(n));
    headers.forEach((h, i) => {
      if (protegidas.includes(this._norm(h)) && i < fim) fim = i;
    });

    try {
      await sheet.loadCells({
        startRowIndex: 1, endRowIndex: 4,
        startColumnIndex: 0, endColumnIndex: headers.length
      });
      for (let r = 1; r < 4; r++) {
        for (let col = 0; col < fim; col++) {
          const cell = sheet.getCell(r, col);
          if (cell && cell.formula) { fim = col; break; }
        }
      }
    } catch (e) {
      console.warn('[SHEETS] Não foi possível detectar colunas com fórmula:', e.message);
    }
    return fim;
  }

  async salvarNaBase(dados) {
    try {
      await this.init();
      const sheet = this.doc.sheetsByTitle['Base'];
      if (!sheet) return { ok: false, msg: 'Aba Base não encontrada' };

      const hoje = this.getDataHojeBR();
      console.log(`[SHEETS] Data usada para salvar: ${hoje}`);

      // 1) normaliza o envio: um item por matrícula (se repetir, a última vence)
      const envio = new Map();
      for (const linha of dados) {
        const [sup, aba, mat, nome, funcao, status, desvio] =
          (Array.isArray(linha) ? linha : []).map(v => String(v ?? '').trim());
        if (!mat) {
          console.warn('[SHEETS] Linha ignorada: sem matrícula', linha);
          continue;
        }
        envio.set(mat, { sup, aba, nome, funcao, status, desvio });
      }
      if (envio.size === 0) return { ok: false, msg: 'Nenhum dado válido para salvar' };

      const chaveDe = (s, a) => (a ? `${s}:${a}` : s);
      const primeiro = envio.values().next().value;
      const chave = chaveDe(primeiro.sup, primeiro.aba);

      // 2) lê a Base
      const rows = await sheet.getRows();
      const c = {
        sup:    this._col(sheet, 'Supervisor'),
        aba:    this._col(sheet, 'Aba', 'Grupo'),
        mat:    this._col(sheet, 'Matricula'),
        nome:   this._col(sheet, 'Nome'),
        funcao: this._col(sheet, 'Função', 'Funcao'),
        status: this._col(sheet, 'Status'),
        desvio: this._col(sheet, 'Desvio'),
        data:   this._col(sheet, 'Data'),
      };
      this._exigir('Base', c);

      const headers = sheet.headerValues;
      const idx = {};
      Object.keys(c).forEach(k => { idx[k] = headers.indexOf(c[k]); });

      const fimDados = await this._fimDadosBase(sheet);
      Object.keys(idx).forEach(k => {
        if (idx[k] >= fimDados) {
          throw new Error(`Aba Base: a coluna "${c[k]}" está depois da coluna de fórmula`);
        }
      });

      // última linha que realmente tem dado (ignora linhas só com fórmula)
      const temDado = r => this._v(r, c.mat) || this._v(r, c.nome);
      const ultimaComDados = rows.reduce(
        (mx, r) => (temDado(r) ? Math.max(mx, r.rowNumber) : mx), 1
      );

      const doDia = rows.filter(r => this._normData(this._v(r, c.data)) === hoje);
      const porMat = new Map();
      for (const r of doDia) {
        const m = this._v(r, c.mat);
        if (!porMat.has(m)) porMat.set(m, []);
        porMat.get(m).push(r);
      }

      console.log(`[SHEETS] Base: ${doDia.length} linhas de hoje, ${envio.size} no envio (chave="${chave}"), última linha com dado: ${ultimaComDados}`);

      let atualizados = 0, inalterados = 0;
      const novos = [];
      const edicoes = [];       // células a alterar: { range, values }
      const apagar = new Set(); // linhas a limpar

      // 3) compara com o que já existe hoje
      for (const [mat, d] of envio) {
        const existentes = porMat.get(mat) || [];

        if (existentes.length === 0) {
          novos.push({
            sup: d.sup, aba: d.aba, mat, nome: d.nome, funcao: d.funcao,
            status: d.status, desvio: d.desvio, data: hoje
          });
          continue;
        }

        const manter = existentes[existentes.length - 1];    // a mais recente
        existentes.slice(0, -1).forEach(r => apagar.add(r)); // duplicatas do dia

        const campos = {
          sup:    d.sup,
          aba:    d.aba,
          nome:   d.nome,
          funcao: d.funcao || this._v(manter, c.funcao),
          status: d.status,
          desvio: d.desvio,
        };
        let mudou = false;
        for (const [k, val] of Object.entries(campos)) {
          if (this._v(manter, c[k]) !== val) {
            mudou = true;
            edicoes.push({ range: this._a1Celula(sheet, manter.rowNumber, idx[k]), values: [[val]] });
          }
        }
        if (mudou) atualizados++; else inalterados++;
      }

      // 4) quem saiu da lista deste supervisor/aba hoje também sai da Base
      for (const r of doDia) {
        const m = this._v(r, c.mat);
        if (envio.has(m)) continue;
        if (chaveDe(this._v(r, c.sup), this._v(r, c.aba)) === chave) apagar.add(r);
      }

      // 5) grava SOMENTE as células alteradas (nunca a linha inteira,
      //    para não sobrescrever a fórmula da coluna L)
      if (edicoes.length) {
        await this._api('POST', '/values:batchUpdate', {
          data: { valueInputOption: 'USER_ENTERED', data: edicoes }
        });
      }

      // 6) remover = limpar as colunas de dados; a ordenação fecha os buracos
      const limpar = [...apagar];
      if (limpar.length) {
        await this._api('POST', '/values:batchClear', {
          data: { ranges: limpar.map(r => this._a1(sheet, r.rowNumber, r.rowNumber, fimDados)) }
        });
      }

      // 7) novos: primeira linha livre depois do último dado
      let ultimaLinha = ultimaComDados;
      if (novos.length) {
        const ini = ultimaComDados + 1;
        const fim = ini + novos.length - 1;

        if (fim > sheet.rowCount) {
          await sheet.resize({ rowCount: fim + 100, columnCount: sheet.columnCount });
        }

        const chaveCol = {};
        Object.keys(c).forEach(k => { chaveCol[c[k]] = k; });
        const valores = novos.map(n =>
          headers.slice(0, fimDados).map(h => (chaveCol[h] ? n[chaveCol[h]] : ''))
        );

        await this._api('PUT', `/values/${encodeURIComponent(this._a1(sheet, ini, fim, fimDados))}`, {
          params: { valueInputOption: 'USER_ENTERED' },
          data: { values: valores }
        });
        ultimaLinha = fim;
      }

      // 8) ordena: Data, Nome, Supervisor (vazios vão para o fim)
      let ordenou = true;
      if (ultimaLinha >= 3) {
        try {
          await this._api('POST', ':batchUpdate', {
            data: {
              requests: [{
                sortRange: {
                  range: {
                    sheetId: sheet.sheetId,
                    startRowIndex: 1,
                    endRowIndex: ultimaLinha,
                    startColumnIndex: 0,
                    endColumnIndex: fimDados
                  },
                  sortSpecs: [
                    { dimensionIndex: idx.data, sortOrder: 'ASCENDING' },
                    { dimensionIndex: idx.nome, sortOrder: 'ASCENDING' },
                    { dimensionIndex: idx.sup,  sortOrder: 'ASCENDING' },
                  ]
                }
              }]
            }
          });
        } catch (e) {
          ordenou = false;
          console.error('[SHEETS] Erro ao ordenar a Base:', e.message);
        }
      }

      this.invalidateCache('base:');

      const resumo = `${envio.size} colaboradores: ${novos.length} novos, ${atualizados} atualizados, ` +
                     `${inalterados} sem mudança, ${limpar.length} removidos`;
      console.log(`[SHEETS] Concluído: ${resumo}`);
      return {
        ok: true,
        msg: ordenou ? resumo : `${resumo} (salvo, mas não foi possível ordenar a Base)`,
        ordenado: ordenou,
        totais: { novos: novos.length, atualizados, inalterados, removidos: limpar.length }
      };

    } catch (error) {
      console.error('[SHEETS] Erro em salvarNaBase:', error);
      return { ok: false, msg: error.message };
    }
  }

  // ===== MAPA DE CARGA =====

  async getMapaCarga(filtros = {}) {
    try {
      await this.init();

      const cacheKey = 'mapaCarga:todos';
      const cached = this.getCached(cacheKey);
      if (cached) return cached;

      console.log('[SHEETS] Carregando Mapa de Carga do Sheets...');
      const sheet = this.doc.sheetsByTitle['Mapa de Carga'];
      if (!sheet) return [];

      const rows = await sheet.getRows();
      const dados = [];

      rows.forEach(row => {
        const carga = String(row.get('Carga') || '').trim();
        if (!carga) return;

        dados.push({
          empresa:         String(row.get('Empresa')           || '').trim(),
          sm:              String(row.get('SM')                 || '').trim(),
          deposito:        String(row.get('Deposito')           || '').trim(),
          box:             String(row.get('BOX')                || '').trim(),
          carga,
          descricao:       String(row.get('Descrição')          || '').trim(),
          ton:             String(row.get('Ton')                || '0').trim(),
          m3:              parseFloat(String(row.get('M³') || row.get('Volume') || '0').replace(',', '.')) || 0,
          valor:           String(row.get('Valor')              || '0').trim(),
          rup:             String(row.get('Rup')                || '').trim(),
          visitasPendente: String(row.get('Visitas Pendente')   || '0').trim(),
          inclusao:        String(row.get('inclusão')           || '').trim(),
          roteirizacao:    String(row.get('Roteirização')       || '').trim(),
          dataRot:         String(row.get('Data Rot')           || '').trim(),
          geracaoMesa:     String(row.get('Geração Mesa')       || '').trim(),
          reposicao:       String(row.get('Reposição')          || '').trim(),
          paleteBox:       String(row.get('Palete_Box')         || '').trim(),
          baixa:           String(row.get('Baixa')              || '').trim(),
          statusSep:       String(row.get('Separação st')       || '').trim(),
          finalSeparacao:  String(row.get('Final separação')    || '').trim(),
          conferencia:     String(row.get('Conferencia')        || '').trim(),
          statusConf:      String(row.get('conf. St')           || '').trim(),
          loja:            String(row.get('Loja')               || '').trim(),
          diaOferta:       String(row.get('Dia oferta')         || '').trim(),
          prioridade:      String(row.get('Prioridade')         || '').trim(),
          totalVertical:   String(row.get('Total_Vertical')     || '').trim(),
          segmento:        String(row.get('Segmento')           || '').trim(),
          tipoLoja:        String(row.get('Tipo Loja')          || '').trim(),
          conjugada:       String(row.get('Conjugada')          || '').trim(),
        });
      });

      this.setCache(cacheKey, dados);
      console.log(`[SHEETS] ${dados.length} cargas carregadas e cacheadas`);
      return dados;

    } catch (error) {
      console.error('[SHEETS] Erro ao carregar Mapa de Carga:', error);
      throw error;
    }
  }

  async getCargasSemBox(filtros = {}) {
    const todas = await this.getMapaCarga(filtros);
    return todas.filter(c => !c.box || c.box === '');
  }

  async getEstadoBoxes() {
    const todas = await this.getMapaCarga();
    return todas
      .filter(c => c.box && c.box !== '')
      .map(c => ({
        box:       c.box,
        carga:     c.carga,
        descricao: c.descricao,
        loja:      c.loja,
        tipoLoja:  c.tipoLoja,
        m3:        c.m3,
        dataRot:   c.dataRot,
        valor:     c.valor,
      }));
  }

  async alocarCargaBox(boxNum, cargaId) {
    try {
      await this.init();
      const sheet = this.doc.sheetsByTitle['Mapa de Carga'];
      if (!sheet) return { ok: false, msg: 'Aba Mapa de Carga não encontrada' };

      const rows = await sheet.getRows();
      for (const row of rows) {
        if (String(row.get('Carga') || '').trim() === String(cargaId)) {
          row.set('BOX', String(boxNum));
          await row.save();
          this.invalidateCache('mapaCarga:');
          return { ok: true, msg: `Carga alocada no BOX ${boxNum}` };
        }
      }
      return { ok: false, msg: 'Carga não encontrada' };

    } catch (error) {
      console.error('[SHEETS] Erro ao alocar carga:', error);
      return { ok: false, msg: error.message };
    }
  }

  async liberarBox(boxNum) {
    try {
      await this.init();
      const sheet = this.doc.sheetsByTitle['Mapa de Carga'];
      if (!sheet) return { ok: false, msg: 'Aba Mapa de Carga não encontrada' };

      const rows = await sheet.getRows();
      let liberados = 0;
      for (const row of rows) {
        if (String(row.get('BOX') || '').trim() === String(boxNum)) {
          row.set('BOX', '');
          await row.save();
          liberados++;
        }
      }

      this.invalidateCache('mapaCarga:');
      return { ok: true, msg: `BOX ${boxNum} liberado`, cargas: liberados };

    } catch (error) {
      console.error('[SHEETS] Erro ao liberar BOX:', error);
      return { ok: false, msg: error.message };
    }
  }

  async atualizarMapaCarga(carga, campos) {
    try {
      await this.init();
      const sheet = this.doc.sheetsByTitle['Mapa de Carga'];
      if (!sheet) return { ok: false, msg: 'Aba Mapa de Carga não encontrada' };

      const rows = await sheet.getRows();
      for (const row of rows) {
        if (String(row.get('Carga') || '').trim() === String(carga)) {
          Object.keys(campos).forEach(col => row.set(col, campos[col]));
          await row.save();
          this.invalidateCache('mapaCarga:');
          return { ok: true };
        }
      }
      return { ok: false, msg: 'Carga não encontrada' };

    } catch (error) {
      return { ok: false, msg: error.message };
    }
  }

  async limparColunasMapaCarga() {
    try {
      await this.init();
      const sheet = this.doc.sheetsByTitle['Mapa de Carga'];
      if (!sheet) return { ok: false, msg: 'Aba Mapa de Carga não encontrada' };

      await sheet.loadHeaderRow();
      const headers = sheet.headerValues;

      const colunasParaLimpar = ['Empresa','SM','Deposito','BOX','Carga','Coluna 1','Descrição','sp','Ton','M³','Valor','Rup','Visita Picking','Volume','Coluna 2','inclusão','Roteirização','Geração Mesa','"','Reposição','Palete_Box','Baixa','Separação','Final separação','Conferencia','seotr'];
      const colunasProtegidas = ['Visitas Pendente','Separação st','conf. St','Loja','Dia oferta','Prioridade','Total_Vertical','Segmento','Tipo Loja','Data Rot','Conjugada'];

      const indicesColunas = [];
      colunasParaLimpar.forEach(col => {
        const idx = headers.indexOf(col);
        if (idx !== -1 && !colunasProtegidas.includes(col)) {
          indicesColunas.push(idx);
        }
      });

      if (indicesColunas.length === 0) return { ok: false, msg: 'Nenhuma coluna encontrada para limpar' };

      await sheet.loadCells();
      const totalRows = sheet.rowCount;
      let linhasLimpas = 0;

      for (let row = 1; row < totalRows; row++) {
        for (const colIndex of indicesColunas) {
          const cell = sheet.getCell(row, colIndex);
          if (cell) cell.value = '';
        }
        linhasLimpas++;
        if (linhasLimpas % 100 === 0) await sheet.saveUpdatedCells();
      }
      await sheet.saveUpdatedCells();

      this.invalidateCache('mapaCarga:');
      return {
        ok: true,
        msg: `${linhasLimpas} linhas limpas em ${indicesColunas.length} colunas!`,
        total: linhasLimpas,
        colunasLimpas: indicesColunas.length,
        colunasProtegidas: colunasProtegidas.length,
      };

    } catch (error) {
      console.error('[SHEETS] Erro ao limpar:', error);
      return { ok: false, msg: 'Erro ao limpar colunas: ' + error.message };
    }
  }

  async processarMapaCargaColado(dadosColados) {
    try {
      if (!dadosColados || dadosColados.length === 0) return { ok: false, msg: 'Nenhum dado fornecido' };

      await this.init();
      const sheet = this.doc.sheetsByTitle['Mapa de Carga'];
      if (!sheet) return { ok: false, msg: 'Aba Mapa de Carga não encontrada' };

      await sheet.loadHeaderRow();
      const headers = sheet.headerValues;
      const headerMap = {};
      headers.forEach((h, idx) => { if (h) headerMap[h.trim()] = idx; });

      const linhasProcessadas = [];

      dadosColados.forEach((linha, idx) => {
        try {
          const campos = Array.isArray(linha) ? linha : String(linha).split('\t');
          if (campos.length < 10) return;

          const carga     = String(campos[4]  || '').trim();
          const descricao = String(campos[6]  || '').trim();
          if (!carga || !descricao) return;

          const dataRot = String(campos[16] || '').trim();
          linhasProcessadas.push({
            'Empresa':        String(campos[0]  || '').trim(),
            'SM':             String(campos[1]  || '').trim(),
            'Deposito':       String(campos[2]  || '').trim(),
            'BOX':            String(campos[3]  || '').trim(),
            'Carga':          carga,
            'Coluna 1':       String(campos[5]  || '').trim(),
            'Descrição':      descricao,
            'sp':             String(campos[7]  || '').trim(),
            'Ton':            String(campos[8]  || '').trim(),
            'M³':             String(campos[9]  || '').trim(),
            'Volume':         String(campos[9]  || '').trim(),
            'Valor':          String(campos[10] || '').trim(),
            'Rup':            String(campos[11] || '').trim(),
            'Visita Picking': String(campos[12] || '').trim(),
            'Coluna 2':       String(campos[13] || '').trim(),
            'inclusão':       String(campos[14] || '').trim(),
            'Roteirização':   String(campos[15] || '').trim(),
            'Data Rot':       dataRot.includes(' ') ? dataRot.split(' ')[0] : dataRot,
            'Geração Mesa':   String(campos[17] || '').trim(),
            '"':              String(campos[18] || '').trim(),
            'Reposição':      String(campos[19] || '').trim(),
            'Palete_Box':     String(campos[20] || '').trim(),
            'Baixa':          String(campos[21] || '').trim(),
            'Separação':      String(campos[22] || '').trim(),
            'Final separação':String(campos[23] || '').trim(),
            'Conferencia':    String(campos[24] || '').trim(),
            'seotr':          String(campos[25] || '').trim(),
          });
        } catch (e) {
          console.error(`[SHEETS] Erro linha ${idx + 1}:`, e);
        }
      });

      if (linhasProcessadas.length === 0) return { ok: false, msg: 'Nenhuma linha válida para processar' };

      const rows = await sheet.getRows();
      const lote = 50;

      if (rows.length === 0) {
        for (let i = 0; i < linhasProcessadas.length; i += lote) {
          await sheet.addRows(linhasProcessadas.slice(i, i + lote));
        }
      } else {
        await sheet.loadCells();
        const maxLinhas = Math.min(rows.length, linhasProcessadas.length);
        for (let i = 0; i < maxLinhas; i++) {
          Object.keys(linhasProcessadas[i]).forEach(col => {
            const colIndex = headerMap[col];
            if (colIndex !== undefined) {
              const cell = sheet.getCell(i + 1, colIndex);
              if (cell) cell.value = linhasProcessadas[i][col];
            }
          });
          if ((i + 1) % 50 === 0) await sheet.saveUpdatedCells();
        }
        await sheet.saveUpdatedCells();

        if (linhasProcessadas.length > rows.length) {
          const novas = linhasProcessadas.slice(rows.length);
          for (let i = 0; i < novas.length; i += lote) {
            await sheet.addRows(novas.slice(i, i + lote));
          }
        }
      }

      this.invalidateCache('mapaCarga:');
      return { ok: true, msg: `${linhasProcessadas.length} cargas processadas com sucesso!`, total: linhasProcessadas.length };

    } catch (error) {
      console.error('[SHEETS] Erro no processamento:', error);
      return { ok: false, msg: error.message };
    }
  }

  // ===== IMPORTAR DADOS COLADOS NA BASE =====
  // Aceita dados tab-separados [Matricula, Nome, Função, Status, Desvio]
  // e aplica a mesma regra do salvarNaBase (1 linha por matrícula por dia).
  async processarBaseColado(supervisor, aba, dadosColados) {
    if (!dadosColados || dadosColados.length === 0) {
      return { ok: false, msg: 'Nenhum dado fornecido' };
    }
    const dados = dadosColados.map(l => {
      const cols = Array.isArray(l) ? l : String(l).split('\t');
      return [supervisor, aba, cols[0], cols[1], cols[2], cols[3], cols[4]];
    });
    return this.salvarNaBase(dados);
  }
}

module.exports = new SheetsService();
