/**
 * Checklist por modelo/tipo de equipamento + checklist do implemento vinculado.
 *
 * - GET  /api/checklist/perfis    -> perfis de checklist (da lista ItensChecklist, coluna "Perfil")
 *                                    e os dados da Frota necessários para escolher o perfil.
 * - POST /api/checklist/detalhes  -> grava o checklist completo (equipamento + implemento) na lista
 *                                    ChecklistDetalhes (opcional — se a lista não existir, só avisa).
 *
 * O checklist "geral" (itens sem Perfil) continua sendo servido pelo caminho de sempre
 * (/api/dados-iniciais e /api/checklist); este módulo não mexe nele.
 */
const NOMES = { itens: 'ItensChecklist', detalhes: 'ChecklistDetalhes', config: 'Configuracoes' };
const ENV_IDS = { itens: 'LISTA_ITENS_CHECKLIST_ID', detalhes: 'LISTA_CHECKLIST_DETALHES_ID', config: 'LISTA_CONFIGURACOES_ID' };

function criar(deps) {
  const { graphGet, graphPost, SITE_ID, exigirOperadorLogado } = deps;
  const salvarAssinatura = deps.salvarAssinatura || (async function () { return ''; });
  const LISTA_FROTA_ID = deps.LISTA_FROTA_ID || process.env.LISTA_FROTA_ID;
  const cache = { listas: null, ids: {}, cols: {} };

  function norm(t) { return String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase(); }
  function erro(status, msg) { const e = new Error(msg); e.status = status; return e; }
  function txt(v, max) { const t = String(v == null ? '' : v).trim(); return max && t.length > max ? t.slice(0, max - 1) + '…' : t; }

  async function lerTudo(caminho) {
    const todos = [];
    while (caminho) {
      const d = await graphGet(caminho);
      (d.value || []).forEach(function (i) { todos.push(i); });
      const prox = d['@odata.nextLink'];
      caminho = prox ? prox.replace('https://graph.microsoft.com/v1.0', '') : null;
    }
    return todos;
  }
  async function idLista(chave, obrigatoria) {
    if (cache.ids[chave] !== undefined) return cache.ids[chave];
    let id = process.env[ENV_IDS[chave]] || null;
    if (!id) {
      if (!cache.listas) {
        const d = await graphGet('/sites/' + SITE_ID + '/lists?$select=id,displayName&$top=500');
        cache.listas = {};
        (d.value || []).forEach(function (l) { cache.listas[norm(l.displayName)] = l.id; });
      }
      id = cache.listas[norm(NOMES[chave])] || null;
    }
    if (!id && obrigatoria) throw erro(500, 'A lista "' + NOMES[chave] + '" não foi encontrada no SharePoint.');
    cache.ids[chave] = id;
    return id;
  }
  /** valor de um campo: procura pelo nome INTERNO, pelo nome de exibição (mapa da lista) e por prefixo */
  let mapaExib = null; // [{exib: normalizado, interno}]
  function campo(f, nome, prefixo) {
    const n = norm(nome);
    if (mapaExib) {
      let c = mapaExib.find(function (x) { return x.exib === n; });
      if (!c && prefixo) c = mapaExib.find(function (x) { return x.exib.indexOf(n) === 0; });
      if (c && f[c.interno] !== undefined) return f[c.interno];
    }
    const chaves = Object.keys(f);
    let k = chaves.find(function (x) { return norm(x) === n; });
    if (!k && prefixo) k = chaves.find(function (x) { return norm(x).indexOf(n) === 0; });
    return k ? f[k] : undefined;
  }
  function lista(v) { return String(v || '').split(/[,;]/).map(function (s) { return s.trim(); }).filter(Boolean); }
  function simNao(v, padrao) { const t = norm(v); if (!t) return padrao; return !(t === 'nao' || t === 'false' || t === '0'); }

  async function carregarPerfis(diag) {
    const idItens = await idLista('itens', true);
    const itens = await lerTudo('/sites/' + SITE_ID + '/lists/' + idItens + '/items?$expand=fields&$top=999');
    diag = diag || {};
    try {
      const cd = await graphGet('/sites/' + SITE_ID + '/lists/' + idItens + '/columns?$select=name,displayName&$top=500');
      mapaExib = (cd.value || []).map(function (c) { return { exib: norm(c.displayName), interno: c.name }; });
      diag.colunas = (cd.value || []).filter(function (c) { return /^(titulo|ordem|respostas|ativo|perfil|campoextra)/.test(norm(c.displayName)); }).map(function (c) { return c.displayName + ' = ' + c.name; });
    } catch (e) { diag.erroColunas = e.message; }
    diag.totalLinhas = itens.length; diag.comPerfil = 0; diag.semOpcoes = 0;
    diag.camposExemplo = itens.length ? Object.keys(itens[itens.length - 1].fields || {}) : [];
    const grupos = {};
    // Convenção: um título "TESOURA - algo" pertence ao perfil TESOURA mesmo que a coluna Perfil esteja errada/misturada.
    // Vale para qualquer prefixo "PALAVRA - " que apareça em 2 ou mais títulos de itens com perfil.
    const contaPref = {};
    itens.forEach(function (it) {
      const f = it.fields || {};
      if (!txt(campo(f, 'Perfil', true))) return;
      const m = txt(f.Title).match(/^([A-Za-zÀ-ú0-9]+)\s+-\s+/);
      if (m) { const k = m[1].toUpperCase(); contaPref[k] = (contaPref[k] || 0) + 1; }
    });
    itens.forEach(function (it) {
      const f = it.fields || {};
      let perfil = txt(campo(f, 'Perfil', true));
      // tolerância: se o nome do perfil foi colado na coluna EhItemDeParada (e não "Sim/Não"), usa de lá
      if (!perfil) { const ep = txt(campo(f, 'EhItemDeParada', true)); if (ep && !/^(sim|nao|não|true|false|0|1)$/i.test(ep)) perfil = ep; }
      const titulo = txt(f.Title);
      const mp = perfil && titulo.match(/^([A-Za-zÀ-ú0-9]+)\s+-\s+/);
      if (mp && contaPref[mp[1].toUpperCase()] >= 2) perfil = mp[1].toUpperCase();
      if (!perfil || !titulo) return;
      diag.comPerfil++; diag.porPerfil = diag.porPerfil || {}; diag.porPerfil[perfil] = (diag.porPerfil[perfil] || 0) + 1;
      // Itens de perfil ficam com Ativo = Não na lista, para não entrarem no checklist geral (que lê só os ativos).
      // Por isso o Ativo NÃO é considerado aqui: para desligar um item de perfil, apague a linha ou limpe o Perfil.
      const opcoes = [];
      lista(campo(f, 'RespostasBoas', true)).forEach(function (o) { opcoes.push([o, 'ok']); });
      lista(campo(f, 'RespostasAtencao', true) !== undefined ? campo(f, 'RespostasAtencao', true) : campo(f, 'RespostasAtenc', true)).forEach(function (o) { opcoes.push([o, 'at']); });
      lista(campo(f, 'RespostasRuins', true)).forEach(function (o) { opcoes.push([o, 'ru']); });
      lista(campo(f, 'RespostasNao', true)).forEach(function (o) { opcoes.push([o, 'na']); });
      if (!opcoes.length) { diag.semOpcoes++; return; }
      const g = grupos[perfil] = grupos[perfil] || { nome: perfil, itens: [], extraData: null };
      const ordem = parseFloat(String(campo(f, 'Ordem') || '0').replace(',', '.')) || 0;
      g.itens.push({ ordem: ordem, titulo: titulo, opcoes: opcoes });
      if (norm(campo(f, 'CampoExtraTipo')) === 'data' && txt(campo(f, 'CampoExtraRotulo', true)) && !g.extraData) {
        g.extraData = { label: titulo, rotulo: txt(campo(f, 'CampoExtraRotulo', true)) || 'Data', opcionalSe: txt(campo(f, 'CampoExtraOp', true)) || null };
      }
    });
    return Object.keys(grupos).map(function (nome) {
      const g = grupos[nome];
      g.itens.sort(function (a, b) { return a.ordem - b.ordem; });
      return { nome: nome, palavras: nome.split('|').map(function (p) { return p.trim(); }).filter(Boolean),
        itens: g.itens.map(function (i) { return [i.titulo, i.opcoes]; }), extraData: g.extraData };
    });
  }
  // Implementos adicionais (Portal > Implementos adicionais): entram junto do ItemVinculado do equipamento.
  async function juntarExtras(frota) {
    try {
      const id = await idLista('config', false);
      if (!id) return;
      const itens = await lerTudo('/sites/' + SITE_ID + '/lists/' + id + '/items?$expand=fields&$top=999');
      const it = itens.find(function (i) { return txt((i.fields || {}).Title).toUpperCase() === 'IMPLEMENTOS_EXTRAS'; });
      const extras = it ? JSON.parse(it.fields.Valor || '{}') : {};
      const separar = function (v) { return String(v || '').split(/[,;\/]/).map(function (s) { return s.trim(); }).filter(Boolean); };
      const montados = {};
      Object.keys(frota).forEach(function (k) { if (frota[k].tipoItem !== 'implemento') separar(frota[k].itemVinculado).forEach(function (c) { montados[c] = k; }); });
      Object.keys(extras).forEach(function (eq) {
        if (!frota[eq]) return;
        const lista = separar(frota[eq].itemVinculado);
        (extras[eq] || []).forEach(function (c) { if (frota[c] && !montados[c] && lista.indexOf(c) === -1) lista.push(c); });
        frota[eq].itemVinculado = lista.join(', ');
      });
    } catch (e) { console.error('Implementos adicionais:', e.message); }
  }

  async function carregarFrota() {
    const itens = await lerTudo('/sites/' + SITE_ID + '/lists/' + LISTA_FROTA_ID + '/items?$expand=fields&$top=999');
    const out = {};
    itens.forEach(function (it) {
      const f = it.fields || {};
      const nome = txt(f.Title);
      if (!nome) return;
      out[nome] = {
        tipoItem: norm(f.TipoItem) === 'implemento' ? 'implemento' : 'equipamento',
        descricao: txt(f.Descricao), marca: txt(campo(f, 'Marca')), modelo: txt(campo(f, 'Modelo')),
        itemVinculado: txt(f.ItemVinculado)
      };
    });
    await juntarExtras(out);
    return out;
  }

  async function colunasDetalhes() {
    if (cache.cols.detalhes) return cache.cols.detalhes;
    const id = await idLista('detalhes', false);
    if (!id) return null;
    let defs = [];
    try {
      const d = await graphGet('/sites/' + SITE_ID + '/lists/' + id + '/columns?$select=name,displayName,readOnly,text&$top=500');
      defs = (d.value || []).filter(function (c) { return !c.readOnly || c.name === 'Title'; });
    } catch (e) { defs = []; }
    cache.cols.detalhes = { id: id, defs: defs };
    return cache.cols.detalhes;
  }
  function achar(defs, L) {
    const n = norm(L);
    return defs.find(function (x) { return norm(x.name) === n; }) || defs.find(function (x) { return norm(x.displayName) === n; })
      || defs.find(function (x) { return new RegExp('^' + n + '[0-9]+$').test(norm(x.name)); }) || null;
  }

  function auth(handler) {
    return async function (req, res) {
      let sessao;
      try { sessao = exigirOperadorLogado(req); } catch (e) { return res.status(e.status || 401).json({ erro: e.message }); }
      try { await handler(req, res, sessao); }
      catch (err) { console.error(err); res.status(err.status || 500).json({ erro: err.message || 'Erro ao processar.' }); }
    };
  }

  function registrar(app) {
    app.get('/api/checklist/perfis', auth(async function (req, res) {
      let perfis = [];
      const diag = {};
      try { perfis = await carregarPerfis(diag); } catch (e) { diag.erro = e.message; }
      const frota = await carregarFrota();
      res.json({ perfis: perfis, frota: frota, diag: diag });
    }));

    app.post('/api/checklist/detalhes', auth(async function (req, res, sessao) {
      const b = req.body || {};
      const eq = txt(b.equipamento, 60);
      if (!eq) throw erro(400, 'Informe o equipamento.');
      // Checklist de liberação: feito pela manutenção antes de disponibilizar o equipamento (2 assinaturas).
      const liberacao = b.tipo === 'liberacao';
      const motorista = txt(b.motorista, 120);
      if (liberacao && !motorista) throw erro(400, 'Informe o nome do motorista.');
      if (liberacao && (!b.assinatura || !b.assinaturaMotorista)) throw erro(400, 'Faltam as duas assinaturas (mecânico e motorista).');
      const c = await colunasDetalhes();
      if (!c && liberacao) throw erro(500, 'A lista "' + NOMES.detalhes + '" não foi encontrada no SharePoint — o checklist de liberação não foi gravado.');
      if (!c) return res.json({ ok: true, aviso: 'Lista ChecklistDetalhes não existe — detalhes não gravados.' });
      const resp = Array.isArray(b.respostas) ? b.respostas.slice() : [];
      const respImpl = Array.isArray(b.respostasImplemento) ? b.respostasImplemento : [];
      const problema = resp.concat(respImpl).some(function (r) { return r && (r.sev === 'ru' || r.sev === 'at'); });
      const linkAss = await salvarAssinatura(b.assinatura, liberacao ? 'liberacao-mecanico' : 'checklist', eq);
      if (liberacao) {
        const linkMot = await salvarAssinatura(b.assinaturaMotorista, 'liberacao-motorista', eq);
        if (!linkAss || !linkMot) throw erro(500, 'Não foi possível salvar as assinaturas. Tente enviar de novo.');
        // Os links também vão nas respostas: não dependem de coluna nova na lista.
        resp.push({ item: 'Assinatura do mecânico — ' + txt(sessao.nome, 120), valor: linkAss, sev: 'info' });
        resp.push({ item: 'Assinatura do motorista que vai transportar — ' + motorista, valor: linkMot, sev: 'info' });
      }
      // Fotos da saída: vão para a biblioteca de fotos e o link fica nas respostas do registro.
      const fotos = liberacao && Array.isArray(b.fotos) ? b.fotos : [];
      if (fotos.length > 15) throw erro(400, 'Máximo de 15 fotos.');
      if (fotos.length && !deps.salvarFoto) throw erro(500, 'O servidor não está pronto para receber as fotos. Tente de novo em instantes.');
      for (let i = 0; i < fotos.length; i++) {
        const legenda = txt(fotos[i].legenda, 300);
        const url = await deps.salvarFoto(fotos[i].dados, 'saidas', eq, i + 1);
        resp.push({ item: 'Foto ' + (i + 1) + (legenda ? ' — ' + legenda : ''), valor: url, sev: 'info' });
      }
      const perfilTxt = liberacao ? 'LIBERAÇÃO' + (b.perfil && b.perfil !== 'GERAL' ? ' — ' + b.perfil : '') : b.perfil;
      const campos = {
        Title: eq, Data: txt(b.data, 20), Operador: txt(sessao.nome, 120), Perfil: txt(perfilTxt, 120), Assinatura: linkAss, Implemento: txt(b.implemento, 60),
        PerfilImplemento: txt(b.perfilImplemento, 120), Horimetro: txt(b.horimetro, 30), Local: txt(b.local, 200), Observacao: txt(b.observacao, 1000), ObservacaoImplemento: txt(b.observacaoImplemento, 1000),
        Respostas: JSON.stringify(resp), RespostasImplemento: JSON.stringify(respImpl), TemProblema: problema ? 'Sim' : 'Não', LancadoEm: new Date().toISOString()
      };
      const fields = {};
      Object.keys(campos).forEach(function (L) {
        const def = achar(c.defs, L);
        if (!def) return;
        let v = campos[L];
        if (def.text && def.text.allowMultipleLines === false && typeof v === 'string' && v.length > 255) v = v.slice(0, 255);
        fields[def.name] = v;
      });
      await graphPost('/sites/' + SITE_ID + '/lists/' + c.id + '/items', { fields: fields });
      res.json({ ok: true, fotos: fotos.length });
    }));
  }
  return { registrar, carregarPerfis };
}
module.exports = { criar };
