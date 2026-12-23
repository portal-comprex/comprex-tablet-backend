/**
 * Revisões preventivas por modelo de equipamento e por horas (planos de intervalo de manutenção).
 *
 *   GET  /api/revisao/planos      -> planos lidos da lista "ItensRevisao" (um item por linha: Plano, Revisao, Horas, Ordem, Title...)
 *   POST /api/revisao/preventiva  -> grava o resultado na lista "RevisoesPreventivas".
 *
 * Os itens são editáveis pelo Portal (Cadastros > Revisões preventivas). Cada item pode ter suas próprias respostas
 * (RespostasBoas / Atencao / Ruins / NaoSeAplica, separadas por vírgula).
 */
const NOMES = { itens: 'ItensRevisao', lancamentos: 'RevisoesPreventivas' };
const ENV_IDS = { itens: 'LISTA_ITENS_REVISAO_ID', lancamentos: 'LISTA_REVISOES_PREVENTIVAS_ID' };

function criar(deps) {
  const salvarAssinatura = deps.salvarAssinatura || (async function () { return ''; });
  const { graphGet, graphPost, graphPut, SITE_ID, exigirOperadorLogado } = deps;
  const cache = { listas: null, ids: {}, cols: {} };
  const MAX_FOTOS = 15;
  let driveId;

  // Fotos da revisão vão para a biblioteca "FotosInspecao" (a mesma das assinaturas).
  async function driveFotos() {
    if (driveId) return driveId;
    let id = process.env.DRIVE_FOTOS_INSPECAO_ID || null;
    if (!id) {
      const d = await graphGet('/sites/' + SITE_ID + '/lists?$select=id,displayName&$top=500');
      const l = (d.value || []).find(function (x) { return norm(x.displayName) === 'fotosinspecao'; });
      if (l) id = (await graphGet('/sites/' + SITE_ID + '/lists/' + l.id + '/drive?$select=id')).id;
    }
    driveId = id;
    return id;
  }
  // Sobe todas as fotos ou falha: assim nenhuma foto se perde sem aviso (o tablet mantém o envio).
  async function enviarFotos(fotos, equipamento) {
    if (!fotos.length) return [];
    const drive = await driveFotos();
    if (!drive || !graphPut) throw erro(500, 'A biblioteca "FotosInspecao" não foi encontrada — as fotos não podem ser salvas.');
    const agora = new Date(), mes = agora.toISOString().slice(0, 7), carimbo = agora.toISOString().replace(/[^0-9]/g, '').slice(0, 14);
    const pasta = String(equipamento).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9_-]+/g, '_').slice(0, 40) || 'item';
    const out = [];
    for (let i = 0; i < fotos.length; i++) {
      const m = /^data:image\/jpeg;base64,(.+)$/.exec(String((fotos[i] || {}).dados || ''));
      const buf = m ? Buffer.from(m[1], 'base64') : null;
      if (!buf || !buf.length || buf.length > 4 * 1024 * 1024) throw erro(400, 'A foto ' + (i + 1) + ' é inválida ou grande demais.');
      const caminho = mes + '/revisoes/' + pasta + '/' + carimbo + '_' + (i + 1) + '.jpg';
      const r = await graphPut('/drives/' + drive + '/root:/' + caminho.split('/').map(encodeURIComponent).join('/') + ':/content', buf, 'image/jpeg');
      const legenda = txt(fotos[i].legenda, 300);
      out.push({ item: 'Foto ' + (i + 1) + (legenda ? ' — ' + legenda : ''), valor: r.webUrl || caminho, sev: 'info', obs: '' });
    }
    return out;
  }

  function norm(t) { return String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase(); }
  function erro(status, msg) { const e = new Error(msg); e.status = status; return e; }
  function txt(v, max) { const t = String(v == null ? '' : v).trim(); return max && t.length > max ? t.slice(0, max - 1) + '…' : t; }
  function lista(v) { return String(v || '').split(/[,;]/).map(function (s) { return s.trim(); }).filter(Boolean); }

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
  async function idLista(chave) {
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
    cache.ids[chave] = id;
    return id;
  }
  async function colunas(idL) {
    if (cache.cols[idL]) return cache.cols[idL];
    const c = await graphGet('/sites/' + SITE_ID + '/lists/' + idL + '/columns?$select=name,displayName,readOnly,text&$top=500');
    cache.cols[idL] = (c.value || []).map(function (x) { return { name: x.name, exib: norm(x.displayName), readOnly: x.readOnly, text: x.text }; });
    return cache.cols[idL];
  }
  function achar(defs, L, prefixo) {
    const n = norm(L);
    return defs.find(function (x) { return x.exib === n; }) || defs.find(function (x) { return norm(x.name) === n; }) ||
      (prefixo ? defs.find(function (x) { return x.exib.indexOf(n) === 0; }) : null) || null;
  }
  function valor(f, defs, L) {
    const d = achar(defs, L, true);
    if (d && f[d.name] !== undefined) return f[d.name];
    return f[L];
  }

  async function carregarPlanos() {
    const id = await idLista('itens');
    if (!id) throw erro(500, 'A lista "' + NOMES.itens + '" não foi encontrada no SharePoint.');
    const defs = await colunas(id);
    const itens = await lerTudo('/sites/' + SITE_ID + '/lists/' + id + '/items?$expand=fields&$top=999');
    const planos = {};
    itens.forEach(function (it) {
      const f = it.fields || {};
      const ativo = norm(valor(f, defs, 'Ativo'));
      if (ativo === 'nao' || ativo === 'false' || ativo === '0') return;
      const titulo = txt(f.Title), plano = txt(valor(f, defs, 'Plano')), rev = txt(valor(f, defs, 'Revisao'));
      if (!titulo || !plano || !rev) return;
      const p = planos[plano] = planos[plano] || { nome: plano, palavras: [], revisoes: {} };
      const kw = txt(valor(f, defs, 'Palavras'));
      if (kw && !p.palavras.length) p.palavras = kw.split('|').map(function (s) { return s.trim(); }).filter(Boolean);
      const r = p.revisoes[rev] = p.revisoes[rev] || { rotulo: rev, horas: parseFloat(valor(f, defs, 'Horas')) || 0, nota: '', itens: [] };
      const nota = txt(valor(f, defs, 'Nota'));
      if (nota && !r.nota) r.nota = nota;
      const op = [];
      lista(valor(f, defs, 'RespostasBoas')).forEach(function (o) { op.push([o, 'ok']); });
      lista(valor(f, defs, 'RespostasAtencao')).forEach(function (o) { op.push([o, 'at']); });
      lista(valor(f, defs, 'RespostasRuins')).forEach(function (o) { op.push([o, 'ru']); });
      lista(valor(f, defs, 'RespostasNaoSeAplica')).forEach(function (o) { op.push([o, 'na']); });
      if (!op.length) op.push(['OK', 'ok'], ['NÃO SE APLICA', 'na']);
      r.itens.push({
        ordem: parseFloat(valor(f, defs, 'Ordem')) || 0, titulo: titulo, qtd: txt(valor(f, defs, 'Quantidade')),
        cod: txt(valor(f, defs, 'CodigoOriginal')), codPr: txt(valor(f, defs, 'CodigoParalelo')),
        sap: txt(valor(f, defs, 'CodigoSAPOriginal')), sapPr: txt(valor(f, defs, 'CodigoSAPParalelo')), opcoes: op
      });
    });
    return Object.keys(planos).sort(function (a, b) { return a.localeCompare(b, 'pt-BR'); }).map(function (k) {
      const p = planos[k];
      const revs = Object.keys(p.revisoes).map(function (x) { return p.revisoes[x]; });
      revs.sort(function (a, b) { return a.horas - b.horas || a.rotulo.localeCompare(b.rotulo, 'pt-BR'); });
      revs.forEach(function (r) { r.itens.sort(function (a, b) { return a.ordem - b.ordem; }); });
      return { nome: p.nome, palavras: p.palavras, revisoes: revs };
    });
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
    app.get('/api/revisao/planos', auth(async function (req, res) {
      res.json({ planos: await carregarPlanos() });
    }));

    app.post('/api/revisao/preventiva', auth(async function (req, res, sessao) {
      const b = req.body || {};
      const eq = txt(b.equipamento, 60), plano = txt(b.plano, 120), revisao = txt(b.revisao, 80);
      const resp = Array.isArray(b.respostas) ? b.respostas : [];
      if (!eq) throw erro(400, 'Informe o equipamento.');
      if (!plano || !revisao) throw erro(400, 'Informe o plano e a revisão.');
      if (!resp.length) throw erro(400, 'Envie as respostas da revisão.');
      const id = await idLista('lancamentos');
      if (!id) throw erro(500, 'A lista "' + NOMES.lancamentos + '" não foi encontrada no SharePoint. Crie a lista e tente de novo.');
      const defs = await colunas(id);
      const problema = resp.some(function (r) { return r && (r.sev === 'ru' || r.sev === 'at'); });
      const limpa = resp.map(function (r) { return { item: txt(r.item, 400), valor: txt(r.valor, 40), sev: txt(r.sev, 4), obs: txt(r.obs, 500) }; });
      const fotos = Array.isArray(b.fotos) ? b.fotos : [];
      if (fotos.length > MAX_FOTOS) throw erro(400, 'Máximo de ' + MAX_FOTOS + ' fotos por revisão.');
      const linhasFotos = await enviarFotos(fotos, eq);
      linhasFotos.forEach(function (l) { limpa.push(l); }); // o link não passa pelo corte de 40 caracteres das respostas
      const t = b.tempo;
      if (t && Number(t.trabalhadoMs) >= 0) {
        const dur = function (ms) { const m = Math.round(ms / 60000); return Math.floor(m / 60) + 'h ' + String(m % 60).padStart(2, '0') + 'min'; };
        (Array.isArray(t.pausas) ? t.pausas : []).slice(0, 40).forEach(function (p) { limpa.push({ item: 'Pausa — ' + txt(p.motivo, 60) + (p.detalhe ? ': ' + txt(p.detalhe, 200) : ''), valor: dur(Number(p.ms) || 0), sev: 'info', obs: '' }); });
        limpa.push({ item: 'Tempo trabalhado na revisão', valor: dur(Number(t.trabalhadoMs)), sev: 'info', obs: 'início ' + txt(t.inicio, 30) + ' · fim ' + txt(t.fim, 30) });
      }
      const linkAss = await salvarAssinatura(b.assinatura, 'revisao', eq);
      const campos = {
        Title: eq, Assinatura: linkAss, Data: txt(b.data, 20), Mecanico: txt(sessao.nome, 120), Plano: plano, Revisao: revisao, Horas: Number(b.horas) || 0,
        Horimetro: txt(b.horimetro, 30), Local: txt(b.local, 200), TemProblema: problema ? 'Sim' : 'Não',
        Respostas: JSON.stringify(limpa), LancadoEm: new Date().toISOString()
      };
      const fields = {};
      Object.keys(campos).forEach(function (L) {
        const def = achar(defs, L, false);
        if (!def || (def.readOnly && def.name !== 'Title')) return;
        fields[def.name] = campos[L];
      });
      await graphPost('/sites/' + SITE_ID + '/lists/' + id + '/items', { fields: fields });
      res.json({ ok: true, fotos: linhasFotos.length });
    }));
  }
  return { registrar, carregarPlanos };
}
module.exports = { criar };
