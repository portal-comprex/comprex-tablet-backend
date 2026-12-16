/**
 * Inspeção de implemento TESOURA (plano OD-MAN-014), feita pelo mecânico.
 *
 *   POST /api/inspecao/tesoura   -> grava na lista "InspecoesTesoura" do SharePoint.
 *
 * Os itens de cada tipo de inspeção (diária, 100 h, 125 h, 250 h, 1000 h) ficam no próprio tablet
 * (copiados do plano OD-MAN-014); aqui só se grava o resultado.
 */
const NOME_LISTA = 'InspecoesTesoura';
const TIPOS = ['DIÁRIA (08 H)', '100 H (QUINZENAL)', '125 H (MENSAL)', '250 H (TRIMESTRAL)', '1000 H (SEMESTRAL)'];

function criar(deps) {
  const { graphGet, graphPost, SITE_ID, exigirOperadorLogado } = deps;
  const cache = { id: null, defs: null };

  function norm(t) { return String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase(); }
  function erro(status, msg) { const e = new Error(msg); e.status = status; return e; }
  function txt(v, max) { const t = String(v == null ? '' : v).trim(); return max && t.length > max ? t.slice(0, max - 1) + '…' : t; }

  async function lista() {
    if (cache.id) return cache;
    const ids = process.env.LISTA_INSPECOES_TESOURA_ID;
    let id = ids || null;
    if (!id) {
      const d = await graphGet('/sites/' + SITE_ID + '/lists?$select=id,displayName&$top=500');
      const l = (d.value || []).find(function (x) { return norm(x.displayName) === norm(NOME_LISTA); });
      id = l ? l.id : null;
    }
    if (!id) throw erro(500, 'A lista "' + NOME_LISTA + '" não foi encontrada no SharePoint. Crie a lista (veja as instruções) e tente de novo.');
    const c = await graphGet('/sites/' + SITE_ID + '/lists/' + id + '/columns?$select=name,displayName,readOnly,text&$top=500');
    cache.id = id;
    cache.defs = (c.value || []).filter(function (x) { return !x.readOnly || x.name === 'Title'; });
    return cache;
  }
  function achar(defs, L) {
    const n = norm(L);
    return defs.find(function (x) { return norm(x.name) === n; }) || defs.find(function (x) { return norm(x.displayName) === n; }) || null;
  }

  function registrar(app) {
    app.post('/api/inspecao/tesoura', async function (req, res) {
      let sessao;
      try { sessao = exigirOperadorLogado(req); }
      catch (e) { return res.status(e.status || 401).json({ erro: e.message }); }
      try {
        const b = req.body || {};
        const tesoura = txt(b.tesoura, 60);
        const tipo = txt(b.tipo, 60);
        const resp = Array.isArray(b.respostas) ? b.respostas : [];
        if (!tesoura) throw erro(400, 'Informe a tesoura.');
        if (TIPOS.indexOf(tipo) === -1) throw erro(400, 'Tipo de inspeção inválido.');
        if (!resp.length) throw erro(400, 'Envie as respostas da inspeção.');
        const l = await lista();
        const problema = resp.some(function (r) { return r && (r.sev === 'ru' || r.sev === 'at'); });
        const respLimpa = resp.map(function (r) {
          return { item: txt(r.item, 200), valor: txt(r.valor, 40), sev: txt(r.sev, 4), obs: txt(r.obs, 500) };
        });
        const campos = {
          Title: tesoura, Data: txt(b.data, 20), Mecanico: txt(sessao.nome, 120), Equipamento: txt(b.equipamento, 60),
          Local: txt(b.local, 200), Horimetro: txt(b.horimetro, 30), Tipo: tipo, Modelo: txt(b.modelo, 200),
          TemProblema: problema ? 'Sim' : 'Não', Respostas: JSON.stringify(respLimpa), LancadoEm: new Date().toISOString()
        };
        const fields = {};
        Object.keys(campos).forEach(function (k) {
          const def = achar(l.defs, k);
          if (def) fields[def.name] = campos[k];
        });
        await graphPost('/sites/' + SITE_ID + '/lists/' + l.id + '/items', { fields: fields });
        res.json({ ok: true });
      } catch (err) {
        console.error(err);
        res.status(err.status || 500).json({ erro: err.message || 'Erro ao gravar a inspeção.' });
      }
    });
  }
  return { registrar };
}
module.exports = { criar, TIPOS };
