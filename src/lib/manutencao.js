/* Rotas de MANUTENÇÃO do tablet (paradas, intervenções, liberação).
 * Grava nas MESMAS listas do Portal (ManutOcorrencias, ManutPecas, ManutEventos,
 * Frota e Movimentações), então tudo aparece na Visão Geral e na ficha do equipamento.
 *
 * Variáveis de ambiente (todas opcionais — sem elas as listas são achadas pelo nome):
 *   LISTA_MANUT_OCORRENCIAS_ID, LISTA_MANUT_PECAS_ID, LISTA_MANUT_EVENTOS_ID,
 *   LISTA_MOVIMENTACOES_ID, LISTA_MECANICOS_ID
 */
const TZ = 'America/Sao_Paulo';
const NOMES = { ocorrencias: 'ManutOcorrencias', pecas: 'ManutPecas', eventos: 'ManutEventos', mecanicos: 'Mecanicos', apontamentos: 'ManutApontamentos', itens: 'ManutItens', lancamentos: 'ParteDiariaLancamentos', detalhes: 'ChecklistDetalhes' };
const ENV_IDS = { ocorrencias: 'LISTA_MANUT_OCORRENCIAS_ID', pecas: 'LISTA_MANUT_PECAS_ID', eventos: 'LISTA_MANUT_EVENTOS_ID', mecanicos: 'LISTA_MECANICOS_ID', apontamentos: 'LISTA_MANUT_APONTAMENTOS_ID', itens: 'LISTA_MANUT_ITENS_ID', lancamentos: 'LISTA_PARTE_DIARIA_LANC_ID', detalhes: 'LISTA_CHECKLIST_DETALHES_ID' };
const NOMES_MOVIMENTACOES = ['Movimentações', 'Movimentacoes', 'Movimentação', 'Movimentacao'];
const ETAPAS_INICIAIS = ['Diagnóstico', 'Em manutenção', 'Aguardando peça', 'Serviço Téc Especializado'];
const ETAPAS = ['Diagnóstico', 'Em manutenção', 'Aguardando peça', 'Reparo externo', 'Serviço Téc Especializado', 'Montagem/Testes'];
// colunas que o Portal exige em cada lista; as demais são opcionais (ignoradas se não existirem)
const OBRIGATORIAS = {
  ocorrencias: ['Title', 'DataEntrada', 'Etapa', 'Motivo', 'Responsavel', 'PrevisaoRetorno', 'DataSaida', 'Situacao', 'Observacao'],
  pecas: ['Title', 'OcorrenciaId', 'Equipamento', 'Situacao', 'Destino', 'DataEnvio', 'PrevisaoOriginal', 'PrevisaoRetorno', 'RetornoReal', 'Documento', 'Custo'],
  eventos: ['Title', 'OcorrenciaId', 'Equipamento', 'Data', 'Responsavel', 'Realizado'],
  mecanicos: [],
  apontamentos: ['Title', 'OcorrenciaId', 'Mecanico', 'Matricula', 'Terceiro', 'Inicio', 'Fim'],
  itens: [],
  lancamentos: ['Title'],
  detalhes: ['Title']
};

function criar(deps) {
  const { graphGet, graphPost, graphPatch, SITE_ID, exigirOperadorLogado } = deps;
  const LISTA_FROTA_ID = deps.LISTA_FROTA_ID;
  const cache = { listas: null, ids: {}, cols: {}, mov: undefined };

  function norm(t) { return String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase(); }
  function erro(status, msg) { const e = new Error(msg); e.status = status; return e; }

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
  async function listasDoSite() {
    if (!cache.listas) {
      const d = await graphGet('/sites/' + SITE_ID + '/lists?$select=id,displayName&$top=500');
      cache.listas = {};
      (d.value || []).forEach(function (l) { cache.listas[String(l.displayName || '').trim().toLowerCase()] = l.id; });
    }
    return cache.listas;
  }
  async function idLista(chave) {
    if (cache.ids[chave]) return cache.ids[chave];
    let id = process.env[ENV_IDS[chave]] || null;
    if (!id) {
      const l = await listasDoSite();
      id = l[NOMES[chave].toLowerCase()] || null;
    }
    if (!id) throw erro(500, 'A lista "' + NOMES[chave] + '" não foi encontrada no SharePoint.');
    cache.ids[chave] = id;
    return id;
  }
  async function idMovimentacoes() {
    if (cache.mov !== undefined) return cache.mov;
    let id = process.env.LISTA_MOVIMENTACOES_ID || null;
    if (!id) {
      const l = await listasDoSite();
      for (const n of NOMES_MOVIMENTACOES) { if (l[n.toLowerCase()]) { id = l[n.toLowerCase()]; break; } }
    }
    cache.mov = id;
    return id;
  }

  /* nome interno real de cada coluna (o SharePoint às vezes cria "Tipo0" etc.) */
  async function colunas(chave) {
    if (cache.cols[chave]) return cache.cols[chave];
    const id = await idLista(chave);
    let defs = null;
    try {
      const d = await graphGet('/sites/' + SITE_ID + '/lists/' + id + '/columns?$select=name,displayName,readOnly,text,number,dateTime&$top=500');
      defs = (d.value || []).filter(function (c) { return !c.readOnly || c.name === 'Title'; });
    } catch (e) { defs = null; }
    const mapa = {};
    function achar(L) {
      if (defs === null) return { name: L };
      const n = norm(L);
      return defs.find(function (x) { return norm(x.name) === n; }) || defs.find(function (x) { return norm(x.displayName) === n; })
        || defs.find(function (x) { return new RegExp('^' + n + '[0-9]+$').test(norm(x.name)); }) || null;
    }
    const todos = OBRIGATORIAS[chave].concat(chave === 'ocorrencias'
      ? ['DataInicio', 'Prioridade', 'HoraEntrada', 'HoraSaida', 'HorimetroEntrada', 'HorimetroSaida', 'DataParada', 'HoraParada', 'HoraInicio', 'DestinoLiberacao', 'ContratoDestino', 'DataEnvioContrato', 'HoraEnvioContrato']
      : chave === 'lancamentos' ? ['Data', 'Operador', 'Escala', 'NumOrdem', 'DescOrdem', 'NumCliente', 'HorimetroInicial', 'HorimetroFinal', 'HorasProgramadas', 'HorasHorimetro', 'HorasParada', 'Segmentos', 'Paradas', 'Observacoes', 'Inicio', 'Fim', 'LancadoEm']
      : chave === 'itens' ? ['Title', 'OcorrenciaId', 'Equipamento', 'Status', 'DataConclusao']
      : chave === 'detalhes' ? ['Data', 'Operador', 'Perfil', 'Horimetro', 'Local', 'Observacao', 'Respostas', 'TemProblema', 'LancadoEm', 'Assinatura']
      : chave === 'pecas' ? ['TipoPeca'] : chave === 'mecanicos' ? ['Matricula', 'Ativo'] : []);
    todos.forEach(function (L) { const c = achar(L); if (c) mapa[L] = c; });
    cache.cols[chave] = { mapa: mapa, obrig: OBRIGATORIAS[chave] };
    return cache.cols[chave];
  }
  function coagir(def, v) {
    if (v === undefined) return undefined;
    if (def && def.number) { if (v === '' || v === null) return null; return typeof v === 'number' ? v : Number(String(v).replace(',', '.')); }
    if (def && def.dateTime && typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return v + 'T12:00:00Z';
    if (def && def.text && typeof v === 'number') return String(v);
    if (def && def.text && def.text.allowMultipleLines === false && typeof v === 'string' && v.length > 255) return v.slice(0, 255);
    return v;
  }
  async function gravar(chave, campos) {
    const c = await colunas(chave), out = {}, faltam = [];
    Object.keys(campos).forEach(function (L) {
      const def = c.mapa[L];
      if (def) { const v = coagir(def, campos[L]); if (v !== undefined) out[def.name] = v; }
      else if (c.obrig.indexOf(L) !== -1) faltam.push(L);
    });
    if (faltam.length) throw erro(500, 'Falta a coluna "' + faltam.join('", "') + '" na lista ' + NOMES[chave] + '.');
    return out;
  }
  async function ler(chave, item) {
    const c = await colunas(chave), f = item.fields || {}, out = {};
    Object.keys(f).forEach(function (k) { out[k] = f[k]; });
    Object.keys(c.mapa).forEach(function (L) { if (c.mapa[L].name !== L && f[c.mapa[L].name] !== undefined) out[L] = f[c.mapa[L].name]; });
    return out;
  }
  async function criarItem(chave, campos) {
    const id = await idLista(chave);
    return graphPost('/sites/' + SITE_ID + '/lists/' + id + '/items', { fields: await gravar(chave, campos) });
  }
  async function atualizarItem(chave, itemId, campos) {
    const id = await idLista(chave);
    return graphPatch('/sites/' + SITE_ID + '/lists/' + id + '/items/' + itemId + '/fields', await gravar(chave, campos));
  }
  async function itensDe(chave) { return lerTudo('/sites/' + SITE_ID + '/lists/' + await idLista(chave) + '/items?$expand=fields&$top=999'); }

  /* ---------- Frota ---------- */
  const frotaAusentes = [];
  async function acharFrota(codigo) {
    const todos = await lerTudo('/sites/' + SITE_ID + '/lists/' + LISTA_FROTA_ID + '/items?$expand=fields&$top=999');
    const alvo = String(codigo || '').trim().toUpperCase();
    return todos.find(function (i) { return String((i.fields || {}).Title || '').trim().toUpperCase() === alvo; }) || null;
  }
  async function patchFrota(itemId, campos) {
    const c = Object.assign({}, campos);
    frotaAusentes.forEach(function (k) { delete c[k]; });
    for (let i = 0; i < 8; i++) {
      try { return await graphPatch('/sites/' + SITE_ID + '/lists/' + LISTA_FROTA_ID + '/items/' + itemId + '/fields', c); }
      catch (e) {
        const m = /Field '([^']+)' is not recognized/i.exec(String(e && e.message || e));
        if (!m || !(m[1] in c) || m[1] === 'LocalAtual' || m[1] === 'StatusAtual') throw e;
        delete c[m[1]]; if (frotaAusentes.indexOf(m[1]) < 0) frotaAusentes.push(m[1]);
      }
    }
  }
  async function registrarMovimentacao(campos) {
    const id = await idMovimentacoes();
    if (!id) { console.warn('[manutencao] lista de Movimentações não encontrada — movimentação não registrada.'); return; }
    await graphPost('/sites/' + SITE_ID + '/lists/' + id + '/items', { fields: campos });
  }

  /* ---------- datas (Brasil) ---------- */
  function partesSP(iso) {
    const d = iso ? new Date(iso) : new Date();
    const dt = isNaN(d.getTime()) ? new Date() : d;
    const p = {};
    new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' })
      .formatToParts(dt).forEach(function (x) { p[x.type] = x.value; });
    return { d: p.year + '-' + p.month + '-' + p.day, h: p.hour + ':' + p.minute, ms: dt.getTime() };
  }
  function paraIso(d, h) { return d ? d.split('T')[0] + 'T' + (h && /^\d{1,2}:\d{2}/.test(h) ? h.slice(0, 5) : '00:00') + ':00-03:00' : ''; }
  function ymd(v) { return v ? String(v).split('T')[0] : ''; }
  function num(v) { if (v === null || v === undefined || v === '') return null; const n = Number(String(v).replace(',', '.')); return isFinite(n) ? n : null; }
  function txt(v, max) { const t = String(v == null ? '' : v).trim(); return max && t.length > max ? t.slice(0, max - 1) + '…' : t; }

  /* ---------- períodos de atuação do mecânico (ManutApontamentos) ---------- */
  const FIM_EXPEDIENTE = process.env.EXPEDIENTE_FIM || '17:00';
  function fimDoExpediente(iso) {
    const p = partesSP(iso);
    return new Date(p.d + 'T' + FIM_EXPEDIENTE + ':00-03:00').getTime();
  }
  function chaveMec(b) { const m = String(b.mecanicoMatricula || '').replace(/\D/g, '').replace(/^0+/, ''); return m ? 'm' + m : 'n' + norm(b.mecanicoNome); }
  function chaveDeLinha(f) { const m = String(f.Matricula || '').replace(/\D/g, '').replace(/^0+/, ''); return m ? 'm' + m : 'n' + norm(f.Mecanico); }
  async function periodos() {
    const itens = await itensDe('apontamentos');
    const out = [];
    for (const it of itens) { const f = await ler('apontamentos', it); out.push({ id: it.id, f: f, ini: Date.parse(f.Inicio || ''), fim: f.Fim ? Date.parse(f.Fim) : null }); }
    return out;
  }
  /* Esqueceu de pausar? O período aberto fecha sozinho no fim do expediente do dia em que começou. */
  async function varrerEsquecidos(lista) {
    const agora = Date.now();
    for (const p of lista) {
      if (p.fim !== null || !isFinite(p.ini)) continue;
      const limite = Math.max(p.ini, fimDoExpediente(new Date(p.ini).toISOString()));
      if (agora > limite) {
        await atualizarItem('apontamentos', p.id, { Fim: new Date(limite).toISOString() });
        p.fim = limite;
      }
    }
  }
  async function fecharPeriodo(p, quandoMs) {
    const fim = Math.max(p.ini, quandoMs);
    await atualizarItem('apontamentos', p.id, { Fim: new Date(fim).toISOString() });
    p.fim = fim;
  }

  async function ocorrenciaPorId(id) {
    const itens = await itensDe('ocorrencias');
    const it = itens.find(function (i) { return String(i.id) === String(id); });
    if (!it) throw erro(404, 'Parada não encontrada — talvez já tenha sido encerrada.');
    const f = await ler('ocorrencias', it);
    if (String(f.Situacao || 'Aberta') === 'Concluída') throw erro(409, 'Essa parada já foi encerrada.');
    return { id: it.id, f: f };
  }
  async function evento(oc, eq, texto, nome, dataYmd) {
    await criarItem('eventos', { Title: txt(texto, 250), OcorrenciaId: String(oc), Equipamento: eq, Data: dataYmd || partesSP().d, Responsavel: nome, Realizado: true });
  }
  function prioridadeParada(p) { const n = String(p || '').charAt(0); return n === '1' ? 'Crítica' : n === '2' ? 'Alta' : 'Normal'; }
  function quem(b) { return txt(b.mecanicoNome, 120) || 'não informado'; }
  function auth(handler) {
    return async function (req, res) {
      let sessao;
      try { sessao = exigirOperadorLogado(req); } catch (e) { return res.status(e.status || 401).json({ erro: e.message }); }
      try { await handler(req, res, sessao); }
      catch (err) { console.error(err); res.status(err.status || 500).json({ erro: err.message || 'Erro ao processar.' }); }
    };
  }

  function registrar(app) {
    // ---- parte diária (lançamento do dia, feito pelo operador no tablet) ----
    app.post('/api/parte-diaria/lancamento', auth(async function (req, res, sessao) {
      const b = req.body || {};
      const eq = txt(b.equipamento, 60).toUpperCase();
      if (!eq) throw erro(400, 'Informe o equipamento.');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(b.data || ''))) throw erro(400, 'Data inválida.');
      const segs = Array.isArray(b.segmentos) ? b.segmentos : [];
      if (!segs.length) throw erro(400, 'O lançamento não tem nenhum período.');
      const num = function (v) { const n = typeof v === 'number' ? v : parseFloat(String(v == null ? '' : v).replace(/\./g, '').replace(',', '.')); return isFinite(n) ? n : null; };
      const t = b.totais || {};
      await criarItem('lancamentos', {
        Title: eq, Data: b.data, Operador: txt(sessao.nome || b.operador, 120), Escala: txt(b.escala, 60),
        NumOrdem: txt(b.numOrdem, 30), DescOrdem: txt(b.descOrdem, 200), NumCliente: txt(b.numCliente, 60),
        HorimetroInicial: txt(b.horimetroInicial, 30), HorimetroFinal: txt(b.horimetroFinal, 30),
        HorasProgramadas: String(num(t.programadas) === null ? '' : num(t.programadas).toFixed(2).replace('.', ',')),
        HorasHorimetro: String(num(t.horimetro) === null ? '' : num(t.horimetro).toFixed(2).replace('.', ',')),
        HorasParada: String(num(t.paradas) === null ? '' : num(t.paradas).toFixed(2).replace('.', ',')),
        Segmentos: JSON.stringify(segs), Paradas: JSON.stringify(Array.isArray(b.paradas) ? b.paradas : []),
        Observacoes: txt(b.observacoes, 1000), Inicio: txt(b.inicio, 40), Fim: txt(b.fim, 40), LancadoEm: new Date().toISOString()
      });
      res.json({ ok: true });
    }));

    // ---- abrir parada ----
    app.post('/api/manutencao', auth(async function (req, res, sessao) {
      const b = req.body || {};
      const eq = txt(b.equipamento), local = txt(b.local), motivo = txt(b.motivo, 250);
      if (!eq || !local || !motivo) throw erro(400, 'Informe equipamento, local e motivo.');
      const quando = partesSP(b.paradaEm);
      const etapaIni = ETAPAS_INICIAIS.indexOf(String(b.situacao || '')) !== -1 ? String(b.situacao) : 'Diagnóstico';
      if (etapaIni === 'Aguardando peça' && !txt(b.peca)) throw erro(400, 'Informe a peça que está sendo aguardada.');
      if (etapaIni === 'Serviço Téc Especializado' && (!txt(b.servico) || !txt(b.empresa))) throw erro(400, 'Informe o serviço e a empresa/técnico especializado.');
      const frota = await acharFrota(eq);
      if (!frota) throw erro(400, 'Equipamento "' + eq + '" não encontrado na Frota.');
      const abertas = (await itensDe('ocorrencias'));
      for (const it of abertas) {
        const f = await ler('ocorrencias', it);
        if (String(f.Title || '').trim().toUpperCase() === eq.toUpperCase() && String(f.Situacao || 'Aberta') !== 'Concluída') {
          throw erro(409, eq + ' já tem uma parada em aberto. Atualize a existente em "Paradas em aberto".');
        }
      }
      const ff = frota.fields || {};
      const localAntes = ff.LocalAtual || '';
      const jaEstava = String(ff.StatusAtual || '') === 'EM MANUTENÇÃO';
      await patchFrota(frota.id, { LocalAtual: local, StatusAtual: 'EM MANUTENÇÃO', ResponsavelTecnico: quem(b), ObservacaoManutencao: motivo, TipoManutencao: '' });
      if (!jaEstava || localAntes !== local) {
        await registrarMovimentacao({ Equipamento: eq, ItemVinculado: ff.ItemVinculado || '', LocalOrigem: localAntes || '—', LocalDestino: local, Status: 'EM MANUTENÇÃO',
          Data: quando.d + 'T12:00:00', Usuario: sessao.nome || '', Observacao: 'Entrada na manutenção — lançada no tablet', ResponsavelTecnico: quem(b) });
      }
      const horim = num(b.horimetro);
      const criada = await criarItem('ocorrencias', { Title: eq, DataEntrada: quando.d, Etapa: etapaIni, Motivo: motivo, Responsavel: quem(b), PrevisaoRetorno: ymd(b.previsao) || null, Situacao: 'Aberta',
        Observacao: txt(b.observacao), Prioridade: prioridadeParada(b.prioridade), HoraEntrada: quando.h, DataParada: quando.d, HoraParada: quando.h, HorimetroEntrada: horim });
      if (etapaIni === 'Aguardando peça' || etapaIni === 'Serviço Téc Especializado') {
        const nova = criada && criada.id ? criada : null;
        if (nova && etapaIni === 'Aguardando peça') {
          await criarItem('pecas', { Title: txt(b.peca, 250), OcorrenciaId: String(nova.id), Equipamento: eq, Situacao: 'Aguardando', TipoPeca: 'Compra', Destino: '',
            PrevisaoOriginal: ymd(b.previsao) || null, PrevisaoRetorno: ymd(b.previsao) || null, Custo: 0 });
        } else if (nova) {
          await criarItem('pecas', { Title: txt(b.servico, 250), OcorrenciaId: String(nova.id), Equipamento: eq, Situacao: 'Em reparo externo', TipoPeca: 'Conserto/reparo', Destino: txt(b.empresa, 250),
            DataEnvio: quando.d, PrevisaoOriginal: ymd(b.previsao) || null, PrevisaoRetorno: ymd(b.previsao) || null, Custo: 0 });
        }
      }
      res.json({ ok: true });
    }));

    // ---- paradas em aberto ----
    app.get('/api/manutencao/abertas', auth(async function (req, res) {
      const [itens, frotas, pecas] = await Promise.all([itensDe('ocorrencias'), lerTudo('/sites/' + SITE_ID + '/lists/' + LISTA_FROTA_ID + '/items?$expand=fields&$top=999'), itensDe('pecas').catch(function () { return []; })]);
      const desc = {};
      frotas.forEach(function (i) { const f = i.fields || {}; desc[String(f.Title || '').trim().toUpperCase()] = f.Descricao || ''; });
      const pendPorOc = {};
      for (const p of pecas) {
        const f = await ler('pecas', p);
        if (String(f.Situacao || '') === 'Recebida') continue;
        const k = String(f.OcorrenciaId || '');
        if (!pendPorOc[k]) pendPorOc[k] = f.Title || '';
      }
      const probPorOc = {};
      try {
        for (const p of await itensDe('itens')) {
          const f = await ler('itens', p);
          const k = String(f.OcorrenciaId || '');
          if (!k || !String(f.Title || '').trim()) continue;
          (probPorOc[k] = probPorOc[k] || []).push({ texto: String(f.Title).trim(), status: String(f.Status || 'Pendente') });
        }
      } catch (e) { /* lista de itens é opcional */ }
      let ap = [];
      try { ap = await periodos(); await varrerEsquecidos(ap); } catch (e) { ap = []; }
      const atuandoPorOc = {};
      ap.forEach(function (p) { if (p.fim === null) (atuandoPorOc[String(p.f.OcorrenciaId || '')] = atuandoPorOc[String(p.f.OcorrenciaId || '')] || []).push({ mecanico: p.f.Mecanico || '', matricula: p.f.Matricula || '', desde: new Date(p.ini).toISOString() }); });
      const abertas = [], concluidas = [], abertasEq = {};
      for (const it of itens) {
        const f = await ler('ocorrencias', it);
        const eq = String(f.Title || '').trim();
        if (String(f.Situacao || 'Aberta') === 'Concluída') { concluidas.push({ id: it.id, eq: eq, f: f }); continue; }
        abertasEq[eq.toUpperCase()] = true;
        abertas.push({ id: it.id, equipamento: eq, descricao: desc[eq.toUpperCase()] || '', motivo: f.Motivo || '', mecanico: f.Responsavel || '',
          etapa: f.Etapa || 'Diagnóstico', atuando: atuandoPorOc[String(it.id)] || [], problemas: probPorOc[String(it.id)] || [], observacao: String(f.Observacao || '').replace(/\[PENDÊNCIA\]/g, 'Pendência:'), dataEnvio: ymd(f.DataEnvioContrato), dataEntrada: ymd(f.DataEntrada), dataParada: ymd(f.DataParada), peca: pendPorOc[String(it.id)] || '', previsao: ymd(f.PrevisaoRetorno), paradaEm: paraIso(ymd(f.DataParada) || ymd(f.DataEntrada), f.HoraParada || f.HoraEntrada) });
      }
      abertas.sort(function (a, b) { return String(a.paradaEm).localeCompare(String(b.paradaEm)); });
      // Disponíveis: liberados que continuam na manutenção (última ficha do equipamento, sem envio ao contrato)
      const ultima = {};
      concluidas.forEach(function (c) {
        const k = c.eq.toUpperCase(), quando = ymd(c.f.DataSaida) + 'T' + String(c.f.HoraSaida || '00:00').slice(0, 5);
        if (!ultima[k] || quando > ultima[k].quando) ultima[k] = { c: c, quando: quando };
      });
      const disponiveis = [];
      Object.keys(ultima).forEach(function (k) {
        const c = ultima[k].c;
        if (abertasEq[k]) return;
        if (String(c.f.DestinoLiberacao || '') !== 'Disponível na manutenção' || ymd(c.f.DataEnvioContrato)) return;
        const obs = String(c.f.Observacao || '');
        const comPend = /\[PENDÊNCIA\]/.test(obs);
        disponiveis.push({ id: c.id, equipamento: c.eq, descricao: desc[k] || '', liberadoEm: paraIso(ymd(c.f.DataSaida), c.f.HoraSaida), comPendencia: comPend });
      });
      disponiveis.sort(function (a, b) { return String(b.liberadoEm).localeCompare(String(a.liberadoEm)); });
      res.json({ abertas: abertas, disponiveis: disponiveis });
    }));

    // ---- atualizar situação (etapa) ----
    app.post('/api/manutencao/etapa', auth(async function (req, res) {
      const b = req.body || {};
      const etapa = String(b.etapa || '');
      if (ETAPAS.indexOf(etapa) === -1) throw erro(400, 'Situação inválida.');
      const oc = await ocorrenciaPorId(b.ocorrenciaId);
      const eq = String(oc.f.Title || b.equipamento || '').trim();
      const hoje = partesSP(b.quando);
      const campos = { Etapa: etapa };
      if (etapa === 'Aguardando peça' && ymd(b.previsao)) campos.PrevisaoRetorno = ymd(b.previsao);
      await atualizarItem('ocorrencias', oc.id, campos);
      if (etapa === 'Aguardando peça' && txt(b.peca)) {
        await criarItem('pecas', { Title: txt(b.peca, 250), OcorrenciaId: String(oc.id), Equipamento: eq, Situacao: 'Aguardando', TipoPeca: 'Compra', Destino: '',
          PrevisaoOriginal: ymd(b.previsao) || null, PrevisaoRetorno: ymd(b.previsao) || null, Custo: 0 });
      }
      await evento(oc.id, eq, 'Situação alterada para "' + etapa + '"' + (etapa === 'Aguardando peça' && txt(b.peca) ? ' — peça: ' + txt(b.peca) : '') + ' — por ' + quem(b), quem(b), hoje.d);
      res.json({ ok: true });
    }));

    // ---- intervenção concluída (equipamento continua parado) ----
    app.post('/api/manutencao/intervencao', auth(async function (req, res) {
      const b = req.body || {};
      if (!txt(b.servico)) throw erro(400, 'Descreva o serviço executado.');
      const oc = await ocorrenciaPorId(b.ocorrenciaId);
      const eq = String(oc.f.Title || b.equipamento || '').trim();
      const fim = partesSP(b.fimEm);
      await evento(oc.id, eq, 'Intervenção concluída' + (b.terceiro ? ' (prestador: ' : ' (') + quem(b) + ') — ' + txt(b.servico), quem(b), fim.d);
      res.json({ ok: true });
    }));

    // ---- novo problema encontrado ----
    app.post('/api/manutencao/novo-problema', auth(async function (req, res) {
      const b = req.body || {};
      const motivo = txt(b.motivo, 250);
      if (!motivo) throw erro(400, 'Informe o motivo do novo problema.');
      const oc = await ocorrenciaPorId(b.ocorrenciaId);
      const eq = String(oc.f.Title || b.equipamento || '').trim();
      const q = partesSP(b.quando);
      const anterior = oc.f.Motivo || '';
      const nota = '[Novo problema ' + q.d.split('-').reverse().join('/') + '] ' + motivo + ' (responsável: ' + quem(b) + ')';
      await atualizarItem('ocorrencias', oc.id, { Etapa: 'Em manutenção', Motivo: motivo, Responsavel: quem(b), Observacao: [oc.f.Observacao || '', nota].filter(Boolean).join('\n') });
      const frota = await acharFrota(eq);
      if (frota) await patchFrota(frota.id, { ResponsavelTecnico: quem(b), ObservacaoManutencao: motivo });
      await evento(oc.id, eq, 'Novo problema encontrado: ' + motivo + ' — responsável: ' + quem(b) + (anterior ? ' (problema anterior: ' + anterior + ')' : ''), quem(b), q.d);
      res.json({ ok: true });
    }));

    // ---- mecânico começa a atuar no equipamento (fecha sozinho a atuação dele em outro) ----
    app.post('/api/manutencao/atuacao/iniciar', auth(async function (req, res) {
      const b = req.body || {};
      if (!txt(b.mecanicoNome)) throw erro(400, 'Informe o mecânico.');
      const oc = await ocorrenciaPorId(b.ocorrenciaId);
      const eq = String(oc.f.Title || b.equipamento || '').trim();
      const quando = partesSP(b.quando).ms;
      const lista = await periodos();
      await varrerEsquecidos(lista);
      const k = chaveMec(b);
      let jaAtuando = false;
      for (const p of lista) {
        if (p.fim !== null || chaveDeLinha(p.f) !== k) continue;
        if (String(p.f.OcorrenciaId || '') === String(oc.id)) { jaAtuando = true; continue; }
        await fecharPeriodo(p, quando); // pausa automática no outro equipamento
      }
      if (!jaAtuando) {
        await criarItem('apontamentos', { Title: eq, OcorrenciaId: String(oc.id), Mecanico: quem(b), Matricula: txt(b.mecanicoMatricula), Terceiro: b.terceiro ? 'Sim' : 'Não', Inicio: new Date(quando).toISOString(), Fim: '' });
      }
      res.json({ ok: true });
    }));

    // ---- mecânico pausa a atuação (o equipamento continua parado) ----
    app.post('/api/manutencao/atuacao/pausar', auth(async function (req, res) {
      const b = req.body || {};
      const quando = partesSP(b.quando).ms;
      const lista = await periodos();
      await varrerEsquecidos(lista);
      const k = chaveMec(b);
      for (const p of lista) {
        if (p.fim === null && chaveDeLinha(p.f) === k && String(p.f.OcorrenciaId || '') === String(b.ocorrenciaId)) await fecharPeriodo(p, quando);
      }
      res.json({ ok: true });
    }));

    // ---- liberar equipamento (encerra a parada) ----
    app.post('/api/manutencao/concluir', auth(async function (req, res, sessao) {
      const b = req.body || {};
      if (!txt(b.servico)) throw erro(400, 'Descreva o serviço executado.');
      const comPend = !!b.comPendencia;
      if (comPend && !txt(b.pendencia)) throw erro(400, 'Descreva a pendência.');
      const oc = await ocorrenciaPorId(b.ocorrenciaId);
      const eq = String(oc.f.Title || b.equipamento || '').trim();
      const lib = partesSP(b.liberadoEm);
      if (lib.d + 'T' + lib.h < ymd(oc.f.DataEntrada) + 'T' + (String(oc.f.HoraEntrada || '00:00').slice(0, 5))) throw erro(400, 'A liberação não pode ser antes da chegada na manutenção.');
      const horimS = num(b.horimetro), horimE = num(oc.f.HorimetroEntrada);
      if (horimS !== null && horimE !== null && horimS < horimE) throw erro(400, 'O horímetro na liberação não pode ser menor que o da entrada (' + horimE + ').');
      const frota = await acharFrota(eq);
      if (frota) {
        const ff = frota.fields || {};
        const local = ff.LocalAtual || '';
        await patchFrota(frota.id, { StatusAtual: 'DISPONÍVEL', TipoManutencao: '', ResponsavelTecnico: '', ObservacaoManutencao: '', PrevisaoReparo: null });
        await registrarMovimentacao({ Equipamento: eq, ItemVinculado: ff.ItemVinculado || '', LocalOrigem: local || '—', LocalDestino: local || '—', Status: 'DISPONÍVEL',
          Data: lib.d + 'T12:00:00', Usuario: sessao.nome || '', Observacao: 'Manutenção concluída — lançada no tablet · disponível na manutenção' + (comPend ? ' · liberado COM pendência: ' + txt(b.pendencia) : ' · liberado sem pendência'),
          ResponsavelTecnico: oc.f.Responsavel || '' });
      }
      try {
        const abertos = (await periodos()).filter(function (p) { return p.fim === null && String(p.f.OcorrenciaId || '') === String(oc.id); });
        for (const p of abertos) await fecharPeriodo(p, lib.ms);
      } catch (e) { console.warn('[manutencao] não foi possível fechar os períodos de atuação:', e.message); }
      await atualizarItem('ocorrencias', oc.id, { Situacao: 'Concluída', DataSaida: lib.d, HoraSaida: lib.h, HorimetroSaida: horimS, DestinoLiberacao: 'Disponível na manutenção', ContratoDestino: '',
        Observacao: [oc.f.Observacao || '', 'Conclusão: ' + txt(b.servico), comPend ? '[PENDÊNCIA] ' + txt(b.pendencia).replace(/\n+/g, ' ') : ''].filter(Boolean).join('\n') });
      await evento(oc.id, eq, 'Equipamento liberado ' + (comPend ? 'COM pendência' : 'sem pendência') + ' — por ' + quem(b) + ' — ' + txt(b.servico), quem(b), lib.d);
      res.json({ ok: true });
    }));
  }

  /* lista de mecânicos ativos para o tablet (vem em /api/dados-iniciais) */
  async function carregarMecanicos() {
    try {
      const itens = await itensDe('mecanicos');
      const out = [];
      for (const it of itens) {
        const f = await ler('mecanicos', it);
        const ativo = String(f.Ativo === undefined || f.Ativo === null ? 'Sim' : f.Ativo).trim().toLowerCase();
        if (ativo === 'não' || ativo === 'nao' || ativo === 'false') continue;
        const nome = String(f.Title || '').replace(/\s+/g, ' ').trim();
        if (nome) out.push({ nome: nome, matricula: String(f.Matricula || '').replace(/\D/g, '').replace(/^0+/, '') });
      }
      return out;
    } catch (e) { return []; }
  }

  /* ---------- desmobilização: checklist na saída do contrato, que entra em Parada ----------
   * Cada passo confere o que já foi gravado (marca "ref."), então reenviar não duplica a parada. */
  function registrarDesmobilizacao(app, arquivos) {
    // ---- atividade do mecânico (corretiva): tarefas, pausas e tempos, enviada ao finalizar ----
    app.post('/api/atividade', auth(async function (req, res, sessao) {
      const b = req.body || {};
      const eq = txt(b.equipamento, 60), titulo = txt(b.titulo, 40), horIni = txt(b.horimetroInicial, 30), horFim = txt(b.horimetroFinal, 30);
      const tipoMan = txt(b.tipoManutencao, 40), area = txt(b.area, 40), prio = txt(b.prioridade, 30);
      if (!eq || !titulo) throw erro(400, 'Informe o equipamento e o título.');
      if (!horIni || !horFim) throw erro(400, 'Informe o horímetro.');
      const limpaSegs = function (l) { return (Array.isArray(l) ? l : []).filter(function (s) { return Number(s.i) > 0 && Number(s.f) >= Number(s.i); }).map(function (s) { return { i: Number(s.i), f: Number(s.f) }; }); };
      const tarefas = (Array.isArray(b.tarefas) ? b.tarefas : []).slice(0, 60).map(function (t) { return { d: txt(t.descricao, 250), problema: !!t.problema, feito: !!t.feito, segs: limpaSegs(t.segs) }; }).filter(function (t) { return t.d; });
      if (!tarefas.length) throw erro(400, 'A atividade não tem nenhuma tarefa.');
      const fotos = Array.isArray(b.fotos) ? b.fotos : [];
      if (fotos.length > 15) throw erro(400, 'Máximo de 15 fotos.');
      const ref = '[ref. ' + (txt(b.idCliente, 40).replace(/[^a-zA-Z0-9]/g, '') || Date.now()) + ']';
      await colunas('detalhes');
      for (const it of await itensDe('detalhes')) {
        const f = await ler('detalhes', it);
        if (String(f.Observacao || '').indexOf(ref) !== -1) return res.json({ ok: true, repetido: true });
      }
      const soma = function (segs) { return segs.reduce(function (t, s) { return t + (s.f - s.i); }, 0); };
      const dur = function (ms) { const m = Math.round(ms / 60000); return Math.floor(m / 60) + 'h ' + String(m % 60).padStart(2, '0') + 'min'; };
      const hora = function (ms) { return partesSP(new Date(ms).toISOString()).h; };
      const total = tarefas.reduce(function (t, x) { return t + soma(x.segs); }, 0);
      const linksFotos = [];
      for (let i = 0; i < fotos.length; i++) linksFotos.push({ legenda: txt(fotos[i].legenda, 300), url: await arquivos.salvarFoto(fotos[i].dados, 'atividades', eq, i + 1) });
      const quem = txt(sessao.nome, 120), fim = partesSP(b.fim);

      // equipamento em Parada: os períodos entram no tempo do mecânico e as tarefas viram itens de serviço
      let oc = null;
      for (const it of await itensDe('ocorrencias')) {
        const f = await ler('ocorrencias', it);
        if (String(f.Title || '').trim().toUpperCase() === eq.toUpperCase() && String(f.Situacao || 'Aberta') !== 'Concluída') { oc = { id: it.id, f: f }; break; }
      }
      if (oc) {
        if (prio) { try { await atualizarItem('ocorrencias', oc.id, { Prioridade: prioridadeParada(prio) }); } catch (e) { console.warn('[atividade] prioridade não gravada:', e.message); } }
        try {
          const jaPeriodos = (await periodos()).map(function (p) { return String(p.f.OcorrenciaId) + '|' + p.ini; });
          for (const t of tarefas) for (const s of t.segs) {
            if (jaPeriodos.indexOf(String(oc.id) + '|' + s.i) !== -1) continue;
            await criarItem('apontamentos', { Title: eq, OcorrenciaId: String(oc.id), Mecanico: quem, Matricula: '', Terceiro: 'Não', Inicio: new Date(s.i).toISOString(), Fim: new Date(s.f).toISOString() });
          }
        } catch (e) { console.warn('[atividade] tempos não gravados em ManutApontamentos:', e.message); }
        try {
          const existentes = [];
          for (const it of await itensDe('itens')) { const f = await ler('itens', it); if (String(f.OcorrenciaId || '') === String(oc.id)) existentes.push({ id: it.id, titulo: String(f.Title || '') }); }
          for (const t of tarefas) {
            const ja = existentes.find(function (x) { return x.titulo === t.d; });
            if (ja) { if (t.feito) await atualizarItem('itens', ja.id, { Status: 'Feito' }); }
            else if (t.segs.length) await criarItem('itens', { Title: t.d, OcorrenciaId: String(oc.id), Equipamento: eq, Status: t.feito ? 'Feito' : 'Pendente' });
          }
        } catch (e) { console.warn('[atividade] itens de serviço não gravados:', e.message); }
      }

      const respostas = tarefas.map(function (t) {
        return { item: t.d + (t.problema ? ' (apontado na desmobilização/parada)' : ''), valor: t.segs.length ? dur(soma(t.segs)) : 'não iniciado', sev: t.feito ? 'ok' : 'at',
          obs: t.segs.map(function (s) { return hora(s.i) + '–' + hora(s.f); }).join(', ') + (t.feito ? '' : ' · não resolvido') };
      });
      (Array.isArray(b.pausas) ? b.pausas : []).slice(0, 60).forEach(function (p) {
        const i = Number(p.i), f = Number(p.f);
        if (!(i > 0 && f >= i)) return;
        respostas.push({ item: 'Pausa — ' + txt(p.motivo, 60) + (p.detalhe ? ': ' + txt(p.detalhe, 200) : ''), valor: dur(f - i), sev: 'info', obs: hora(i) + '–' + hora(f) });
      });
      if (tipoMan) respostas.push({ item: 'Tipo de manutenção', valor: tipoMan, sev: 'info', obs: '' });
      if (area) respostas.push({ item: 'Área', valor: area, sev: 'info', obs: '' });
      if (prio) respostas.push({ item: 'Prioridade', valor: prio, sev: 'info', obs: '' });
      respostas.push({ item: 'Tempo trabalhado total', valor: dur(total), sev: 'info', obs: '' });
      respostas.push({ item: 'Horímetro inicial / final', valor: horIni + ' / ' + horFim, sev: 'info', obs: '' });
      linksFotos.forEach(function (l, i) { respostas.push({ item: 'Foto ' + (i + 1) + (l.legenda ? ' — ' + l.legenda : ''), valor: l.url, sev: 'info', obs: '' }); });
      const obs = [titulo, [tipoMan, area, prio ? 'Prioridade ' + prio : ''].filter(Boolean).join(' · '), (b.parado ? 'Equipamento parado' : 'Equipamento em operação') + ' · início ' + partesSP(b.inicio).h + ' de ' + partesSP(b.inicio).d.split('-').reverse().join('/') + ' · fim ' + fim.h + ' · trabalhado ' + dur(total), txt(b.observacao, 600), ref].filter(Boolean).join('\n');
      await criarItem('detalhes', { Title: eq, Data: fim.d, Operador: quem, Perfil: 'ATIVIDADE — ' + (tipoMan || 'Corretiva').toUpperCase(), Horimetro: horFim, Local: txt(b.local, 200), Observacao: obs,
        Respostas: JSON.stringify(respostas), TemProblema: tarefas.some(function (t) { return !t.feito; }) ? 'Sim' : 'Não', LancadoEm: new Date().toISOString() });
      if (oc) { try { await evento(oc.id, eq, 'Atividade "' + titulo + '" — ' + dur(total) + ' — por ' + quem, quem, fim.d); } catch (e) { console.warn('[atividade] evento não gravado:', e.message); } }
      res.json({ ok: true, fotos: linksFotos.length });
    }));

    app.post('/api/desmobilizacao', auth(async function (req, res, sessao) {
      const b = req.body || {};
      const eq = txt(b.equipamento, 60), local = txt(b.local, 200), responsavel = txt(b.responsavel, 120), motorista = txt(b.motorista, 120);
      const comProblema = !!b.comProblema;
      const problemas = (Array.isArray(b.problemas) ? b.problemas : []).map(function (p) { return { categoria: txt(p.categoria, 60), descricao: txt(p.descricao, 200) }; })
        .filter(function (p) { return p.categoria && p.descricao; }).slice(0, 20);
      const motivoSem = txt(b.motivoSemProblema, 200);
      const fotos = Array.isArray(b.fotos) ? b.fotos : [];
      if (!eq || !local) throw erro(400, 'Informe o equipamento e o local de destino.');
      if (comProblema && !problemas.length) throw erro(400, 'Descreva pelo menos um problema.');
      if (!comProblema && !motivoSem) throw erro(400, 'Informe o motivo da desmobilização.');
      if (!responsavel || !motorista) throw erro(400, 'Informe o responsável pela desmobilização e o motorista.');
      if (!b.assinaturaResponsavel || !b.assinaturaMotorista) throw erro(400, 'Faltam as duas assinaturas (responsável e motorista).');
      if (fotos.length > 15) throw erro(400, 'Máximo de 15 fotos.');
      const ref = '[ref. ' + (txt(b.idCliente, 40).replace(/[^a-zA-Z0-9]/g, '') || Date.now()) + ']';
      const frota = await acharFrota(eq);
      if (!frota) throw erro(400, 'Equipamento "' + eq + '" não encontrado na Frota.');
      const ff = frota.fields || {};
      const origem = txt(b.origem, 200) || ff.LocalAtual || '—';
      await colunas('detalhes'); // falha aqui, antes de gravar qualquer coisa, se a lista não existir

      // já registrado por completo num envio anterior?
      for (const it of await itensDe('detalhes')) {
        const f = await ler('detalhes', it);
        if (String(f.Observacao || '').indexOf(ref) !== -1) return res.json({ ok: true, repetido: true });
      }

      const linkResp = await arquivos.salvar(b.assinaturaResponsavel, 'desmobilizacao-responsavel', eq);
      const linkMot = await arquivos.salvar(b.assinaturaMotorista, 'desmobilizacao-motorista', eq);
      if (!linkResp || !linkMot) throw erro(500, 'Não foi possível salvar as assinaturas. Tente enviar de novo.');
      const linksFotos = [];
      for (let i = 0; i < fotos.length; i++) {
        linksFotos.push({ legenda: txt(fotos[i].legenda, 300), url: await arquivos.salvarFoto(fotos[i].dados, 'desmobilizacao', eq, i + 1) });
      }

      const quando = partesSP(b.quando);
      const resumo = comProblema ? problemas.map(function (p) { return p.categoria + ': ' + p.descricao; }).join('; ') : motivoSem;
      const motivo = txt('DESMOBILIZAÇÃO ' + (comProblema ? 'COM PROBLEMA — ' : 'SEM PROBLEMA — ') + resumo, 250);
      const bloco = ['Desmobilização de ' + origem + ' em ' + quando.d.split('-').reverse().join('/') + ' — ' + (comProblema ? resumo : 'sem problema: ' + motivoSem),
        'Responsável: ' + responsavel + ' · Motorista: ' + motorista, txt(b.observacao, 600), ref].filter(Boolean).join('\n');

      let oc = null;
      for (const it of await itensDe('ocorrencias')) {
        const f = await ler('ocorrencias', it);
        if (String(f.Title || '').trim().toUpperCase() === eq.toUpperCase() && String(f.Situacao || 'Aberta') !== 'Concluída') { oc = { id: it.id, f: f }; break; }
      }
      const jaTinhaParada = !!oc && String(oc.f.Observacao || '').indexOf(ref) === -1;
      const nova = !oc;
      if (nova) {
        const criada = await criarItem('ocorrencias', { Title: eq, DataEntrada: quando.d, Etapa: 'Diagnóstico', Motivo: motivo, Responsavel: 'A definir', PrevisaoRetorno: null, Situacao: 'Aberta',
          Observacao: bloco, Prioridade: 'Normal', HoraEntrada: quando.h, DataParada: quando.d, HoraParada: quando.h, HorimetroEntrada: num(b.horimetro) });
        oc = { id: criada.id, f: {} };
      } else if (jaTinhaParada) {
        await atualizarItem('ocorrencias', oc.id, { Observacao: [oc.f.Observacao || '', bloco].filter(Boolean).join('\n') });
      }

      // cada problema vira um item de serviço da ficha (lista ManutItens é opcional)
      if (comProblema) {
        try {
          const existentes = [];
          for (const it of await itensDe('itens')) { const f = await ler('itens', it); if (String(f.OcorrenciaId || '') === String(oc.id)) existentes.push(String(f.Title || '')); }
          for (const p of problemas) {
            const texto = txt(p.categoria + ': ' + p.descricao, 250);
            if (existentes.indexOf(texto) === -1) await criarItem('itens', { Title: texto, OcorrenciaId: String(oc.id), Equipamento: eq, Status: 'Pendente' });
          }
        } catch (e) { console.warn('[desmobilizacao] itens de serviço não gravados:', e.message); }
      }

      const localAntes = ff.LocalAtual || '';
      const jaEstava = String(ff.StatusAtual || '') === 'EM MANUTENÇÃO';
      const campos = { LocalAtual: local, StatusAtual: 'EM MANUTENÇÃO' };
      if (nova) Object.assign(campos, { ResponsavelTecnico: '', ObservacaoManutencao: motivo, TipoManutencao: '' });
      await patchFrota(frota.id, campos);
      if (!jaEstava || localAntes !== local) {
        await registrarMovimentacao({ Equipamento: eq, ItemVinculado: ff.ItemVinculado || '', LocalOrigem: origem, LocalDestino: local, Status: 'EM MANUTENÇÃO',
          Data: quando.d + 'T12:00:00', Usuario: sessao.nome || '', Observacao: 'Desmobilização — lançada no tablet', ResponsavelTecnico: '' });
      }

      const respostas = comProblema
        ? problemas.map(function (p) { return { item: p.categoria, valor: 'PROBLEMA', sev: 'ru', obs: p.descricao }; })
        : [{ item: 'Desmobilização sem problema', valor: motivoSem, sev: 'ok', obs: '' }];
      linksFotos.forEach(function (l, i) { respostas.push({ item: 'Foto ' + (i + 1) + (l.legenda ? ' — ' + l.legenda : ''), valor: l.url, sev: 'info' }); });
      respostas.push({ item: 'Assinatura do responsável — ' + responsavel, valor: linkResp, sev: 'info' });
      respostas.push({ item: 'Assinatura do motorista — ' + motorista, valor: linkMot, sev: 'info' });
      await criarItem('detalhes', { Title: eq, Data: quando.d, Operador: txt(sessao.nome, 120), Perfil: 'DESMOBILIZAÇÃO', Horimetro: txt(b.horimetro, 30), Local: origem + ' → ' + local,
        Observacao: bloco, Respostas: JSON.stringify(respostas), TemProblema: comProblema ? 'Sim' : 'Não', LancadoEm: new Date().toISOString(), Assinatura: linkResp });
      try { await evento(oc.id, eq, 'Desmobilização de ' + origem + ': ' + resumo, responsavel, quando.d); }
      catch (e) { console.warn('[desmobilizacao] evento não gravado:', e.message); }
      res.json({ ok: true, fotos: linksFotos.length, jaTinhaParada: jaTinhaParada });
    }));
  }

  return { registrar, registrarDesmobilizacao, carregarMecanicos, _partesSP: partesSP };
}

module.exports = { criar };
