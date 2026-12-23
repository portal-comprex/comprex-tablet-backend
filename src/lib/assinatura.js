/**
 * Salva a assinatura manual do mecânico (PNG em data URL) na biblioteca "FotosInspecao"
 * (a mesma das fotos da inspeção) e devolve o link. Se a biblioteca não existir, devolve ''.
 * Env opcional: DRIVE_FOTOS_INSPECAO_ID.
 */
function criar(deps) {
  const { graphGet, graphPut, SITE_ID } = deps;
  let drive;
  function norm(t) { return String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9]/g, '').toLowerCase(); }
  function seguro(t) { return String(t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-zA-Z0-9_-]+/g, '_').slice(0, 40) || 'item'; }
  async function driveId() {
    if (drive !== undefined) return drive;
    let id = process.env.DRIVE_FOTOS_INSPECAO_ID || null;
    if (!id) {
      try {
        const d = await graphGet('/sites/' + SITE_ID + '/lists?$select=id,displayName&$top=500');
        const l = (d.value || []).find(function (x) { return norm(x.displayName) === 'fotosinspecao'; });
        if (l) { const dr = await graphGet('/sites/' + SITE_ID + '/lists/' + l.id + '/drive?$select=id'); id = dr.id; }
      } catch (e) { console.error('Biblioteca de assinaturas:', e.message); }
    }
    drive = id || null;
    return drive;
  }
  // tipo: 'inspecao' | 'revisao' | 'checklist'; equipamento: código usado no nome da pasta
  async function salvar(dataUrl, tipo, equipamento) {
    try {
      const m = /^data:image\/png;base64,(.+)$/.exec(String(dataUrl || ''));
      if (!m || !graphPut) return '';
      const buf = Buffer.from(m[1], 'base64');
      if (!buf.length || buf.length > 2 * 1024 * 1024) return '';
      const dr = await driveId();
      if (!dr) return '';
      const agora = new Date(), mes = agora.toISOString().slice(0, 7), carimbo = agora.toISOString().replace(/[^0-9]/g, '').slice(0, 14);
      const caminho = mes + '/assinaturas/' + seguro(tipo) + '_' + seguro(equipamento) + '_' + carimbo + '.png';
      const r = await graphPut('/drives/' + dr + '/root:/' + caminho.split('/').map(encodeURIComponent).join('/') + ':/content', buf, 'image/png');
      return r.webUrl || caminho;
    } catch (e) { console.error('Assinatura não enviada:', e.message); return ''; }
  }
  // Foto JPEG (data URL). Falha com erro, para o tablet não perder a foto sem aviso.
  async function salvarFoto(dataUrl, pasta, equipamento, n) {
    const m = /^data:image\/jpeg;base64,(.+)$/.exec(String(dataUrl || ''));
    const buf = m ? Buffer.from(m[1], 'base64') : null;
    if (!buf || !buf.length || buf.length > 4 * 1024 * 1024) { const e = new Error('A foto ' + n + ' é inválida ou grande demais.'); e.status = 400; throw e; }
    const dr = await driveId();
    if (!dr || !graphPut) throw new Error('A biblioteca "FotosInspecao" não foi encontrada — as fotos não podem ser salvas.');
    const agora = new Date(), mes = agora.toISOString().slice(0, 7), carimbo = agora.toISOString().replace(/[^0-9]/g, '').slice(0, 14);
    const caminho = mes + '/' + seguro(pasta) + '/' + seguro(equipamento) + '_' + carimbo + '_' + n + '.jpg';
    const r = await graphPut('/drives/' + dr + '/root:/' + caminho.split('/').map(encodeURIComponent).join('/') + ':/content', buf, 'image/jpeg');
    return r.webUrl || caminho;
  }
  return { salvar, salvarFoto };
}
module.exports = { criar };
