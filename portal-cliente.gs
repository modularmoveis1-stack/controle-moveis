/**
 * PORTAL DO CLIENTE · Modular Móveis
 * Projeto Apps Script SEPARADO do controle (o controle segue intacto).
 * Busca os dados pela mesma API que o controle já usa e devolve
 * apenas os projetos do Código SIS digitado pelo cliente.
 *
 * Como publicar (na conta modularmoveis.1@gmail.com):
 * 1. script.google.com > Novo projeto > cole este código > salve com o nome "Portal Cliente".
 * 2. Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu. Quem pode acessar: Qualquer pessoa.
 * 3. Autorize e copie a URL que termina em /exec.
 */
const CONTROLE_API = 'https://script.google.com/macros/s/AKfycbyH4NnVboFSohxMvgeW2fnbTs9S_L_7aawG_rnnpUotEBqvbaBOmBixVgTX8sg_zk-JVg/exec';
const SHEET_ID = '1TIEjkrS8SEg4ghlwdb_lsWdoKjCPDCsN-VEhlXu9Ofg';
const TZ = 'America/Fortaleza';

function doGet(e) {
  const cod = String((e && e.parameter && e.parameter.codigo) || '').trim().toUpperCase().replace(/\s+/g, '');
  let out;
  try {
    out = /^[A-Z0-9-]{1,20}$/.test(cod) ? buscarCliente(cod) : { error: 'Código inválido.' };
  } catch (err) {
    out = { error: 'Consulta indisponível no momento. Tente novamente em instantes.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function chamarControle(action) {
  const url = CONTROLE_API + '?action=' + action + '&sheetId=' + encodeURIComponent(SHEET_ID);
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  const j = JSON.parse(r.getContentText());
  if (j.error) throw new Error(j.error);
  return (j.data || []).filter(function (x) { return x; });
}

function normCod(c) {
  c = String(c == null ? '' : c).trim().toUpperCase().replace(/\s+/g, '');
  return /^\d+$/.test(c) ? String(parseInt(c, 10)) : c;
}

function norm(t) {
  return String(t || '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
}

function iso(v) {
  if (!v) return null;
  const s = String(v);
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (m) return m[1];
  const d = new Date(s.replace(/\s*\(.*\)\s*$/, ''));
  if (isNaN(d.getTime()) || d.getFullYear() < 2000) return null;
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

function buscarCliente(cod) {
  const projetos = chamarControle('list');
  let pcp = [];
  try { pcp = chamarControle('pcpList'); } catch (_) { pcp = []; }

  let nome = '';
  const contratos = {};
  projetos.forEach(function (p) {
    if (!p.codigo_sis || normCod(p.codigo_sis) !== normCod(cod)) return;
    let c = {};
    try { c = p.conf_checklist ? JSON.parse(p.conf_checklist) : {}; } catch (_) { c = {}; }
    nome = nome || (String(p.cliente || '').replace(/^[\d\s.\/\-\u2013]+/, '').trim() || String(p.cliente || '').trim());
    const fab = pcp.filter(function (x) {
      return (x.proj_id && String(x.proj_id) === String(p.id)) || (norm(x.cliente) === norm(p.cliente) && norm(x.ambiente) === norm(p.ambiente));
    })[0] || {};
    const exec = c.exec || {};
    const montado = iso(p.montado_em) || iso(p.montagem_entregue);
    const pend = c.pendencia_final || {};
    const fech = iso(p.fechamento);
    const chave = 'F' + (fech || '');
    if (!contratos[chave]) contratos[chave] = { fechamento: fech, ambientes: [] };
    contratos[chave].ambientes.push({
      ambiente: String(p.ambiente || ''),
      fechamento: fech,
      conferencia: iso(p.medicao_real),
      prazo_dias: Number(p.prazo_dias) || 55,
      previsao: iso(p.prazo),
      executivo: (exec.enviado && exec.enviado.data) || iso(p.enviado_ajustado),
      fab_inicio: iso(fab.ini_fab),
      fab_fim: iso(fab.fim_fab),
      montado: montado,
      // Montado, aguardando finalização: envia o motivo, a mensagem escrita pela equipe (detalhe) e a previsão
      aguardando: (montado && pend.ativa) ? { motivo: String(pend.motivo || ''), detalhe: String(pend.detalhe || '').trim(), previsao: iso(pend.previsao), desde: iso(pend.desde) } : null
    });
  });

  const lista = Object.keys(contratos).map(function (k) { return contratos[k]; })
    .sort(function (a, b) { return String(b.fechamento || '').localeCompare(String(a.fechamento || '')); });
  if (!lista.length) return { error: 'Código sem contratos encontrados. Confira o código com a nossa equipe.' };
  return { cliente: nome, contratos: lista };
}

// Teste no editor: escolha "testar" ao lado do botão Executar.
function testar() {
  const lista = chamarControle('list').filter(function (p) { return p.codigo_sis; });
  Logger.log('Projetos com Codigo SIS: ' + lista.length + ' | exemplo: ' + lista[0].codigo_sis + ' / ' + lista[0].cliente);
  if (lista.length) Logger.log(JSON.stringify(buscarCliente(String(lista[0].codigo_sis))));
}
