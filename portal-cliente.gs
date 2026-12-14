/**
 * PORTAL DO CLIENTE · Modular Móveis
 * Projeto Apps Script SEPARADO do controle (o controle segue intacto).
 * Lê a planilha do controle e devolve apenas os dados do cliente que digitou o código.
 *
 * Como publicar:
 * 1. script.google.com > Novo projeto > cole este código > salve com o nome "Portal Cliente".
 * 2. Implantar > Nova implantação > tipo "App da Web".
 *    Executar como: Eu. Quem pode acessar: Qualquer pessoa.
 * 3. Autorize o acesso à planilha e copie a URL que termina em /exec.
 * 4. Cole essa URL na constante PORTAL_API do arquivo cliente.html.
 */
const SHEET_ID = '1TIEjkrS8SEg4ghlwdb_lsWdoKjCPDCsN-VEhlXu9Ofg';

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

function lerAba(ss, teste) {
  const abas = ss.getSheets();
  for (let i = 0; i < abas.length; i++) {
    const v = abas[i].getDataRange().getValues();
    if (!v.length) continue;
    const h = v[0].map(function (x) { return String(x).trim(); });
    if (teste(h)) return { h: h, rows: v.slice(1) };
  }
  return null;
}

function normCod(c) {
  c = String(c == null ? '' : c).trim().toUpperCase().replace(/\s+/g, '');
  return /^\d+$/.test(c) ? String(parseInt(c, 10)) : c;
}

function norm(t) {
  return String(t || '').trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ');
}

function buscarCliente(cod) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const tz = ss.getSpreadsheetTimeZone();
  const iso = function (v) {
    if (!v) return null;
    if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    const s = String(v);
    const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
    if (m) return m[1];
    const d = new Date(s);
    return isNaN(d.getTime()) ? null : Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  };
  const obj = function (h, r) { const o = {}; h.forEach(function (k, i) { o[k] = r[i]; }); return o; };

  const proj = lerAba(ss, function (h) { return h.indexOf('cliente') >= 0 && h.indexOf('fechamento') >= 0 && h.indexOf('codigo_sis') >= 0; });
  if (!proj) return { error: 'Base de projetos indisponível.' };
  const pcp = lerAba(ss, function (h) { return h.indexOf('ini_fab') >= 0 && h.indexOf('cliente') >= 0; });
  const pcpRows = pcp ? pcp.rows.map(function (r) { return obj(pcp.h, r); }) : [];

  let nome = '';
  const contratos = {};
  proj.rows.forEach(function (r) {
    const p = obj(proj.h, r);
    if (!p.codigo_sis || normCod(p.codigo_sis) !== normCod(cod)) return;
    let c = {};
    try { c = p.conf_checklist ? JSON.parse(p.conf_checklist) : {}; } catch (_) { c = {}; }
    nome = nome || String(p.cliente || '').trim();
    const fab = pcpRows.filter(function (x) {
      return (x.proj_id && String(x.proj_id) === String(p.id)) || (norm(x.cliente) === norm(p.cliente) && norm(x.ambiente) === norm(p.ambiente));
    })[0] || {};
    const exec = c.exec || {};
    const chave = 'F' + (iso(p.fechamento) || '');
    if (!contratos[chave]) contratos[chave] = { fechamento: iso(p.fechamento), ambientes: [] };
    contratos[chave].ambientes.push({
      ambiente: String(p.ambiente || ''),
      fechamento: iso(p.fechamento),
      conferencia: iso(p.medicao_real),
      prazo_dias: Number(p.prazo_dias) || 55,
      previsao: iso(p.prazo),
      executivo: (exec.enviado && exec.enviado.data) || iso(p.enviado_ajustado),
      fab_inicio: iso(fab.ini_fab),
      fab_fim: iso(fab.fim_fab),
      montado: iso(p.montado_em) || iso(p.montagem_entregue)
    });
  });

  const lista = Object.keys(contratos).map(function (k) { return contratos[k]; })
    .sort(function (a, b) { return String(b.fechamento || '').localeCompare(String(a.fechamento || '')); });
  if (!lista.length) return { error: 'Código sem contratos encontrados. Confira o código com a nossa equipe.' };
  return { cliente: nome, contratos: lista };
}
