/**
 * Mais do que a Conta · Formulário e Retrato do dinheiro (fase 2c)
 *
 * Fica dentro da planilha "Retrato — Respostas" (Extensões > Apps Script).
 * Recebe as respostas da página https://maisdoqueaconta.github.io, grava uma linha
 * na aba "respostas", monta o Retrato pelo mapa (6 → S1 a S5, 7 → P1/P2, 8 → A1 a A4)
 * e envia o e-mail em HTML e em texto puro.
 * Versão 2 do Retrato (07/12/2026): exemplos nos blocos S, partes numeradas sem
 * "Sua resposta" e a parte 4, "Juntando as respostas" (J1 a J6), escolhida pelas
 * perguntas 6 e 8. Funciona também com o retrato.json antigo (sem a parte 4).
 *
 * Os textos NÃO ficam aqui: o programa lê textos/perguntas.json e textos/retrato.json
 * do site, os mesmos arquivos que a página usa. Trocar um bloco = editar o arquivo no site.
 *
 * Primeira vez: rode a função "configurar" uma vez (cria abas e gatilhos).
 * Teste: rode "testarEnvio" para receber um Retrato de exemplo no seu e-mail.
 */

const SITE = 'https://maisdoqueaconta.github.io';
const RAW = 'https://raw.githubusercontent.com/maisdoqueaconta/maisdoqueaconta.github.io/main';
const REMETENTE_NOME = 'Mais do que a Conta';
const ABA = 'respostas';
const ABA_ERROS = 'erros';
const ABA_SAIR = 'descadastros';
const ABA_TEXTOS = '_textos';
const RESERVA_COTA = 3;           // e-mails guardados para testes e avisos
const MAX_TENTATIVAS = 3;
const ROTULO_SAIR = 'mdqc-sair-processado';
const TETO_POR_HORA = 40;        // acima disso, o resto vai para a fila (protege a cota)
const TEMPO_MINIMO_SEG = 20;      // respostas mais rápidas que isso não disparam e-mail
const JANELA_REPETIDO_H = 24;     // o mesmo e-mail recebe no máximo 1 Retrato por dia

const COLUNAS = [
  'id_resposta', 'recebido_em',
  'p2_faixa_idade', 'p3_genero', 'p4_estado', 'p5_renda',
  'p6_situacao', 'p7_organiza', 'p8_arrependimentos', 'p9_sentimento',
  'p10_tentativas', 'p11_tempo_uso', 'p12_ja_pagou',
  'nome', 'email', 'whatsapp', 'aceita_novidades', 'confirma_18',
  'blocos_retrato', 'email_status', 'email_enviado_em', 'email_tentativas',
  'tempo_resposta_seg', 'origem', 'versao_textos'
];
const COL = Object.fromEntries(COLUNAS.map((c, i) => [c, i + 1]));

/* ============ Recebimento ============ */

function doGet() {
  return json_({ok: true, servico: 'retrato', hora: new Date().toISOString()});
}

function doPost(e) {
  const trava = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    const T = textos_(); // antes da trava: pode buscar os textos no site
    trava.waitLock(10000);
    const r = d.respostas || {};
    const c = d.contato || {};
    const email = String(c.email || '').trim().toLowerCase();
    if (d.confirma_18 !== true) return json_({ok: false, erro: 'confirma_18'});
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return json_({ok: false, erro: 'email'});
    if (!String(c.nome || '').trim()) return json_({ok: false, erro: 'nome'});
    const blocos = blocosPorIndice_(d.indices, T.P) || blocosDe_(r, T.P);
    if (!blocos) return json_({ok: false, erro: 'retrato'});

    const aba = aba_(ABA);
    const id = String(d.id || Utilities.getUuid()).slice(0, 64);
    const ja = aba.getRange(2, COL.id_resposta, Math.max(aba.getLastRow() - 1, 1), 1)
      .createTextFinder(id).matchEntireCell(true).findNext();
    if (ja) return json_({ok: true, repetido: true}); // reenvio do mesmo formulário

    // proteção da cota: rápido demais, mesmo e-mail no mesmo dia, pico na hora
    const tempo = Number(d.tempo_resposta_seg) || 0;
    let status = 'enviando';
    if (tempo > 0 && tempo < TEMPO_MINIMO_SEG) status = 'suspeito';
    else if (recebeuHa_(aba, email, JANELA_REPETIDO_H)) status = 'repetido';
    else if (!contarNaHora_()) status = 'na fila';

    const linha = new Array(COLUNAS.length).fill('');
    const put = (k, v) => { linha[COL[k] - 1] = seguro_(v); };
    put('id_resposta', id);
    linha[COL.recebido_em - 1] = new Date();
    put('p2_faixa_idade', r.p2); put('p3_genero', r.p3); put('p4_estado', r.p4); put('p5_renda', r.p5);
    put('p6_situacao', r.p6); put('p7_organiza', r.p7); put('p8_arrependimentos', r.p8);
    put('p9_sentimento', r.p9); put('p10_tentativas', Array.isArray(r.p10) ? r.p10.join('; ') : r.p10);
    put('p11_tempo_uso', r.p11); put('p12_ja_pagou', r.p12);
    put('nome', String(c.nome).trim().slice(0, 60));
    put('email', email);
    put('whatsapp', String(c.whatsapp || '').replace(/\D/g, '').slice(0, 11));
    linha[COL.aceita_novidades - 1] = c.novidades === true;
    linha[COL.confirma_18 - 1] = true;
    const jid = juntandoDe_(blocos, T.R);
    put('blocos_retrato', (jid ? blocos.concat(jid) : blocos).join('+'));
    put('email_status', status);
    linha[COL.email_tentativas - 1] = 0;
    linha[COL.tempo_resposta_seg - 1] = Number(d.tempo_resposta_seg) || '';
    put('origem', d.origem);
    put('versao_textos', d.versao_textos);
    aba.appendRow(linha);
    const n = aba.getLastRow();
    trava.releaseLock();

    // envio na hora, se ainda houver cota no dia; senão fica na fila
    if (status === 'enviando') {
      if (MailApp.getRemainingDailyQuota() > RESERVA_COTA) status = enviarLinha_(aba, n, T);
      else { status = 'na fila'; aba.getRange(n, COL.email_status).setValue(status); }
    }
    return json_({ok: true, email: status});
  } catch (err) {
    registrarErro_('doPost', err);
    return json_({ok: false, erro: 'servidor'});
  } finally {
    try { trava.releaseLock(); } catch (e2) {}
  }
}

/* ============ Envio ============ */

function enviarLinha_(aba, n, T) {
  const v = aba.getRange(n, 1, 1, COLUNAS.length).getValues()[0];
  const g = k => v[COL[k] - 1];
  const tent = Number(g('email_tentativas')) || 0;
  try {
    const blocos = String(g('blocos_retrato')).split('+').slice(0, 3);
    const resp = {p6: g('p6_situacao'), p7: g('p7_organiza'), p8: g('p8_arrependimentos')};
    const msg = montarEmail_(blocos, resp, T);
    MailApp.sendEmail({
      to: g('email'),
      subject: T.R.email.assunto,
      body: msg.texto,
      htmlBody: msg.html,
      name: REMETENTE_NOME,
      replyTo: T.R.email.endereco
    });
    aba.getRange(n, COL.email_status, 1, 3).setValues([['enviado', new Date(), tent + 1]]);
    return 'enviado';
  } catch (err) {
    registrarErro_('envio linha ' + n, err);
    // falta de cota não conta como tentativa: volta para a fila e sai no dia seguinte
    const cota = /too many times|limit|cota|quota/i.test(String(err));
    const novas = cota ? tent : tent + 1;
    const status = novas >= MAX_TENTATIVAS ? 'erro' : 'na fila';
    aba.getRange(n, COL.email_status, 1, 3).setValues([[status, '', novas]]);
    return status;
  }
}

/** Gatilho de hora em hora: envia o que ficou na fila (cota do dia, falha de envio). */
function processarFila() {
  const T = textos_();
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(10000)) return;
  const aba = aba_(ABA);
  const ult = aba.getLastRow();
  if (ult < 2) { trava.releaseLock(); return; }
  const dados = aba.getRange(2, 1, ult - 1, COLUNAS.length).getValues();
  const agora = Date.now();
  const pegar = [];
  dados.forEach((v, i) => {
    const st = v[COL.email_status - 1];
    const velho = agora - new Date(v[COL.recebido_em - 1]).getTime() > 15 * 60000;
    if (st === 'na fila' || (st === 'enviando' && velho)) pegar.push(i + 2);
  });
  const livres = Math.max(0, MailApp.getRemainingDailyQuota() - RESERVA_COTA);
  const lote = pegar.slice(0, livres);
  lote.forEach(n => aba.getRange(n, COL.email_status).setValue('enviando'));
  SpreadsheetApp.flush();
  trava.releaseLock();
  lote.forEach(n => enviarLinha_(aba, n, T));
}

/* ============ Montagem do e-mail ============ */

function montarEmail_(blocos, resp, T) {
  const R = T.R, P = T.P;
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const serif = "Georgia,'Times New Roman',serif";
  const sans = 'Arial,Helvetica,sans-serif';
  const p = (txt, extra) => `<p style="margin:0 0 14px;font-family:${serif};font-size:17px;line-height:27px;color:#161513;text-align:left;${extra || ''}">${esc(txt)}</p>`;
  const caixa = (rotulo, corpo, fundo) => `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:${fundo || '#F2EDE2'};border-radius:12px;padding:20px 22px 6px;">
<p style="margin:0 0 8px;font-family:${sans};font-size:12px;line-height:16px;font-weight:bold;letter-spacing:0.04em;color:#161513;">${esc(rotulo)}</p>
${corpo}
</td></tr></table>`;
  // exemplo em linhas simples (sem tabela), como no mockup
  const exemploHtml = (x) => {
    if (!x) return '';
    let s = `<p style="margin:0 0 14px;font-family:${sans};font-size:14px;line-height:22px;color:#161513;"><b>${esc(x.titulo)}</b>`;
    if (x.texto) s += ' ' + esc(x.texto);
    (x.linhas || []).forEach(([a, v, n]) => { s += `<br>${esc(a)}: <b>${esc(v)}</b>${n ? ` <span style="color:#5E5A54;">(${esc(n)})</span>` : ''}`; });
    s += '</p>';
    if (x.fecho) s += p(x.fecho, 'font-weight:bold;');
    return s;
  };
  const exemploTexto = (x) => {
    if (!x) return '';
    let s = '\n' + x.titulo + (x.texto ? ' ' + x.texto : '');
    (x.linhas || []).forEach(([a, v, n]) => { s += `\n- ${a}: ${v}${n ? ' (' + n + ')' : ''}`; });
    if (x.fecho) s += '\n' + x.fecho;
    return s + '\n';
  };
  const rotuloPasso = (P.interface && P.interface.retrato_passo) || 'Um passo pequeno';
  const topo = (P.interface && P.interface.retrato_topo) || 'Seu ponto de partida';

  let secoes = '', textoSecoes = '';
  R.secoes.forEach((s, k) => {
    const b = R.blocos[blocos[k]];
    const depois = b.passo_depois || [];
    secoes += `
<tr><td class="px" style="padding:0 40px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="border-top:2px dotted #8A857C;padding:32px 0;">
<p style="margin:0 0 10px;font-family:${sans};font-size:12px;line-height:16px;font-weight:bold;letter-spacing:0.04em;color:#5E5A54;">${k + 1} · ${esc(s.rotulo.toUpperCase())}</p>
<h2 style="margin:4px 0 14px;font-family:${serif};font-size:24px;line-height:30px;font-weight:bold;color:#161513;">${esc(b.titulo)}</h2>
${b.texto.map(t => p(t)).join('')}
${caixa(rotuloPasso, b.passo.map(t => p(t)).join('') + exemploHtml(b.exemplo) + depois.map(t => p(t)).join(''))}
</td></tr></table></td></tr>`;
    textoSecoes += `\n${k + 1} · ${s.rotulo.toUpperCase()}\n\n${b.titulo}\n\n${b.texto.join('\n\n')}\n\n${rotuloPasso}:\n${b.passo.join('\n\n')}\n${exemploTexto(b.exemplo)}${depois.length ? '\n' + depois.join('\n\n') + '\n' : ''}`;
  });

  // parte 4: "Juntando as respostas" (só com o retrato.json da versão 2)
  const J = R.juntando, jid = juntandoDe_(blocos, R);
  if (jid) {
    const jt = J.textos[jid], n = R.secoes.length + 1;
    secoes += `
<tr><td class="px" style="padding:0 40px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="border-top:6px double #161513;padding:32px 0;">
<p style="margin:0 0 10px;font-family:${sans};font-size:12px;line-height:16px;font-weight:bold;letter-spacing:0.04em;color:#5E5A54;">${n} · ${esc(J.rotulo.toUpperCase())}</p>
${jt.texto.map(t => p(t, 'font-size:19px;line-height:28px;font-weight:bold;')).join('')}
${caixa(J.rotulo_caixa, jt.passo.map(t => p(t)).join(''))}
</td></tr></table></td></tr>`;
    textoSecoes += `\n${n} · ${J.rotulo.toUpperCase()}\n\n${jt.texto.join('\n\n')}\n\n${J.rotulo_caixa}:\n${jt.passo.join('\n\n')}\n`;
  }

  const F = R.fechamento;
  const links = F.redes.map(r => `<a href="${esc(r.url)}" style="color:#161513;text-decoration:underline;">${esc(r.nome)}</a>`).join(' · ');
  const html = `<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="color-scheme" content="light"><style>@media (max-width:480px){.px{padding-left:24px!important;padding-right:24px!important}}</style><title>${esc(R.email.assunto)}</title></head>
<body style="margin:0;padding:0;background:#FBF8F1;">
<div style="display:none;max-height:0;overflow:hidden;opacity:0;color:#FBF8F1;font-size:1px;line-height:1px;">${esc(R.email.previa)}&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;&#8199;&#847;</div>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#FBF8F1;"><tr><td align="center" style="padding:0;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="width:100%;max-width:600px;background:#FBF8F1;">
<tr><td style="padding:0;"><img src="${SITE}/assets/email-topo.png" width="600" alt="Mais do que a Conta" style="display:block;width:100%;max-width:600px;height:auto;border:0;"></td></tr>
<tr><td class="px" style="padding:40px 40px 18px;">
<p style="margin:0 0 16px;font-family:${sans};font-size:13px;line-height:18px;font-weight:bold;color:#5E5A54;">${esc(topo)}</p>
<h1 style="margin:0 0 20px;font-family:${serif};font-size:34px;line-height:40px;font-weight:bold;color:#161513;">Seu Retrato do dinheiro</h1>
${p(R.abertura.saudacao, 'font-size:20px;line-height:28px;font-style:italic;')}
${R.abertura.paragrafos.map(t => p(t)).join('')}
</td></tr>
${secoes}
<tr><td class="px" style="padding:0 40px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="border-top:6px double #161513;padding:32px 0 36px;">
${p(F.frase, 'font-size:19px;line-height:28px;font-weight:bold;')}
${p(F.chamada)}
<p style="margin:0 0 14px;font-family:${sans};font-size:15px;line-height:22px;font-weight:bold;color:#161513;">${links}</p>
<p style="margin:0 0 12px;font-family:${sans};font-size:13px;line-height:20px;font-weight:bold;color:#161513;">${F.assinaturas.map(esc).join('<br>')}</p>
<p style="margin:0;font-family:${sans};font-size:12px;line-height:18px;color:#5E5A54;">${esc(F.aviso)}</p>
</td></tr></table></td></tr>
<tr><td class="px" style="background:#F2EDE2;padding:24px 40px 32px;">
<p style="margin:0 0 10px;font-family:${sans};font-size:12px;line-height:18px;color:#5E5A54;">${esc(R.email.rodape).replace(/sair(?=”)/, `<a href="mailto:${esc(R.email.endereco)}?subject=sair&amp;body=sair" style="color:#161513;text-decoration:underline;">sair</a>`)}</p>
<p style="margin:0;font-family:${sans};font-size:12px;line-height:18px;"><a href="mailto:${esc(R.email.endereco)}" style="color:#161513;">${esc(R.email.endereco)}</a></p>
</td></tr>
</table></td></tr></table>
</body></html>`;

  const texto = `Seu Retrato do dinheiro\n\n${R.abertura.saudacao}\n\n${R.abertura.paragrafos.join('\n\n')}\n${textoSecoes}\n${F.frase}\n\n${F.chamada}\n${F.redes.map(r => r.nome + ': ' + r.url).join('\n')}\n\n${F.assinaturas.join('\n')}\n${F.aviso}\n\n---\n${R.email.rodape}\n${R.email.endereco}\n`;
  return {html, texto};
}

/* ============ "sair" ============ */

/** Gatilho diário: quem respondeu "sair" deixa de receber novidades. */
function lerSair() {
  const rotulo = GmailApp.getUserLabelByName(ROTULO_SAIR) || GmailApp.createLabel(ROTULO_SAIR);
  const eu = Session.getEffectiveUser().getEmail().toLowerCase();
  // respostas ao Retrato e também e-mails novos com "sair" (ex.: o link do rodapé)
  const fios = GmailApp.search(`-from:me newer_than:14d -label:${ROTULO_SAIR} (subject:"Retrato do dinheiro" OR sair)`, 0, 200);
  const aba = aba_(ABA), sair = aba_(ABA_SAIR);
  for (const fio of fios) {
    let achou = false;
    for (const m of fio.getMessages()) {
      const de = (m.getFrom().match(/<([^>]+)>/) || [null, m.getFrom()])[1].trim().toLowerCase();
      if (de === eu) continue;
      const corpo = m.getPlainBody().split(/\n(?:Em .+escreveu:|On .+wrote:|-{2,}|>)/)[0];
      const pediu = /^\s*(re:\s*)?sair\s*$/i.test(m.getSubject() || '')
        || /(^|[^a-zà-ú])sair([^a-zà-ú]|$)/i.test(corpo.slice(0, 300));
      if (!pediu) continue;
      achou = true;
      sair.appendRow([new Date(), de]);
      const ult = aba.getLastRow();
      if (ult < 2) continue;
      const emails = aba.getRange(2, COL.email, ult - 1, 1).getValues();
      emails.forEach((e, i) => { if (String(e[0]).toLowerCase() === de) aba.getRange(i + 2, COL.aceita_novidades).setValue(false); });
    }
    if (achou || fio.getLastMessageDate() < new Date(Date.now() - 3 * 864e5)) fio.addLabel(rotulo);
  }
}

/* ============ Textos (lidos do site) ============ */

function textos_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('textos');
  if (c) return JSON.parse(c);
  const aba = aba_(ABA_TEXTOS);
  try {
    const pega = url => {
      const r = UrlFetchApp.fetch(url + '?t=' + Date.now(), {muteHttpExceptions: true});
      if (r.getResponseCode() !== 200) throw new Error(url + ' ' + r.getResponseCode());
      return JSON.parse(r.getContentText('UTF-8'));
    };
    // primeiro o site; se o GitHub Pages falhar, o arquivo direto do repositório
    const pega2 = arq => { try { return pega(SITE + '/textos/' + arq); } catch (e1) { return pega(RAW + '/textos/' + arq); } };
    const T = {P: pega2('perguntas.json'), R: pega2('retrato.json')};
    const s = JSON.stringify(T);
    cache.put('textos', s, 600);
    aba.getRange(1, 1, 1, 2).setValues([[new Date(), s]]);
    return T;
  } catch (err) {
    registrarErro_('textos (usando a última cópia)', err);
    const s = aba.getRange(1, 2).getValue();
    if (!s) throw err;
    return JSON.parse(s);
  }
}

function blocosPorIndice_(idx, P) {
  if (!idx) return null;
  const b = [];
  for (const id of ['p6', 'p7', 'p8']) {
    const q = P.perguntas.find(x => x.id === id);
    const i = Number(idx[id]);
    if (!Number.isInteger(i) || i < 0 || i >= q.blocos.length) return null;
    b.push(q.blocos[i]);
  }
  return b;
}

/** Parte 4 do Retrato: J1 a J6, pela situação (pergunta 6) e pelas compras (pergunta 8). */
function juntandoDe_(blocos, R) {
  const J = R && R.juntando;
  if (!J || !blocos || blocos.length < 3) return null;
  const par = J.por_situacao[blocos[0]];
  if (!par) return null;
  const jid = par[blocos[2] === 'A1' ? 0 : 1];
  return J.textos[jid] ? jid : null;
}

function recebeuHa_(aba, email, horas) {
  const ult = aba.getLastRow();
  if (ult < 2) return false;
  const achados = aba.getRange(2, COL.email, ult - 1, 1).createTextFinder(email).matchEntireCell(true).findAll();
  const limite = Date.now() - horas * 36e5;
  return achados.some(c => {
    const n = c.getRow();
    const st = aba.getRange(n, COL.email_status).getValue();
    return st === 'enviado' && new Date(aba.getRange(n, COL.email_enviado_em).getValue()).getTime() > limite;
  });
}

function contarNaHora_() {
  const cache = CacheService.getScriptCache();
  const chave = 'hora-' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyyMMddHH');
  const n = Number(cache.get(chave) || 0);
  if (n >= TETO_POR_HORA) return false;
  cache.put(chave, String(n + 1), 3700);
  return true;
}

function blocosDe_(r, P) {
  const b = [];
  for (const id of ['p6', 'p7', 'p8']) {
    const q = P.perguntas.find(x => x.id === id);
    const i = q.opcoes.indexOf(r[id]);
    if (i < 0) return null;
    b.push(q.blocos[i]);
  }
  return b;
}

/* ============ Ajudantes ============ */

function aba_(nome) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(nome) || ss.insertSheet(nome);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// evita que um texto vire fórmula na planilha
function seguro_(v) {
  if (v === undefined || v === null) return '';
  const s = String(v).slice(0, 1500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function registrarErro_(onde, err) {
  try { aba_(ABA_ERROS).appendRow([new Date(), onde, String(err && err.stack || err)]); } catch (e) {}
}

/* ============ Configuração (rodar uma vez) ============ */

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const a = aba_(ABA);
  if (a.getLastRow() === 0) a.appendRow(COLUNAS);
  a.setFrozenRows(1);
  a.getRange(1, 1, 1, COLUNAS.length).setFontWeight('bold');
  a.getRange('A:A').setNumberFormat('@');
  a.getRange(2, COL.whatsapp, a.getMaxRows() - 1, 1).setNumberFormat('@');
  a.getRange(2, COL.recebido_em, a.getMaxRows() - 1, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  a.getRange(2, COL.email_enviado_em, a.getMaxRows() - 1, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  const e = aba_(ABA_ERROS); if (e.getLastRow() === 0) e.appendRow(['quando', 'onde', 'erro']);
  const s = aba_(ABA_SAIR); if (s.getLastRow() === 0) s.appendRow(['quando', 'email']);
  aba_(ABA_TEXTOS).hideSheet();
  const p1 = ss.getSheetByName('Página1'); if (p1 && p1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(p1);
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processarFila').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('lerSair').timeBased().everyDays(1).atHour(9).create();
  const T = textos_();
  const eu = Session.getEffectiveUser().getEmail().toLowerCase();
  if (eu !== T.R.email.endereco.toLowerCase()) {
    SpreadsheetApp.getUi().alert('Atenção: este programa está rodando como ' + eu + ', e não como ' + T.R.email.endereco + '. O Retrato sairia do e-mail errado. Abra a planilha logada como ' + T.R.email.endereco + ' e rode "configurar" de novo.');
    return;
  }
  SpreadsheetApp.getActive().toast('Pronto: abas e gatilhos criados.');
}

/** Envia um Retrato de exemplo (S3 + P2 + A3, com a parte 4 = J4) para o seu próprio e-mail. */
function testarEnvio() {
  const T = textos_();
  const resp = {p6: 'Pago tudo, mas chego no fim do mês no zero', p7: 'Com alguém (cônjuge, família)', p8: '3 a 5'};
  const msg = montarEmail_(['S3', 'P2', 'A3'], resp, T);
  MailApp.sendEmail({to: Session.getEffectiveUser().getEmail(), subject: '[Teste] ' + T.R.email.assunto, body: msg.texto, htmlBody: msg.html, name: REMETENTE_NOME});
}
