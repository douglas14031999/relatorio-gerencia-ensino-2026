/**
 * Backend – Relatório de Acompanhamento Técnico-Pedagógico 2026
 * Gerência de Ensino · SEMED Lagoa da Canoa (v5)
 *
 * Baseado no documento oficial: GERÊNCIA DE ENSINO 1 - RELATÓRIO
 * Vínculo por CPF + Modalidade de Ensino (cada pessoa possui seu relatório individual
 * mesmo que outros técnicos também estejam vinculados à mesma modalidade).
 *
 * COMO CONFIGURAR NA NOVA PLANILHA:
 * 1) Crie uma nova planilha no Google Sheets (ex: "Relatório Gerência de Ensino 2026").
 * 2) Vá em: Extensões > Apps Script.
 * 3) Apague qualquer código existente e cole TODO o conteúdo deste arquivo.
 * 4) Em Configurações do projeto (ícone de engrenagem) > Propriedades do script, adicione a propriedade SENHA_ADMIN com a senha do painel.
 * 5) No menu superior, selecione a função "configurar" e clique em "Executar".
 *    (Conceda as permissões solicitadas: Planilhas, Drive e Envio de E-mails).
 * 6) Clique em: Implantar > Nova implantação:
 *    - Tipo: App da Web
 *    - Descrição: v5 - Gerência de Ensino 2026
 *    - Executar como: Eu (seu e-mail)
 *    - Quem pode acessar: Qualquer pessoa
 * 7) Clique em "Implantar" e copie a URL do app da Web gerada.
 * 8) Cole a URL no arquivo index.html (na constante API_URL) e no Dados da planilha.txt.
 *
 * ABAS CRIADAS AUTOMATICAMENTE PELA FUNÇÃO configurar():
 *  Modalidades  – Modalidade
 *  Tecnicos     – Modalidade | CPF | Nome | Função / Área | E-mail | Vinculado em
 *  Respostas    – CPF | Modalidade | Etapa | Título | Resposta | Atualizado em | Concluída
 *  Observacoes  – Modalidade | Etapa | Título | Observação | Criada em | Status | Atendida em | CPF
 *  Config       – Chave | Valor
 */

const URL_PADRAO_SISTEMA = 'https://relatoriosemed.provacanoa.tech/';
const TZ = 'America/Maceio';
const PASTA_FOTOS = 'Evidências – Relatório da Gerência de Ensino 2026';

const MODALIDADES_PADRAO = [
  'Educação Infantil',
  'Ensino Fundamental I',
  'Ensino Fundamental II',
  'Educação de Jovens e Adultos (EJA)',
  'Educação Especial / Inclusiva',
  'Tempo Integral'
];

const CAB = {
  Modalidades: ['Modalidade'],
  Tecnicos: ['Modalidade', 'CPF', 'Nome', 'Função / Área', 'E-mail', 'Vinculado em'],
  Respostas: ['CPF', 'Modalidade', 'Etapa', 'Título', 'Resposta', 'Atualizado em', 'Concluída'],
  Observacoes: ['Modalidade', 'Etapa', 'Título', 'Observação', 'Criada em', 'Status', 'Atendida em', 'CPF'],
  Config: ['Chave', 'Valor']
};

const TEXTO = {
  Tecnicos: ['B:B'],
  Respostas: ['A:A'],
  Observacoes: ['E:E', 'G:G', 'H:H'],
  Config: ['B:B']
};

let _SS = null;
const _SHEETS = {};
let _CACHE = {};

function getSS() {
  if (!_SS) _SS = SpreadsheetApp.getActiveSpreadsheet();
  return _SS;
}

function getNomeAbaEntidade() {
  const ss = getSS();
  if (ss.getSheetByName('Tecnicos')) return 'Tecnicos';
  if (ss.getSheetByName('Escolas')) return 'Escolas';
  return 'Tecnicos';
}

let _COLUNAS_TECNICOS_OK = false;
function garantirColunasEntidade(s) {
  if (!s || _COLUNAS_TECNICOS_OK) return;
  const lastCol = s.getLastColumn();
  if (lastCol === 0) return;
  const header = s.getRange(1, 1, 1, Math.max(lastCol, 6)).getValues()[0].map(h => String(h || '').trim());
  if (header.indexOf('E-mail') === -1) {
    const vincIdx = header.indexOf('Vinculado em');
    if (vincIdx !== -1) {
      s.insertColumnBefore(vincIdx + 1);
      s.getRange(1, vincIdx + 1).setValue('E-mail').setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    } else {
      s.getRange(1, 5).setValue('E-mail').setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
      s.getRange(1, 6).setValue('Vinculado em').setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    }
  }
  _COLUNAS_TECNICOS_OK = true;
}

function configurar() {
  const ss = getSS();
  Object.keys(CAB).forEach(n => {
    let s = ss.getSheetByName(n);
    if (n === 'Tecnicos' && !s && ss.getSheetByName('Escolas')) {
      s = ss.getSheetByName('Escolas');
    }
    const h = CAB[n];
    if (!s) {
      s = ss.insertSheet(n);
      s.setFrozenRows(1);
      (TEXTO[n] || []).forEach(r => s.getRange(r).setNumberFormat('@'));
    }
    if (n === 'Tecnicos' || n === 'Escolas') garantirColunasEntidade(s);
    const lastCol = s.getLastColumn();
    const lastRow = s.getLastRow();
    if (lastCol < h.length || lastRow === 0) {
      const atual = lastCol > 0 && lastRow > 0 ? s.getRange(1, 1, 1, Math.max(h.length, lastCol)).getValues()[0] : [];
      h.forEach((t, k) => { if (!atual[k]) s.getRange(1, k + 1).setValue(t); });
      s.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    }
  });
  // Popula modalidades padrão se a aba Modalidades estiver vazia
  const sm = aba('Modalidades');
  if (sm.getLastRow() <= 1) {
    MODALIDADES_PADRAO.forEach(m => sm.appendRow([m]));
  }
  pasta();
}

function aba(nome) {
  if (_SHEETS[nome]) return _SHEETS[nome];
  const ss = getSS();
  let realNome = nome;
  if (nome === 'Tecnicos' || nome === 'Escolas') {
    realNome = getNomeAbaEntidade();
  }
  let s = ss.getSheetByName(realNome);
  const h = CAB[nome] || CAB[realNome];
  if (!s) {
    s = ss.insertSheet(realNome);
    s.setFrozenRows(1);
    (TEXTO[realNome] || TEXTO[nome] || []).forEach(r => s.getRange(r).setNumberFormat('@'));
    if (h) {
      s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#2f7a62').setFontColor('#fff');
    }
    if (realNome === 'Modalidades') {
      MODALIDADES_PADRAO.forEach(m => s.appendRow([m]));
    }
  }
  _SHEETS[nome] = s;
  _SHEETS[realNome] = s;
  return s;
}

const so = c => String(c || '').replace(/\D/g, '');
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const hoje = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const dia = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '').slice(0, 10);
const quando = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'dd/MM/yyyy HH:mm') : String(v || '');
const sim = v => v === true || String(v).toUpperCase() === 'TRUE';
const br = iso => iso ? iso.split('-').reverse().join('/') : '';

function doGet() {
  return out({
    ok: true,
    servico: 'Relatório de Acompanhamento Técnico-Pedagógico – Gerência de Ensino',
    versao: 5
  });
}

function doPost(e) {
  _CACHE = {};
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    return out(roteia(JSON.parse(e.postData.contents)));
  } catch (err) {
    return out({ ok: false, erro: 'Erro no servidor: ' + err });
  } finally {
    try { lock.releaseLock(); } catch (x) { }
  }
}

/* ---------- Configurações: prazo, e-mail admin e appUrl ---------- */
function prazo() {
  if (_CACHE.prazo !== undefined) return _CACHE.prazo;
  const l = aba('Config').getDataRange().getValues().slice(1).find(x => x[0] === 'prazo');
  _CACHE.prazo = l ? dia(l[1]) : '';
  return _CACHE.prazo;
}
function gravaPrazo(p) {
  _CACHE.prazo = p;
  const s = aba('Config'), d = s.getDataRange().getValues();
  const n = d.findIndex((x, k) => k > 0 && x[0] === 'prazo');
  if (n > 0) s.getRange(n + 1, 2).setValue(p); else s.appendRow(['prazo', p]);
}
function encerrado() { const p = prazo(); return !!p && hoje() > p; }

function adminEmail() {
  if (_CACHE.adminEmail !== undefined) return _CACHE.adminEmail;
  const l = aba('Config').getDataRange().getValues().slice(1).find(x => x[0] === 'admin_email');
  _CACHE.adminEmail = l ? String(l[1] || '').trim() : '';
  return _CACHE.adminEmail;
}
function gravaAdminEmail(email) {
  _CACHE.adminEmail = email;
  const s = aba('Config'), d = s.getDataRange().getValues();
  const n = d.findIndex((x, k) => k > 0 && x[0] === 'admin_email');
  if (n > 0) s.getRange(n + 1, 2).setValue(email); else s.appendRow(['admin_email', email]);
}

function appUrl() {
  if (_CACHE.appUrl !== undefined) return _CACHE.appUrl;
  const l = aba('Config').getDataRange().getValues().slice(1).find(x => x[0] === 'app_url');
  const saved = l ? String(l[1] || '').trim() : '';
  _CACHE.appUrl = (/^https?:\/\//i.test(saved) ? saved : (typeof URL_PADRAO_SISTEMA !== 'undefined' ? URL_PADRAO_SISTEMA : ''));
  return _CACHE.appUrl;
}
function gravaAppUrl(url) {
  if (!url || !/^https?:\/\//i.test(url)) return;
  _CACHE.appUrl = url;
  const s = aba('Config'), d = s.getDataRange().getValues();
  const n = d.findIndex((x, k) => k > 0 && x[0] === 'app_url');
  if (n > 0) s.getRange(n + 1, 2).setValue(url); else s.appendRow(['app_url', url]);
}

/* ---------- Modalidades e Vínculos ---------- */
function modalidades() {
  if (_CACHE.modalidades) return _CACHE.modalidades;
  const values = aba('Modalidades').getDataRange().getValues();
  const list = values.slice(1).map(l => String(l[0] || '').trim()).filter(Boolean);
  _CACHE.modalidades = list;
  return list;
}

function tecnicos() {
  if (_CACHE.tecnicos) return _CACHE.tecnicos;
  const s = aba('Tecnicos');
  const values = s.getDataRange().getValues();
  if (values.length <= 1) return [];
  const header = values[0].map(h => String(h || '').trim());
  let colEmail = header.indexOf('E-mail');
  if (colEmail === -1) colEmail = 4;

  const list = values.slice(1).map((l, k) => {
    const c = so(l[1]);
    let email = '';
    if (colEmail !== -1 && l[colEmail] && String(l[colEmail]).includes('@')) {
      email = String(l[colEmail]).trim();
    }
    const mod = String(l[0] || '').trim();
    return {
      row: k + 2,
      escola: mod, // compatibilidade com frontend (modalidade)
      modalidade: mod,
      cpf: c ? c.padStart(11, '0') : '',
      nome: l[2] || '',
      funcao: l[3] || '',
      email: email
    };
  }).filter(x => x.modalidade);
  _CACHE.tecnicos = list;
  return list;
}

function findVinculo(cpf, modalidade) {
  return tecnicos().find(y => y.modalidade === modalidade && y.cpf === cpf);
}

function resumo(cpf) {
  const m = tecnicos().filter(x => x.cpf === cpf);
  const minhas = m.map(x => x.modalidade);
  const disp = modalidades().filter(mod => !minhas.includes(mod));
  return {
    ok: true,
    nome: m[0] ? m[0].nome : '',
    email: m[0] ? m[0].email : '',
    escolas: minhas,
    modalidades: minhas,
    disponiveis: disp,
    funcoes: Object.fromEntries(m.map(x => [x.modalidade, x.funcao])),
    emails: Object.fromEntries(m.map(x => [x.modalidade, x.email]))
  };
}

function obsKey(modalidade, cpf) {
  return (cpf ? cpf + '|' : '') + modalidade;
}

function obsEntidade(modalidade, cpf) {
  if (!_CACHE.obs) {
    const all = {};
    aba('Observacoes').getDataRange().getValues().slice(1).forEach(l => {
      const mod = String(l[0] || '').trim();
      const rawCpf = so(l[7]);
      const rowCpf = rawCpf ? rawCpf.padStart(11, '0') : '';
      const k = obsKey(mod, rowCpf);
      const st = String(l[5] || 'pendente');
      const dtAt = dia(l[6]);
      if (!all[k]) all[k] = {};
      all[k][l[1]] = {
        texto: l[3],
        data: dia(l[4]),
        status: st === 'atendida' ? 'revisao' : st,
        atendida: dtAt,
        aprovada: st === 'aprovada' ? dtAt : ''
      };
    });
    _CACHE.obs = all;
  }
  return _CACHE.obs[obsKey(modalidade, cpf)] || {};
}

function pendente(modalidade, etapa, cpf) {
  const o = obsEntidade(modalidade, cpf)[etapa];
  return !!o && o.status === 'pendente';
}

function respostasEntidade(modalidade, cpf) {
  const respostas = {}, concluidas = [];
  aba('Respostas').getDataRange().getValues().slice(1).forEach(l => {
    const rowCpf = so(l[0]).padStart(11, '0');
    const rowMod = String(l[1] || '').trim();
    if (rowMod === modalidade && (!cpf || rowCpf === cpf)) {
      respostas[l[2]] = l[4];
      if (sim(l[6])) concluidas.push(l[2]);
    }
  });
  return { respostas, concluidas };
}

function dono(cpf, modalidade) {
  if (cpf.length !== 11) return 'CPF inválido.';
  const x = findVinculo(cpf, modalidade);
  return x ? '' : 'Modalidade não vinculada a este CPF.';
}

/* ---------- Envio de notificações por e-mail ---------- */

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function emailLayoutBase(title, greetingHtml, cardsHtml, btnText, btnLink, disclaimerText) {
  const cleanLink = /^https?:\/\//i.test(btnLink || '') ? btnLink : '';
  const disc = disclaimerText || 'Mensagem automática do Relatório de Acompanhamento Técnico-Pedagógico 2026. Em caso de dúvida, responda a este e-mail.';

  return `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escapeHtml(title)}</title>
</head>
<body style="margin:0;padding:0;background-color:#EEF3F0;font-family:Arial,Helvetica,sans-serif;-webkit-font-smoothing:antialiased;">

<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#EEF3F0;margin:0;padding:24px 0;">
<tr>
  <td align="center" style="padding:0 12px;">

    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:100%;max-width:600px;background-color:#FFFFFF;border-radius:12px;overflow:hidden;border:1px solid #DCE6E1;">

      <tr>
        <td height="6" style="font-size:0;line-height:0;padding:0;">
          <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
              <td width="60%" height="6" bgcolor="#3A8266" style="font-size:0;line-height:0;background-color:#3A8266;">&nbsp;</td>
              <td width="22%" height="6" bgcolor="#FF7A2B" style="font-size:0;line-height:0;background-color:#FF7A2B;">&nbsp;</td>
              <td width="18%" height="6" bgcolor="#E8005F" style="font-size:0;line-height:0;background-color:#E8005F;">&nbsp;</td>
            </tr>
          </table>
        </td>
      </tr>

      <tr>
        <td style="padding:28px 36px 0 36px;">
          <div style="font-family:Arial,Helvetica,sans-serif;font-size:12px;font-weight:bold;color:#3A8266;text-transform:uppercase;letter-spacing:1px;margin-bottom:8px;">
            SEMED · Gerência de Ensino · Lagoa da Canoa
          </div>
          <h1 style="margin:0;font-family:Georgia,'Times New Roman',serif;font-size:23px;line-height:31px;font-weight:bold;color:#1F5A45;">
            ${escapeHtml(title)}
          </h1>
        </td>
      </tr>

      <tr>
        <td style="padding:16px 36px 0 36px;font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:24px;color:#33413B;">
          ${greetingHtml}
        </td>
      </tr>

      ${cardsHtml}

      ${cleanLink ? `
      <tr>
        <td align="center" style="padding:28px 36px 0 36px;">
          <table role="presentation" border="0" cellpadding="0" cellspacing="0" style="margin:0 auto;">
            <tr>
              <td align="center" bgcolor="#1F5A45" style="border-radius:8px;background-color:#1F5A45;">
                <a href="${cleanLink}" target="_blank" style="font-family:Arial,Helvetica,sans-serif;font-size:16px;font-weight:bold;color:#FFFFFF;text-decoration:none;padding:14px 34px;display:inline-block;border-radius:8px;background-color:#1F5A45;border-bottom:3px solid #14402F;">
                  ${escapeHtml(btnText)}
                </a>
              </td>
            </tr>
          </table>
        </td>
      </tr>

      <tr>
        <td align="center" style="padding:18px 36px 28px 36px;font-family:Arial,Helvetica,sans-serif;font-size:12px;line-height:18px;color:#7A8882;">
          O botão não abriu? Acesse pelo endereço abaixo:<br>
          <a href="${cleanLink}" target="_blank" style="color:#1F5A45;word-break:break-all;">${cleanLink}</a>
        </td>
      </tr>
      ` : `
      <tr>
        <td height="28" style="height:28px;font-size:0;line-height:0;padding:0;">&nbsp;</td>
      </tr>
      `}

      <tr>
        <td align="center" bgcolor="#1F5A45" style="padding:20px 32px;background-color:#1F5A45;">
          <div style="font-family:Georgia,'Times New Roman',serif;font-size:16px;line-height:22px;font-weight:bold;color:#FFFFFF;">
            Nossa gente, nosso orgulho.
          </div>
          <div style="margin-top:6px;font-family:Arial,Helvetica,sans-serif;font-size:12px;line-height:18px;color:#B9D4C8;">
            Prefeitura Municipal de Lagoa da Canoa · Secretaria Municipal de Educação
          </div>
        </td>
      </tr>

    </table>

    <table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:100%;max-width:600px;">
      <tr>
        <td align="center" style="padding:16px 20px 0 20px;font-family:Arial,Helvetica,sans-serif;font-size:11px;line-height:16px;color:#7A8882;">
          ${escapeHtml(disc)}
        </td>
      </tr>
    </table>

  </td>
</tr>
</table>

</body>
</html>`;
}

function enviarEmailObservacao(modalidade, cpf, etapaId, etapaTitulo, obsTexto, appUrlParam) {
  try {
    if (!modalidade) return false;
    const tec = cpf ? findVinculo(cpf, modalidade) : tecnicos().find(x => x.modalidade === modalidade);
    if (!tec || !tec.email) {
      Logger.log('Aviso: Profissional sem e-mail cadastrado para envio de observação.');
      return false;
    }
    const rawBase = appUrlParam || appUrl() || URL_PADRAO_SISTEMA || '';
    const base = /^https?:\/\//i.test(rawBase) ? rawBase : '';
    const link = base ? (base + (base.includes('?') ? '&' : '?') + 'escola=' + encodeURIComponent(modalidade) + '&etapa=' + encodeURIComponent(etapaId)) : '';

    const title = 'A SEMED registrou um apontamento no seu relatório técnico-pedagógico';
    const greeting = `Olá, <b>${escapeHtml(tec.nome || 'Profissional')}</b> (${escapeHtml(tec.funcao || 'Gerência de Ensino')}).<br>A coordenação da SEMED analisou o seu Relatório de Acompanhamento Técnico-Pedagógico e registrou o apontamento abaixo:`;

    const cards = `
    <tr>
      <td style="padding:20px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EEF5F1" style="padding:14px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:12px;line-height:16px;color:#5B6B64;">Modalidade</div>
              <div style="margin-top:2px;font-size:16px;line-height:22px;font-weight:bold;color:#1F5A45;">${escapeHtml(modalidade)}</div>
              <div style="margin-top:10px;font-size:12px;line-height:16px;color:#5B6B64;">Etapa do relatório</div>
              <div style="margin-top:2px;font-size:15px;line-height:21px;font-weight:bold;color:#1B2621;">${escapeHtml(etapaTitulo || etapaId)}</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>

    <tr>
      <td style="padding:14px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#FF7A2B" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#FFF4EB" style="padding:16px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:13px;line-height:18px;font-weight:bold;color:#B8470A;">Apontamento / Ajuste solicitado</div>
              <div style="margin-top:6px;font-size:16px;line-height:25px;color:#2A2018;">${escapeHtml(obsTexto).replace(/\n/g, '<br>')}</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>`;

    const html = emailLayoutBase(title, greeting, cards, 'Abrir etapa no relatório', link);
    const plainText = `Apontamento no Relatório Técnico-Pedagógico 2026
Modalidade: ${modalidade}
Profissional: ${tec.nome || ''}
Etapa: ${etapaTitulo || etapaId}
Apontamento:
${obsTexto}
Link para acesso: ${link || '(Acesse o sistema)'}`;

    MailApp.sendEmail({
      to: tec.email,
      subject: '[SEMED] Apontamento no Relatório Técnico-Pedagógico – ' + modalidade,
      body: plainText,
      htmlBody: html,
      name: 'Gerência de Ensino 2026'
    });
    return true;
  } catch (err) {
    Logger.log('Erro ao enviar e-mail de observação: ' + err);
    return false;
  }
}

function enviarEmailFinalizacao(modalidade, responsavelNome, responsavelFuncao, appUrlParam) {
  try {
    if (!modalidade) return false;
    const dest = adminEmail();
    if (!dest) return false;
    const rawBase = appUrlParam || appUrl() || URL_PADRAO_SISTEMA || '';
    const base = /^https?:\/\//i.test(rawBase) ? rawBase : '';
    const link = base ? (base + (base.includes('?') ? '&' : '?') + 'admin=1') : '';

    const title = 'Relatório Técnico-Pedagógico 2026 Finalizado';
    const greeting = `Olá, equipe da SEMED.<br>O profissional abaixo concluiu o preenchimento e assinou o Relatório de Acompanhamento Técnico-Pedagógico 2026:`;

    const cards = `
    <tr>
      <td style="padding:20px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EEF5F1" style="padding:16px 20px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:12px;line-height:16px;color:#5B6B64;">Modalidade de Ensino</div>
              <div style="margin-top:2px;font-size:17px;line-height:23px;font-weight:bold;color:#1F5A45;">${escapeHtml(modalidade)}</div>
              
              <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Responsável pelo envio</div>
              <div style="margin-top:2px;font-size:15px;line-height:21px;font-weight:bold;color:#1B2621;">${escapeHtml(responsavelNome || 'Técnico(a)')} (${escapeHtml(responsavelFuncao || 'Gerência de Ensino')})</div>
              
              <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Data de finalização</div>
              <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${quando(new Date())}</div>

              <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Situação</div>
              <div style="margin-top:2px;font-size:14px;line-height:20px;font-weight:bold;color:#2F7A62;">✓ Todas as etapas concluídas e assinadas</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>`;

    const html = emailLayoutBase(title, greeting, cards, 'Abrir painel administrativo', link);
    const plainText = `Relatório Técnico-Pedagógico 2026 Finalizado
Modalidade: ${modalidade}
Responsável: ${responsavelNome || 'Técnico(a)'} (${responsavelFuncao || 'Gerência de Ensino'})
Data: ${quando(new Date())}
Status: Concluído e assinado`;

    MailApp.sendEmail({
      to: dest,
      subject: '[SEMED] Relatório Finalizado – ' + (responsavelNome || modalidade),
      body: plainText,
      htmlBody: html,
      name: 'Gerência de Ensino 2026'
    });
    return true;
  } catch (err) {
    Logger.log('Erro ao enviar e-mail de finalização: ' + err);
    return false;
  }
}

function enviarEmailCorrecao(modalidade, responsavelNome, responsavelFuncao, etapaId, etapaTitulo, appUrlParam) {
  try {
    if (!modalidade) return false;
    const dest = adminEmail();
    if (!dest) return false;
    const rawBase = appUrlParam || appUrl() || URL_PADRAO_SISTEMA || '';
    const base = /^https?:\/\//i.test(rawBase) ? rawBase : '';
    const link = base ? (base + (base.includes('?') ? '&' : '?') + 'admin=1') : '';

    const title = 'Ajuste no Relatório Técnico-Pedagógico enviado para revisão';
    const greeting = `Olá, equipe da SEMED.<br>O profissional abaixo enviou o ajuste solicitado no Relatório Técnico-Pedagógico 2026. Acesse o painel para analisar:`;

    const cards = `
    <tr>
      <td style="padding:20px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EEF5F1" style="padding:14px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:12px;line-height:16px;color:#5B6B64;">Modalidade</div>
              <div style="margin-top:2px;font-size:16px;line-height:22px;font-weight:bold;color:#1F5A45;">${escapeHtml(modalidade)}</div>
              <div style="margin-top:10px;font-size:12px;line-height:16px;color:#5B6B64;">Etapa corrigida</div>
              <div style="margin-top:2px;font-size:15px;line-height:21px;font-weight:bold;color:#1B2621;">${escapeHtml(etapaTitulo || etapaId)}</div>
              <div style="margin-top:10px;font-size:12px;line-height:16px;color:#5B6B64;">Responsável pelo envio</div>
              <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${escapeHtml(responsavelNome || 'Técnico(a)')} (${escapeHtml(responsavelFuncao || 'Gerência de Ensino')})</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>

    <tr>
      <td style="padding:14px 36px 0 36px;">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
          <tr>
            <td width="5" bgcolor="#2B6CB0" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
            <td bgcolor="#EBF8FF" style="padding:16px 18px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
              <div style="font-size:13px;line-height:18px;font-weight:bold;color:#2B6CB0;">Situação da etapa</div>
              <div style="margin-top:6px;font-size:16px;line-height:24px;color:#1A365D;">Aguardando validação da SEMED</div>
              <div style="margin-top:6px;font-size:12px;color:#4A5568;">Enviado em: ${quando(new Date())}</div>
            </td>
          </tr>
        </table>
      </td>
    </tr>`;

    const html = emailLayoutBase(title, greeting, cards, 'Ver e validar no painel', link);
    const plainText = `Ajuste enviado para revisão da SEMED
Modalidade: ${modalidade}
Etapa: ${etapaTitulo || etapaId}
Responsável: ${responsavelNome || 'Técnico(a)'} (${responsavelFuncao || 'Gerência de Ensino'})
Data: ${quando(new Date())}`;

    MailApp.sendEmail({
      to: dest,
      subject: '[SEMED] Correção Enviada – ' + (responsavelNome || modalidade) + ' (' + (etapaTitulo || etapaId) + ')',
      body: plainText,
      htmlBody: html,
      name: 'Gerência de Ensino 2026'
    });
    return true;
  } catch (err) {
    Logger.log('Erro ao enviar e-mail de correção: ' + err);
    return false;
  }
}

function testarEnvioEmail() {
  const emailAdmin = adminEmail() || (typeof Session !== 'undefined' && Session.getActiveUser ? Session.getActiveUser().getEmail() : '');
  const tecComEmail = tecnicos().find(x => x.email);
  const dest = emailAdmin || (tecComEmail ? tecComEmail.email : '');

  if (!dest) {
    Logger.log('Atenção: Nenhum e-mail de destino configurado.');
    return false;
  }

  const link = appUrl() || URL_PADRAO_SISTEMA || '';
  const title = 'Teste de Notificação por E-mail';
  const greeting = 'Olá!<br>Este e-mail confirma que o serviço de envio do <strong>Relatório de Acompanhamento Técnico-Pedagógico 2026 (Gerência de Ensino)</strong> está ativo e configurado com sucesso.';

  const cards = `
  <tr>
    <td style="padding:20px 36px 0 36px;">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
        <tr>
          <td width="5" bgcolor="#3A8266" style="width:5px;font-size:0;line-height:0;border-radius:3px 0 0 3px;">&nbsp;</td>
          <td bgcolor="#EEF5F1" style="padding:16px 20px;font-family:Arial,Helvetica,sans-serif;border-radius:0 8px 8px 0;">
            <div style="font-size:12px;line-height:16px;color:#5B6B64;">Status do serviço</div>
            <div style="margin-top:2px;font-size:16px;line-height:22px;font-weight:bold;color:#1F5A45;">✓ MailApp operacional (Alta Entregabilidade)</div>
            <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Data e hora do teste</div>
            <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${new Date().toLocaleString('pt-BR')}</div>
            <div style="margin-top:12px;font-size:12px;line-height:16px;color:#5B6B64;">Endereço de destino</div>
            <div style="margin-top:2px;font-size:14px;line-height:20px;color:#33413B;">${escapeHtml(dest)}</div>
          </td>
        </tr>
      </table>
    </td>
  </tr>`;

  const html = emailLayoutBase(title, greeting, cards, 'Acessar Relatório Técnico 2026', link, 'Mensagem de teste gerada pelo editor do Apps Script.');
  const plainText = `Teste de Notificação por E-mail – Relatório Técnico-Pedagógico 2026\nDestino: ${dest}\nData: ${new Date().toLocaleString('pt-BR')}\nLink: ${link}`;

  MailApp.sendEmail({
    to: dest,
    subject: 'Relatório Técnico 2026 – Confirmação de Notificações SEMED',
    body: plainText,
    htmlBody: html,
    name: 'Gerência de Ensino 2026'
  });

  Logger.log('Sucesso! E-mail de teste enviado para: ' + dest);
  return true;
}

function getSenhaAdmin() {
  if (_CACHE.senhaAdmin !== undefined) return _CACHE.senhaAdmin;
  const val = PropertiesService.getScriptProperties().getProperty('SENHA_ADMIN');
  _CACHE.senhaAdmin = String(val || '').trim().toLowerCase();
  return _CACHE.senhaAdmin;
}

/* ---------- Roteador principal ---------- */
function roteia(r) {
  const a = String(r.action || ''), cpf = so(r.cpf).padStart(11, '0');
  const cpfRaw = so(r.cpf);
  const modalidade = String(r.modalidade || r.tecnico || r.escola || '').trim();
  if (r.appUrl) gravaAppUrl(r.appUrl);

  if (a.indexOf('admin_') === 0) {
    const s = String(r.senha || '').trim().toLowerCase();
    const esperada = getSenhaAdmin();
    if (!esperada) return { ok: false, erro: 'SENHA_ADMIN não configurada nas Propriedades do script.' };
    if (s !== esperada) return { ok: false, erro: 'Senha incorreta.' };
    return admin(r);
  }
  if (a === 'foto') {
    const s = String(r.senha || '').trim().toLowerCase();
    const esperada = getSenhaAdmin();
    if (!esperada || s !== esperada) { const e = dono(cpfRaw, modalidade); if (e) return { ok: false, erro: e }; }
    return foto(r.id);
  }

  if (a === 'login') return resumo(cpfRaw.length === 11 ? cpf : cpfRaw);

  if (a === 'disponiveis') {
    const minhas = tecnicos().filter(x => x.cpf === cpf).map(x => x.modalidade);
    const disp = modalidades().filter(m => !minhas.includes(m));
    return { ok: true, escolas: disp, modalidades: disp };
  }

  if (a === 'vincular') {
    const nome = String(r.nome || '').trim();
    const email = String(r.email || '').trim().toLowerCase();
    if (cpfRaw.length !== 11) return { ok: false, erro: 'CPF inválido.' };
    if (nome.split(/\s+/).length < 2) return { ok: false, erro: 'Informe seu nome completo.' };
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return { ok: false, erro: 'Informe um e-mail válido para receber notificações da SEMED.' };
    }
    if (!modalidades().includes(modalidade)) {
      return { ok: false, erro: 'Modalidade de ensino não encontrada.' };
    }
    if (findVinculo(cpf, modalidade)) {
      return { ok: false, erro: 'Você já possui um relatório vinculado a esta modalidade.' };
    }
    garantirColunasEntidade(aba('Tecnicos'));
    aba('Tecnicos').appendRow([modalidade, cpf, nome, r.funcao || '', email, new Date()]);
    _CACHE.tecnicos = null;
    return resumo(cpf);
  }

  if (a === 'atualizar_email') {
    const email = String(r.email || '').trim().toLowerCase();
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, erro: 'Informe um e-mail válido.' };
    const x = findVinculo(cpf, modalidade);
    if (!x) return { ok: false, erro: 'Modalidade não vinculada a este CPF.' };
    garantirColunasEntidade(aba('Tecnicos'));
    aba('Tecnicos').getRange(x.row, 5).setValue(email);
    _CACHE.tecnicos = null;
    return { ok: true, email };
  }

  const erro = dono(cpfRaw, modalidade);
  if (erro) return { ok: false, erro };

  if (a === 'load') {
    const d = respostasEntidade(modalidade, cpf);
    const tec = findVinculo(cpf, modalidade);
    return {
      ok: true,
      respostas: d.respostas,
      concluidas: d.concluidas,
      prazo: prazo(),
      encerrado: encerrado(),
      obs: obsEntidade(modalidade, cpf),
      email: tec ? (tec.email || '') : ''
    };
  }
  if (a === 'save') {
    if (!r.etapa) return { ok: false, erro: 'Etapa inválida.' };
    if (encerrado() && !pendente(modalidade, r.etapa, cpf))
      return { ok: false, erro: 'O prazo para edição terminou em ' + br(prazo()) + '. O relatório está disponível apenas para visualização e impressão.' };
    salva(cpf, modalidade, r);

    const tec = findVinculo(cpf, modalidade);
    const respNome = tec ? tec.nome : (r.nome || '');
    const respFunc = tec ? tec.funcao : '';

    if (r.concluida && pendente(modalidade, r.etapa, cpf)) {
      atende(modalidade, r.etapa, cpf);
      enviarEmailCorrecao(modalidade, respNome, respFunc, r.etapa, r.titulo || '', r.appUrl);
    }

    if (r.etapa === 'fim' && r.concluida) {
      enviarEmailFinalizacao(modalidade, respNome, respFunc, r.appUrl);
    }

    return { ok: true };
  }
  if (a === 'upload') {
    if (encerrado() && !pendente(modalidade, 'anexo', cpf)) return { ok: false, erro: 'O prazo para edição terminou.' };
    const blob = Utilities.newBlob(Utilities.base64Decode(r.data), 'image/jpeg', String(modalidade).slice(0, 30) + '_' + cpf.slice(-4) + ' – ' + (r.nome || 'evidencia.jpg'));
    return { ok: true, id: pasta().createFile(blob).getId() };
  }
  return { ok: false, erro: 'Ação inválida.' };
}

function salva(cpf, modalidade, r) {
  const s = aba('Respostas'), d = s.getDataRange().getValues();
  const n = d.findIndex((l, k) => k > 0 && so(l[0]).padStart(11, '0') === cpf && String(l[1]).trim() === modalidade && l[2] === r.etapa);
  const valor = String(r.valor == null ? '' : r.valor).slice(0, 49000);
  const agora = new Date();
  if (n > 0) {
    const concl = !!r.concluida || sim(d[n][6]);
    s.getRange(n + 1, 1, 1, 7).setValues([[cpf, modalidade, r.etapa, r.titulo || '', valor, agora, concl]]);
  } else {
    s.appendRow([cpf, modalidade, r.etapa, r.titulo || '', valor, agora, !!r.concluida]);
  }
}

function atende(modalidade, etapa, cpf) {
  const s = aba('Observacoes'), d = s.getDataRange().getValues();
  const n = d.findIndex((l, k) => k > 0 && String(l[0]).trim() === modalidade && l[1] === etapa && (!cpf || so(l[7]).padStart(11, '0') === cpf));
  if (n > 0) s.getRange(n + 1, 6, 1, 2).setValues([['revisao', hoje()]]);
  _CACHE.obs = null;
}

/* ---------- Painel administrativo ---------- */
function admin(r) {
  const a = r.action;
  const modalidade = String(r.modalidade || r.tecnico || r.escola || '').trim();
  const targetCpf = so(r.targetCpf || r.cpf || '').padStart(11, '0');
  const hasCpf = so(r.targetCpf || r.cpf || '').length === 11;

  if (a === 'admin_resumo') {
    const agg = {}, pend = {}, rev = {};
    aba('Respostas').getDataRange().getValues().slice(1).forEach(l => {
      const c = so(l[0]).padStart(11, '0');
      const m = String(l[1] || '').trim();
      if (!m) return;
      const k = c + '|' + m;
      const g = agg[k] = agg[k] || { c: {}, n: 0, u: null };
      g.n++; if (sim(l[6])) g.c[l[2]] = 1;
      if (l[5] instanceof Date && (!g.u || l[5] > g.u)) g.u = l[5];
    });
    aba('Observacoes').getDataRange().getValues().slice(1).forEach(l => {
      const st = String(l[5] || '');
      const m = String(l[0] || '').trim();
      const c = so(l[7]).padStart(11, '0');
      const k = (so(l[7]) ? c + '|' : '') + m;
      if (st === 'pendente') { pend[k] = (pend[k] || 0) + 1; }
      else if (st === 'revisao' || st === 'atendida') { rev[k] = (rev[k] || 0) + 1; }
    });
    const list = tecnicos().map(x => {
      const k = x.cpf + '|' + x.modalidade;
      const g = agg[k] || { c: {}, n: 0, u: null };
      return {
        escola: x.modalidade,
        modalidade: x.modalidade,
        responsavel: x.nome,
        funcao: x.funcao,
        email: x.email || '',
        cpfFull: x.cpf,
        cpf: x.cpf ? '***.' + x.cpf.slice(3, 6) + '.' + x.cpf.slice(6, 9) + '-**' : '',
        feitas: Object.keys(g.c).length,
        total: r.total || 25,
        fim: !!g.c.fim,
        iniciada: g.n > 0,
        pend: pend[k] || 0,
        rev: rev[k] || 0,
        atualizado: g.u ? quando(g.u) : ''
      };
    });
    const linkedMods = {};
    list.forEach(x => { linkedMods[x.modalidade] = true; });
    modalidades().forEach(m => {
      if (!linkedMods[m]) {
        list.push({
          escola: m,
          modalidade: m,
          responsavel: '',
          funcao: '',
          email: '',
          cpfFull: '',
          cpf: '',
          feitas: 0,
          total: r.total || 25,
          fim: false,
          iniciada: false,
          pend: 0,
          rev: 0,
          atualizado: ''
        });
      }
    });
    return {
      ok: true,
      prazo: prazo(),
      emailAdmin: adminEmail(),
      modalidades: modalidades(),
      escolas: list
    };
  }
  if (a === 'admin_relatorio') {
    const cpfUse = hasCpf ? targetCpf : '';
    const d = respostasEntidade(modalidade, cpfUse);
    const tecObj = cpfUse ? findVinculo(cpfUse, modalidade) : tecnicos().find(x => x.modalidade === modalidade);
    return {
      ok: true,
      respostas: d.respostas,
      concluidas: d.concluidas,
      obs: obsEntidade(modalidade, cpfUse),
      email: tecObj ? (tecObj.email || '') : '',
      responsavel: tecObj ? (tecObj.nome || '') : ''
    };
  }
  if (a === 'admin_add') {
    const n = modalidade;
    if (n.length < 3) return { ok: false, erro: 'Informe o nome da modalidade.' };
    if (modalidades().some(x => x.toLowerCase() === n.toLowerCase())) return { ok: false, erro: 'Esta modalidade já está cadastrada.' };
    aba('Modalidades').appendRow([n]);
    _CACHE.modalidades = null;
    return { ok: true };
  }
  if (a === 'admin_liberar') {
    const x = hasCpf ? findVinculo(targetCpf, modalidade) : tecnicos().find(y => y.modalidade === modalidade);
    if (x) aba('Tecnicos').deleteRow(x.row);
    _CACHE.tecnicos = null;
    return { ok: true };
  }
  if (a === 'admin_excluir') {
    if (hasCpf) {
      const x = findVinculo(targetCpf, modalidade);
      if (x) aba('Tecnicos').deleteRow(x.row);
      _CACHE.tecnicos = null;
    } else {
      const sm = aba('Modalidades'), dm = sm.getDataRange().getValues();
      const idx = dm.findIndex((l, k) => k > 0 && String(l[0] || '').trim() === modalidade);
      if (idx > 0) sm.deleteRow(idx + 1);
      _CACHE.modalidades = null;
    }
    return { ok: true };
  }
  if (a === 'admin_prazo') {
    const p = String(r.prazo || '');
    if (p && !/^\d{4}-\d{2}-\d{2}$/.test(p)) return { ok: false, erro: 'Data inválida.' };
    gravaPrazo(p);
    return { ok: true, prazo: p };
  }
  if (a === 'admin_email') {
    const em = String(r.email || '').trim().toLowerCase();
    if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) return { ok: false, erro: 'Informe um e-mail válido.' };
    gravaAdminEmail(em);
    return { ok: true, email: em };
  }
  if (a === 'admin_set_email') {
    const em = String(r.email || '').trim().toLowerCase();
    if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) return { ok: false, erro: 'Informe um e-mail válido.' };
    const x = hasCpf ? findVinculo(targetCpf, modalidade) : tecnicos().find(y => y.modalidade === modalidade);
    if (!x) return { ok: false, erro: 'Vínculo não encontrado.' };
    garantirColunasEntidade(aba('Tecnicos'));
    aba('Tecnicos').getRange(x.row, 5).setValue(em);
    _CACHE.tecnicos = null;
    return { ok: true, email: em };
  }
  if (a === 'admin_obs') {
    const x = hasCpf ? findVinculo(targetCpf, modalidade) : tecnicos().find(y => y.modalidade === modalidade);
    if (!x) return { ok: false, erro: 'Vínculo não encontrado.' };
    const texto = String(r.texto || '').trim().slice(0, 4000);
    const s = aba('Observacoes'), d = s.getDataRange().getValues();
    const n = d.findIndex((l, k) => k > 0 && String(l[0]).trim() === modalidade && l[1] === r.etapa && so(l[7]).padStart(11, '0') === x.cpf);
    _CACHE.obs = null;
    if (!texto) { if (n > 0) s.deleteRow(n + 1); return { ok: true }; }
    const linha = [modalidade, r.etapa, r.titulo || '', texto, hoje(), 'pendente', '', x.cpf];
    if (n > 0) s.getRange(n + 1, 1, 1, 8).setValues([linha]); else s.appendRow(linha);
    
    const enviado = enviarEmailObservacao(modalidade, x.cpf, r.etapa, r.titulo || '', texto, r.appUrl);
    return { ok: true, emailEnviado: enviado };
  }
  if (a === 'admin_aprovar') {
    const s = aba('Observacoes'), d = s.getDataRange().getValues();
    const n = d.findIndex((l, k) => k > 0 && String(l[0]).trim() === modalidade && l[1] === r.etapa && (!hasCpf || so(l[7]).padStart(11, '0') === targetCpf));
    _CACHE.obs = null;
    if (n > 0) s.getRange(n + 1, 6, 1, 2).setValues([['aprovada', hoje()]]);
    return { ok: true };
  }
  return { ok: false, erro: 'Ação inválida.' };
}

/* ---------- Fotos no Google Drive ---------- */
function pasta() {
  const it = DriveApp.getFoldersByName(PASTA_FOTOS);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PASTA_FOTOS);
}
function foto(id) {
  const f = DriveApp.getFileById(id), pid = pasta().getId(), p = f.getParents();
  let dentro = false;
  while (p.hasNext()) if (p.next().getId() === pid) dentro = true;
  if (!dentro) return { ok: false, erro: 'Arquivo não permitido.' };
  return { ok: true, data: 'data:' + (f.getMimeType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(f.getBlob().getBytes()) };
}
