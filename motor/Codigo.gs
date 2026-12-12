/**
 * ORGANIZADOR DE BOLETOS — Google Apps Script
 * --------------------------------------------
 * Lê o seu Gmail pela API oficial do Google, encontra os boletos dos
 * fornecedores cadastrados na aba "Fornecedores", extrai valor, vencimento
 * e linha digitável (do corpo do e-mail ou do PDF anexo) e registra tudo
 * na aba "Contas". Todo dia envia um e-mail de alerta com o que está
 * vencendo e, se quiser, cria um lembrete no Google Agenda.
 *
 * Nada é pago automaticamente: a ferramenta apenas lê e organiza.
 */

// ===================== CONFIGURAÇÕES =====================
const CONFIG = {
  DIAS_ALERTA: 5,              // avisar contas que vencem nos próximos X dias
  BUSCAR_ULTIMOS_DIAS: 45,     // olhar e-mails recebidos nos últimos X dias
  HORARIOS_BUSCA: [7, 12, 18], // horários das buscas automáticas (0-23); pode pôr quantos quiser
  HORA_ALERTA: 8,              // hora do e-mail de alerta diário (0-23)
  CRIAR_EVENTO_AGENDA: true,   // criar lembrete no Google Agenda no dia do vencimento
  LER_PDF_ANEXO: true,         // ler o PDF quando o corpo do e-mail não tiver os dados

  // SÓ NAS CONTAS EXTRAS: cole entre as aspas o link da planilha principal.
  // Na conta principal (onde a planilha foi criada), deixe vazio.
  PLANILHA_PRINCIPAL: ''
};

// Fornecedores iniciais (depois você edita direto na aba "Fornecedores")
const FORNECEDORES_INICIAIS = []; // cada pessoa cadastra as próprias empresas no app

const ABA_CONTAS = 'Contas';
const ABA_FORN = 'Fornecedores';
const CAB_CONTAS = ['Fornecedor', 'Recebido em', 'Vencimento', 'Valor', 'Linha digitável',
                    'Status', 'Assunto', 'Link do e-mail', 'Origem dos dados', 'ID',
                    'Pix copia e cola', 'Observação', 'Conta que recebeu', 'Pago em'];
const CAB_FORN = ['Nome', 'E-mail do remetente', 'Palavra no assunto (opcional)',
                  'Dia fixo de vencimento (opcional)'];

// ===================== MENU =====================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 Boletos')
    .addItem('1. Instalar (autorizar e configurar)', 'configurar')
    .addItem('2. Criar ou alterar meu login', 'abrirCriarLogin')
    .addItem('3. Ativar meu acesso (código de convite)', 'ativarComConvite')
    .addSeparator()
    .addItem('Buscar boletos agora', 'buscarBoletos')
    .addItem('Enviar alerta agora', 'enviarAlerta')
    .addItem('Sair de todos os aparelhos', 'sairDeTodosOsAparelhos')
    .addToUi();
}

// ===================== CONFIGURAÇÃO INICIAL =====================
function configurar() {
  const ss = planilha();

  // Aba Fornecedores
  let forn = ss.getSheetByName(ABA_FORN);
  if (!forn) {
    forn = ss.insertSheet(ABA_FORN);
    forn.getRange(1, 1, 1, CAB_FORN.length).setValues([CAB_FORN]).setFontWeight('bold');
    if (FORNECEDORES_INICIAIS.length)
      forn.getRange(2, 1, FORNECEDORES_INICIAIS.length, 4).setValues(FORNECEDORES_INICIAIS);
    forn.setFrozenRows(1);
    forn.autoResizeColumns(1, 4);
  }

  // Aba Contas
  let contas = ss.getSheetByName(ABA_CONTAS);
  if (!contas) contas = ss.insertSheet(ABA_CONTAS, 0);
  contas.getRange(1, 1, 1, CAB_CONTAS.length).setValues([CAB_CONTAS])
        .setFontWeight('bold').setBackground('#1f3b5c').setFontColor('#ffffff');
  contas.setFrozenRows(1);
  contas.getRange('B2:C').setNumberFormat('dd/mm/yyyy');
  contas.getRange('D2:D').setNumberFormat('"R$" #,##0.00');
  contas.getRange('E2:E').setNumberFormat('@');
  contas.getRange('F2:F').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['A pagar', 'Pago'], true).build());
  contas.hideColumns(10); // coluna ID (controle interno)

  // Cores: vencido = vermelho, vence em breve = amarelo, pago = verde
  const area = contas.getRange('A2:I');
  contas.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$F2="Pago"')
      .setBackground('#d9f2d9').setRanges([area]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2="A pagar";$C2<>"";$C2<TODAY())')
      .setBackground('#f8d0d0').setRanges([area]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($F2="A pagar";$C2<>"";$C2-TODAY()<=' + CONFIG.DIAS_ALERTA + ')')
      .setBackground('#fff2c2').setRanges([area]).build()
  ]);

  const padrao = ss.getSheetByName('Página1') || ss.getSheetByName('Sheet1');
  if (padrao && ss.getSheets().length > 2) ss.deleteSheet(padrao);

  // Agendamentos automáticos (recria para não duplicar)
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  CONFIG.HORARIOS_BUSCA.forEach(h =>
    ScriptApp.newTrigger('buscarBoletos').timeBased().everyDays(1).atHour(h).create());
  ScriptApp.newTrigger('enviarAlerta').timeBased().everyDays(1).atHour(CONFIG.HORA_ALERTA).create();

  buscarBoletos();
  try { SpreadsheetApp.getActive().toast(
    'Pronto! Buscas às ' + CONFIG.HORARIOS_BUSCA.join('h, ') + 'h e alerta às ' + CONFIG.HORA_ALERTA + 'h.',
    'Boletos', 8); } catch (e) {}
}

// Planilha usada pela ferramenta (funciona no menu, nos agendamentos e no app web)
function planilha() {
  if (CONFIG.PLANILHA_PRINCIPAL) {
    const ref = String(CONFIG.PLANILHA_PRINCIPAL).trim();
    return /^https?:/.test(ref) ? SpreadsheetApp.openByUrl(ref) : SpreadsheetApp.openById(ref);
  }
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) { props.setProperty('PLANILHA_ID', ss.getId()); return ss; }
  const id = props.getProperty('PLANILHA_ID');
  if (!id) throw new Error('Abra a planilha e rode "configurar" uma vez.');
  return SpreadsheetApp.openById(id);
}

// ===================== APP WEB (visual estilo aplicativo) =====================
function doGet(e) {
  // A página antiga só abre para o dono. Na implantação pública (usada pelo app do GitHub)
  // quem acessa sem login cai aqui e não vê nada.
  if (!ehDono()) {
    return ContentService.createTextOutput('Acesso restrito. Use o app Meus Boletos.')
      .setMimeType(ContentService.MimeType.TEXT);
  }
  const p = (e && e.parameter) || {};
  let msg = '';
  let pdfs = null;

  // Evita repetir uma ação se a página for recarregada (F5) com o mesmo endereço
  const cache = CacheService.getUserCache();
  if (p.acao && p.n) {
    if (cache.get('acao_' + p.n)) p.acao = '';
    else cache.put('acao_' + p.n, '1', 21600);
  }

  try {
    if (p.acao === 'adicionar') {
      adicionarManual({ fornecedor: p.forn, obs: p.obs, vencimento: p.venc,
                        valor: p.val === '' || p.val == null ? null : Number(p.val), linha: p.linha, pix: p.pix });
      msg = 'Boleto adicionado';
    } else if (p.acao === 'pix' && p.id) {
      atualizarConta(p.id, { pix: p.pix });
      msg = 'Pix salvo';
    } else if (p.acao === 'addforn') {
      msg = adicionarFornecedor({ nome: p.nome, email: p.email, assunto: p.assunto, dia: p.dia }).msg;
    } else if (p.acao === 'delforn' && p.email) {
      msg = removerFornecedor(p.email, p.assunto).msg;
    } else if (p.acao === 'excluir' && p.id) {
      excluirConta(p.id);
      msg = 'Conta excluída';
    } else if (p.acao === 'lerpix' && p.id) {
      pdfs = { id: p.id, arquivos: getPdfs(p.id) };
    } else if (p.acao === 'status' && p.id) {
      atualizarConta(p.id, { status: p.valor === 'Pago' ? 'Pago' : 'A pagar' });
      msg = p.valor === 'Pago' ? 'Marcado como pago' : 'Voltou para "a pagar"';
    } else if (p.acao === 'editar' && p.id) {
      const campos = { vencimento: p.venc || '', valor: p.val === '' || p.val == null ? null : Number(p.val) };
      if (p.obs !== undefined) campos.obs = p.obs;
      atualizarConta(p.id, campos);
      msg = 'Alterações salvas';
    } else if (p.acao === 'buscar') {
      const n = buscarBoletos();
      msg = n > 0 ? n + ' boleto(s) novo(s)' : 'Nenhum boleto novo';
    }
  } catch (err) { msg = 'Erro: ' + err.message; }

  let dados = [], erro = '';
  try { dados = getContas(); } catch (err) { erro = err.message; }

  const json = v => JSON.stringify(v).replace(/</g, '\\u003c');
  const t = HtmlService.createTemplateFromFile('Pagina');
  t.dadosJson = json(dados);
  t.erroJson = json(erro);
  t.msgJson = json(msg);
  t.urlJson = json(ScriptApp.getService().getUrl() || '');
  t.pdfsJson = json(pdfs);
  let forns = [];
  try { forns = getFornecedores(); } catch (err) {}
  t.fornJson = json(forns);
  let caixas = [];
  try { caixas = getCaixas(); } catch (err) {}
  t.caixasJson = json(caixas);
  return t.evaluate()
    .setTitle('Meus Boletos')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function getContas() {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  if (!contas || contas.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  const fmt = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  const emailDe = {};
  getFornecedores().forEach(f => { if (!emailDe[f.nome]) emailDe[f.nome] = f.email; });
  return contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).getValues()
    .filter(r => r[9] && (r[0] || r[1] instanceof Date || r[3] !== '' || r[8]))
    .map(r => ({
      fornecedor: String(r[0]), recebido: fmt(r[1]), vencimento: fmt(r[2]),
      valor: typeof r[3] === 'number' ? r[3] : null, linha: String(r[4] || ''),
      status: String(r[5] || 'A pagar'), assunto: String(r[6] || ''), link: String(r[7] || ''),
      origem: String(r[8] || ''), id: String(r[9]),
      pix: String(r[10] || ''), obs: String(r[11] || ''),
      remetente: /^manual-/.test(String(r[9])) ? '' : (emailDe[String(r[0])] || ''),
      conta: String(r[12] || ''),
      pagoEm: fmt(r[13]),
      pagoVia: (String(r[11] || '').match(/via ([^·]+)\s*$/) || ['', ''])[1].trim() ||
               (/confirmado pelo Asaas/.test(r[11]) ? 'Asaas' : ''),
      pagoPelo: (String(r[11] || '').match(/pago pelo (.+?) em \d/) || ['', ''])[1]
    }));
}

function garantirCabecalho(contas) {
  const atual = contas.getRange(1, 1, 1, CAB_CONTAS.length).getValues()[0];
  if (atual.join('|') !== CAB_CONTAS.join('|')) {
    contas.getRange(1, 1, 1, CAB_CONTAS.length).setValues([CAB_CONTAS])
          .setFontWeight('bold').setBackground('#1f3b5c').setFontColor('#ffffff');
    contas.getRange('K2:M').setNumberFormat('@');
    contas.getRange('N2:N').setNumberFormat('dd/mm/yyyy');
  }
}

function linhaDaConta(contas, id) {
  if (contas.getLastRow() < 2) return -1;
  const ids = contas.getRange(2, 10, contas.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  return i < 0 ? -1 : i + 2;
}

// ===================== VÁRIAS CONTAS DE E-MAIL =====================
// Cada conta Gmail extra roda uma cópia deste script, que busca os boletos
// na própria caixa e grava na mesma planilha da conta principal.
const ABA_CAIXAS = 'Contas conectadas';

function minhaConta() {
  try { return Session.getEffectiveUser().getEmail().toLowerCase(); } catch (e) { return ''; }
}

// Rodar UMA vez em cada conta extra (depois de colar o link em PLANILHA_PRINCIPAL)
function configurarContaExtra() {
  if (!CONFIG.PLANILHA_PRINCIPAL) throw new Error('Cole o link da planilha principal em PLANILHA_PRINCIPAL, no topo do código.');
  const ss = planilha(); // testa o acesso à planilha
  if (!ss.getSheetByName(ABA_CONTAS)) throw new Error('A planilha informada não tem a aba "Contas". Confira o link.');
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  // Contas extras buscam meia hora antes da principal, para o alerta já incluir tudo
  CONFIG.HORARIOS_BUSCA.forEach(h =>
    ScriptApp.newTrigger('buscarBoletos').timeBased().everyDays(1)
      .atHour(Math.max(0, h - 1)).nearMinute(30).create());
  const n = buscarBoletos();
  console.log('Conta ' + minhaConta() + ' conectada. ' + n + ' boleto(s) encontrado(s). Buscas automáticas por volta de ' +
              CONFIG.HORARIOS_BUSCA.map(h => Math.max(0, h - 1) + 'h30').join(', ') + '.');
}

function registrarCaixa(encontrados) {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_CAIXAS);
  if (!aba) {
    aba = ss.insertSheet(ABA_CAIXAS);
    aba.getRange(1, 1, 1, 4).setValues([['Conta', 'Tipo', 'Última busca', 'Boletos novos na última busca']])
       .setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  const conta = minhaConta();
  const tipo = CONFIG.PLANILHA_PRINCIPAL ? 'extra' : 'principal';
  const n = aba.getLastRow() - 1;
  const lista = n > 0 ? aba.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).toLowerCase()) : [];
  const i = lista.indexOf(conta);
  const linha = [conta, tipo, new Date(), encontrados];
  if (i >= 0) aba.getRange(i + 2, 1, 1, 4).setValues([linha]); else aba.appendRow(linha);
}

function getCaixas() {
  const aba = planilha().getSheetByName(ABA_CAIXAS);
  if (!aba || aba.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  return aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues().filter(r => r[0]).map(r => ({
    conta: String(r[0]), tipo: String(r[1]),
    ultima: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, "dd/MM 'às' HH:mm") : '',
    novos: r[3]
  }));
}

// ===================== CONTA DE E-MAIL QUE RECEBEU =====================
// Descobre em qual caixa de e-mail sua o boleto chegou.
// 1) Se veio por encaminhamento automático do Gmail, usa a conta que encaminhou.
// 2) Senão, usa o destinatário do e-mail (a conta principal, se estiver entre eles).
function contaDestino(msg) {
  const emails = txt => (String(txt || '').match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/g) || []).map(e => e.toLowerCase());
  let principal = '';
  try { principal = Session.getEffectiveUser().getEmail().toLowerCase(); } catch (e) {}
  try {
    const fwd = emails(msg.getHeader('X-Forwarded-For')).filter(e => e !== principal);
    if (fwd.length) return fwd[0];
  } catch (e) {}
  const dest = emails(msg.getTo()).concat(emails(msg.getCc()));
  if (principal && dest.indexOf(principal) >= 0) return principal;
  return dest[0] || principal;
}

// Completa a coluna "Conta que recebeu" dos boletos lidos antes desta versão
function preencherContaAntigas(contas) {
  const n = contas.getLastRow() - 1;
  if (n < 1) return;
  const vals = contas.getRange(2, 10, n, 4).getValues(); // ID .. Conta
  let feitos = 0, tentativas = 0;
  vals.forEach((r, i) => {
    if (feitos >= 40 || tentativas >= 60 || r[3] || !r[0] || /^manual-/.test(String(r[0]))) return;
    tentativas++;
    try {
      contas.getRange(i + 2, 13).setValue(contaDestino(GmailApp.getMessageById(String(r[0]))));
      feitos++;
    } catch (e) {}
  });
}

// ===================== EMPRESAS (fornecedores) =====================
function getFornecedores() {
  const forn = planilha().getSheetByName(ABA_FORN);
  if (!forn || forn.getLastRow() < 2) return [];
  return forn.getRange(2, 1, forn.getLastRow() - 1, 4).getValues()
    .filter(r => r[0] && r[1])
    .map(r => ({ nome: String(r[0]), email: String(r[1]).trim(), assunto: String(r[2] || ''),
                 dia: r[3] === '' ? '' : String(r[3]) }));
}

function estado(msg) {
  let caixas = [];
  try { caixas = getCaixas(); } catch (e) {}
  let sugestoes = [];
  try { sugestoes = getSugestoes(); } catch (e) {}
  const contas = getContas();
  let esperadas = [];
  try { esperadas = analisarPadroes(contas); } catch (e) { console.warn('Padrões: ' + e); }
  return { contas: contas, fornecedores: getFornecedores(), caixas: caixas, sugestoes: sugestoes,
           esperadas: esperadas, empresas: lerConfigEmpresas(), fixas: getFixas(),
           comprovantes: getRemetentesComprovante(), nibo: niboStatus(), podeConvidar: souCentral(), msg: msg || '' };
}

function adicionarFornecedor(f) {
  const nome = String(f.nome || '').trim();
  const email = String(f.email || '').trim().toLowerCase();
  const assunto = String(f.assunto || '').trim();
  const dia = String(f.dia || '').trim();
  if (!nome) throw new Error('Informe o nome da empresa.');
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('E-mail do remetente inválido.');
  if (dia && !(Number(dia) >= 1 && Number(dia) <= 31)) throw new Error('Dia de vencimento deve ser de 1 a 31.');

  const forn = planilha().getSheetByName(ABA_FORN);
  const existe = getFornecedores().some(x => x.email.toLowerCase() === email && x.assunto.toLowerCase() === assunto.toLowerCase());
  if (!existe) forn.appendRow([nome, email, assunto, dia ? Number(dia) : '']);
  const novos = buscarBoletos();
  return estado((existe ? 'Essa empresa já estava cadastrada' : nome + ' cadastrada') +
                ' · ' + (novos > 0 ? novos + ' boleto(s) encontrado(s)' : 'nenhum boleto nos últimos ' + CONFIG.BUSCAR_ULTIMOS_DIAS + ' dias'));
}

function removerFornecedor(email, assunto) {
  const forn = planilha().getSheetByName(ABA_FORN);
  const alvoE = String(email || '').trim().toLowerCase(), alvoA = String(assunto || '').trim().toLowerCase();
  for (let l = forn.getLastRow(); l >= 2; l--) {
    const r = forn.getRange(l, 1, 1, 3).getValues()[0];
    if (String(r[1]).trim().toLowerCase() === alvoE && String(r[2] || '').trim().toLowerCase() === alvoA) forn.deleteRow(l);
  }
  return estado('Empresa removida (os boletos que já estão na lista continuam)');
}

// Inclusão manual (boleto que não chegou por e-mail)
function adicionarManual(c) {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  garantirCabecalho(contas);
  const nome = String(c.fornecedor || '').trim();
  if (!nome) throw new Error('Informe a que o boleto se refere.');

  const digitos = String(c.linha || '').replace(/\D/g, '');
  let linha = String(c.linha || '').trim();
  let dadosLinha = { valor: null, vencimento: null };
  if (digitos.length === 44 && digitos[0] !== '8') {
    const l = barrasParaLinha(digitos);
    if (l) { linha = formatarLinha47(l); dadosLinha = extrairDados(l); }
  } else if (digitos.length >= 47) {
    const d = extrairDados(digitos);
    if (d.linha) { linha = d.linha; dadosLinha = d; }
  }

  const p = String(c.vencimento || '').split('-');
  const venc = p.length === 3 ? new Date(+p[0], +p[1] - 1, +p[2]) : dadosLinha.vencimento;
  const valor = c.valor != null && !isNaN(c.valor) ? Number(c.valor) : dadosLinha.valor;
  const pix = pixValido(String(c.pix || '').trim()) ? String(c.pix).trim() : '';
  const id = 'manual-' + Date.now();

  contas.appendRow([nome, new Date(), venc || '', valor || '', linha, 'A pagar', 'Adicionado no app', '',
                    'adicionado manualmente', id, pix, String(c.obs || ''), '', '']);
  const n = contas.getLastRow() - 1;
  if (n > 1) contas.getRange(2, 1, n, CAB_CONTAS.length).sort({ column: 3, ascending: true });
  if (CONFIG.CRIAR_EVENTO_AGENDA && venc) criarLembrete(nome, { vencimento: venc, valor: valor, linha: linha });
  return getContas();
}

function excluirConta(id) {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  const l = linhaDaConta(contas, id);
  if (l < 0) throw new Error('Conta não encontrada.');
  arquivarIds([String(id)]); // não volta a ser importado na próxima busca
  contas.deleteRow(l);
  return getContas();
}

// PDFs anexos do e-mail, para o app ler o QR Code do Pix no navegador
function getPdfs(id) {
  if (!id || /^manual-/.test(id)) return [];
  if (String(id).indexOf('nibo-') === 0) return niboPdf(id);
  let msg;
  try { msg = GmailApp.getMessageById(id); }
  catch (e) { throw new Error('Esse boleto chegou em outra conta de e-mail. Abra o e-mail nela e use "Colar Pix".'); }
  const peso = n => /boleto/i.test(n) ? 0 : /fatura/i.test(n) ? 1 : 2;
  return msg.getAttachments()
    .filter(a => a.getContentType() === 'application/pdf' || /\.pdf$/i.test(a.getName()))
    .sort((a, b) => peso(a.getName()) - peso(b.getName()))
    .slice(0, 3)
    .map(a => ({ nome: a.getName(), b64: Utilities.base64Encode(a.getBytes()) }));
}

function atualizarConta(id, campos) {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  garantirCabecalho(contas);
  const linha = linhaDaConta(contas, id);
  if (linha < 0) throw new Error('Conta não encontrada.');
  if (campos.pix !== undefined) {
    const pix = String(campos.pix || '').trim();
    if (pix && !pixValido(pix)) throw new Error('Código Pix inválido.');
    contas.getRange(linha, 11).setValue(pix);
  }
  if (campos.obs !== undefined) contas.getRange(linha, 12).setValue(String(campos.obs || ''));
  if (campos.status) {
    contas.getRange(linha, 6).setValue(campos.status);
    contas.getRange(linha, 14).setValue(campos.status === 'Pago' ? new Date() : ''); // data em que foi marcado pago
    if (String(id).indexOf('nibo-') === 0) niboAvisarPagamento(id, campos.status === 'Pago');
  }
  if (campos.vencimento !== undefined) {
    const p = String(campos.vencimento).split('-');
    contas.getRange(linha, 3).setValue(p.length === 3 ? new Date(+p[0], +p[1] - 1, +p[2]) : '');
  }
  if (campos.valor !== undefined) contas.getRange(linha, 4).setValue(campos.valor === null ? '' : Number(campos.valor));
  return getContas();
}

// ===================== API PARA O APP DO GITHUB =====================
// O app (página no GitHub Pages) conversa com este script por POST.
// 1) {acao:'login', email, senha}  -> devolve um token de sessão
// 2) {token, fn, args}             -> executa uma das funções permitidas
const FUNCOES_API = {
  estado:              () => estado(''),
  buscarAgora:         () => { const n = buscarBoletos(); return estado(n > 0 ? n + ' boleto(s) novo(s)' : 'Nenhum boleto novo'); },
  atualizarConta:      (id, campos) => { atualizarConta(id, campos); return estado(''); },
  adicionarManual:     (c) => { adicionarManual(c); return estado(''); },
  excluirConta:        (id) => { excluirConta(id); return estado(''); },
  getPdfs:             (id) => getPdfs(id),
  adicionarFornecedor: (f) => adicionarFornecedor(f),
  removerFornecedor:   (email, assunto) => removerFornecedor(email, assunto),
  aceitarSugestao:     (id, nome) => aceitarSugestao(id, nome),
  ignorarSugestao:     (id) => ignorarSugestao(id),
  getXmls:             () => getXmls(),
  dispensarEsperada:   (chave, mes) => { dispensarEsperada(chave, mes); return estado(''); },
  definirEmpresa:      (nome, cfg) => { definirEmpresa(nome, cfg); return estado(''); },
  adicionarFixa:       (f) => { adicionarFixa(f); return estado(''); },
  pararFixa:           (id) => { pararFixa(id); return estado(''); },
  getXml:              (id) => getXml(id),
  marcarXmlLancado:    (id, sim) => { marcarXml(id, 18, sim ? new Date() : ''); return getXmls(); },
  getComprovantes:     () => getRemetentesComprovante(),
  adicionarComprovante:(r) => { adicionarRemetenteComprovante(r); return getRemetentesComprovante(); },
  removerComprovante:  (email) => { removerRemetenteComprovante(email); return getRemetentesComprovante(); },
  listarIntegracoes:   () => listarIntegracoes(),
  renomearEmpresa:     (antigo, novo) => { renomearEmpresa(antigo, novo); return estado(''); },
  listarConvites:      () => listarConvites(),
  criarConvite:        (nome) => criarConvite(nome),
  cancelarConvite:     (id) => { cancelarConvite(id); return listarConvites(); },
  niboIniciar:         () => niboIniciar(),
  niboConcluir:        (code, state) => niboConcluir(code, state),
  niboSincronizarAgora: () => { const r = niboSincronizar(true); return estado(r.msg); },
  niboDesconectar:     () => { niboDesconectar(); return estado('Nibo desconectado'); },
  criarChaveIntegracao:(nome) => criarChaveIntegracao(nome),
  revogarChaveIntegracao: (id) => { revogarChaveIntegracao(id); return listarIntegracoes(); },
  buscarXmlsAgora:     () => { const n = buscarXmlsComTrava(XML_DIAS_INICIO); const u = ULTIMA_BUSCA_NOTAS;
                               const p = []; if (u.xml) p.push(u.xml + ' XML(s) novo(s)'); if (u.nfse) p.push(u.nfse + ' NFS-e nova(s)');
                               return { xmls: getXmls(), msg: n > 0 ? p.join(' e ') : 'Nenhuma nota nova' }; },
  marcarXmlBaixado:    (id) => { marcarXml(id, 17, new Date()); return getXmls(); }
};
const DIAS_SESSAO = 180;
const MAX_TENTATIVAS = 5;

function doPost(e) {
  let resposta, req = {};
  try {
    const bruto = (e && e.postData && e.postData.contents) || '{}';
    try { req = JSON.parse(bruto); }
    catch (x) { registrarIntegracao('?', 'pedido inválido', '', 'erro: o corpo não é JSON (' + String(bruto).slice(0, 60) + ')'); throw x; }
    if (req.acao === 'integracao') {
      resposta = { ok: true, dados: atenderIntegracao(req) };
    } else if (req.acao === 'convite') {
      resposta = { ok: true, dados: atenderConvite(req) };
    } else if (req.acao === 'diretorio') {
      resposta = { ok: true, dados: atenderDiretorio(req) };
    } else if (req.acao === 'login') {
      resposta = { ok: true, dados: fazerLogin(req.email, req.senha, req.aparelho) };
    } else if (req.acao === 'trocarSenha') {
      resposta = { ok: true, dados: trocarSenha(req.email, req.senha, req.novaSenha, req.aparelho) };
    } else if (req.acao === 'esqueci') {
      resposta = { ok: true, dados: enviarCodigoSenha(req.email) };
    } else if (req.acao === 'redefinir') {
      resposta = { ok: true, dados: redefinirSenha(req.email, req.codigo, req.novaSenha, req.aparelho) };
    } else {
      const sessao = validarSessao(req.token);
      if (!sessao) {
        // pedido sem sessão válida: registra (sem dados sensíveis) para ajudar a descobrir integrações mal configuradas
        registrarIntegracao(req.programa || '?', String(req.acao || req.fn || '(sem ação)'), Object.keys(req).join(','),
          'recusado: ' + (req.token ? 'sessão inválida ou expirada' : 'sem token e sem chave de integração'));
        resposta = { ok: false, erro: 'sessao', mensagem: 'Sua sessão expirou. Entre novamente.' };
      } else if (req.fn === 'sair') {
        encerrarSessao(req.token);
        resposta = { ok: true, dados: true };
      } else {
        const fn = FUNCOES_API[req.fn];
        if (!fn) throw new Error('Função não permitida.');
        resposta = { ok: true, dados: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
      }
    }
  } catch (err) {
    resposta = { ok: false, erro: err.codigo || 'falha', mensagem: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(resposta)).setMimeType(ContentService.MimeType.JSON);
}

// ===================== INTEGRAÇÃO COM OUTROS PROGRAMAS (ex.: RH Firme) =====================
// O outro programa usa uma CHAVE própria (criada no app, em Empresas → Integrações), não a senha do app.
// Pedido (POST, corpo JSON, Content-Type text/plain):
//   { "acao":"integracao", "chave":"...", "programa":"RH Firme", "op":"marcarPago",
//     "fornecedor":"Nome", "valor":1500.00, "vencimento":"2026-11-30", "data":"2026-11-19", "id":"(opcional)",
//     "criarSeNaoExistir": true }
// Operações: "teste", "listar", "marcarPago", "desmarcarPago".
const ABA_INTEG = 'Integrações';
function lerChavesIntegracao() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('INTEGRACAO_CHAVES') || '[]');
}
function gravarChavesIntegracao(l) { PropertiesService.getScriptProperties().setProperty('INTEGRACAO_CHAVES', JSON.stringify(l)); }
function criarChaveIntegracao(nome) {
  nome = String(nome || '').trim().slice(0, 40) || 'Outro programa';
  const chave = 'cb_' + gerarAleatorio(32);
  const l = lerChavesIntegracao();
  l.push({ id: gerarAleatorio(8), nome: nome, hash: sha256(chave), criada: Date.now(), uso: 0 });
  gravarChavesIntegracao(l);
  return { nome: nome, chave: chave };   // a chave só é mostrada agora; depois fica só o "hash"
}
function revogarChaveIntegracao(id) { gravarChavesIntegracao(lerChavesIntegracao().filter(k => k.id !== id)); }
function listarIntegracoes() {
  const tz = Session.getScriptTimeZone();
  const chaves = lerChavesIntegracao().map(k => ({ id: k.id, nome: k.nome,
    criada: Utilities.formatDate(new Date(k.criada), tz, 'dd/MM/yyyy'),
    uso: k.uso ? Utilities.formatDate(new Date(k.uso), tz, 'dd/MM HH:mm') : '' }));
  const aba = planilha().getSheetByName(ABA_INTEG);
  let log = [];
  if (aba && aba.getLastRow() > 1) {
    const n = Math.min(15, aba.getLastRow() - 1);
    log = aba.getRange(aba.getLastRow() - n + 1, 1, n, 5).getValues().reverse().map(r => ({
      quando: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM HH:mm') : '', programa: String(r[1]),
      op: String(r[2]), dados: String(r[3]), resultado: String(r[4]) }));
  }
  return { chaves: chaves, log: log, url: ScriptApp.getService().getUrl() };
}
function registrarIntegracao(programa, op, dados, resultado) {
  try {
    const ss = planilha();
    let aba = ss.getSheetByName(ABA_INTEG);
    if (!aba) {
      aba = ss.insertSheet(ABA_INTEG);
      aba.getRange(1, 1, 1, 5).setValues([['Quando', 'Programa', 'Operação', 'Dados', 'Resultado']]).setFontWeight('bold');
      aba.setFrozenRows(1);
    }
    aba.appendRow([new Date(), String(programa).slice(0, 40), String(op).slice(0, 40), String(dados).slice(0, 200), String(resultado).slice(0, 300)]);
    if (aba.getLastRow() > 501) aba.deleteRows(2, aba.getLastRow() - 501);   // guarda as últimas 500
  } catch (e) { console.warn('Log de integração: ' + e); }
}

function atenderIntegracao(req) {
  const programa = String(req.programa || '?').slice(0, 40);
  const op = String(req.op || '');
  const resumo = ['id', 'fornecedor', 'valor', 'vencimento', 'data', 'formaPagamento', 'pagoPor', 'conta', 'banco'].filter(k => req[k] != null && req[k] !== '')
    .map(k => k + '=' + String(req[k]).slice(0, 40)).join(' ');
  const chaves = lerChavesIntegracao();
  const k = req.chave ? chaves.find(x => iguais(x.hash, sha256(String(req.chave)))) : null;
  if (!k) {
    registrarIntegracao(programa, op, resumo, 'recusado: chave de integração ' + (req.chave ? 'inválida' : 'ausente'));
    Utilities.sleep(800);
    throw erro('chave', 'Chave de integração inválida. Crie uma no app: Empresas → Integrações.');
  }
  k.uso = Date.now(); gravarChavesIntegracao(chaves);
  const nome = programa !== '?' ? programa : k.nome;
  try {
    let r;
    if (op === 'teste') r = { conectado: true, programa: k.nome, mensagem: 'Conexão com a Central dos Boletos funcionando.' };
    else if (op === 'listar') r = getContas().filter(c => c.status !== 'Pago' && c.origem.indexOf('DDA') < 0)
      .map(c => ({ id: c.id, fornecedor: c.fornecedor, vencimento: c.vencimento, valor: c.valor, status: c.status }));
    else if (op === 'marcarPago') r = integracaoMarcarPago(req, nome);
    else if (op === 'desmarcarPago') r = integracaoDesmarcar(req, nome);
    else throw erro('op', 'Operação desconhecida: "' + op + '". Use teste, listar, marcarPago ou desmarcarPago.');
    registrarIntegracao(nome, op, resumo, 'ok' + (r && r.mensagem ? ': ' + r.mensagem : ''));
    return r;
  } catch (e) {
    registrarIntegracao(nome, op, resumo, 'erro: ' + e.message);
    throw e;
  }
}

function dataIso(s) {
  if (s instanceof Date) return s;
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/) || String(s || '').match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (!m) return null;
  return m[1].length === 4 ? new Date(+m[1], +m[2] - 1, +m[3]) : new Date(+m[3], +m[2] - 1, +m[1]);
}

// Acha a conta: pelo id; ou pelo nome (parecido) + valor exato (+ vencimento até 10 dias de diferença, se informado)
function integracaoAchar(req, soAbertas) {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  const vals = contas.getLastRow() > 1 ? contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).getValues() : [];
  const linhas = vals.map((r, i) => ({ r: r, l: i + 2 })).filter(x => x.r[9] && (!soAbertas || x.r[5] !== 'Pago') === true);
  if (req.id) {
    const x = linhas.find(y => String(y.r[9]) === String(req.id));
    return { contas: contas, achadas: x ? [x] : [] };
  }
  const nome = chaveForn(req.fornecedor);
  const valor = req.valor != null && req.valor !== '' ? Number(String(req.valor).replace(',', '.')) : null;
  const venc = dataIso(req.vencimento);
  const pago = dataIso(req.data);
  if (!nome && valor === null) throw erro('dados', 'Informe "id", ou "fornecedor" e "valor".');
  const nomes = nomesEquivalentes(nome);          // razão social -> nome cadastrado (ex.: NOTARO ALIMENTOS -> Natto)
  const bateNome = k => nomes.some(n => mesmoNome(k, n));
  const bateValor = x => valor === null || (typeof x.r[3] === 'number' && Math.abs(x.r[3] - valor) < 0.01);
  const perto = x => {
    if (!(x.r[2] instanceof Date)) return true;
    if (venc) return Math.abs(x.r[2] - venc) <= 10 * 864e5;
    if (pago) return Math.abs(x.r[2] - pago) <= 45 * 864e5;    // sem vencimento: até 45 dias da data do pagamento
    return true;
  };
  const candidatas = linhas.filter(x => String(x.r[8]).indexOf('DDA') < 0);
  let achadas = candidatas.filter(x => (!nome || bateNome(chaveForn(x.r[0]))) && bateValor(x) && perto(x));
  // Plano B: o nome não bateu, mas existe UMA única conta com esse valor exato e data próxima
  if (!achadas.length && valor !== null && nome) {
    const soValor = candidatas.filter(x => typeof x.r[3] === 'number' && Math.abs(x.r[3] - valor) < 0.01 && perto(x));
    if (soValor.length === 1) achadas = soValor;
  }
  return { contas: contas, achadas: achadas };
}

// Dois nomes são da mesma empresa se as palavras importantes de um estão todas no outro
// (ignora LTDA, S.A., ME, EPP, EIRELI etc.). Ex.: "NOTARO ALIMENTOS LTDA" = "Natto (Notaro Alimentos)".
const PALAVRAS_IGNORAR = ['ltda', 'sa', 's', 'a', 'me', 'epp', 'eireli', 'cia', 'de', 'da', 'do', 'das', 'dos', 'e', 'em', 'the'];
function palavrasNome(k) { return String(k || '').split(' ').filter(p => p && PALAVRAS_IGNORAR.indexOf(p) < 0); }
function mesmoNome(a, b) {
  a = chaveForn(a); b = chaveForn(b);
  if (!a || !b) return false;
  if (a === b) return true;
  const pa = palavrasNome(a), pb = palavrasNome(b);
  if (!pa.length || !pb.length) return false;
  if (pa.join(' ') === pb.join(' ')) return true;             // mesmas palavras (ex.: "BRF SA" = "BRF S.A.")
  const [menor, maior] = pa.length <= pb.length ? [pa, pb] : [pb, pa];
  if (!menor.some(p => p.length >= 4)) return false;           // evita casar só por palavras curtas
  return menor.every(p => maior.indexOf(p) >= 0);
}

// Nomes que significam a mesma empresa: o próprio, e o nome cadastrado de quem emitiu NF-e com essa razão social
function nomesEquivalentes(nome) {
  const lista = [nome];
  if (!nome) return lista;
  try {
    const aba = planilha().getSheetByName(ABA_XML);
    if (aba && aba.getLastRow() > 1) {
      const acharNome = nomeDoFornecedor();
      aba.getRange(2, 1, aba.getLastRow() - 1, 12).getValues().forEach(r => {
        const razao = chaveForn(r[4]);
        if (!razao || !mesmoNome(razao, nome)) return;
        const cad = chaveForn(acharNome(String(r[11])));
        if (cad && lista.indexOf(cad) < 0) lista.push(cad);
      });
    }
    // contas criadas pelas parcelas da NF-e guardam o nome cadastrado; a razão social está na aba XMLs
  } catch (e) { console.warn('Nomes equivalentes: ' + e); }
  return lista;
}

// Por onde foi pago (ex.: "Pix · Nubank"), vindo de qualquer um destes campos
function viaDoPagamento(req) {
  const partes = [];
  ['formaPagamento', 'forma', 'meioPagamento', 'meio', 'pagoPor', 'via', 'contaPagamento', 'conta', 'banco', 'origemPagamento']
    .forEach(k => { const v = String(req[k] == null ? '' : req[k]).trim().slice(0, 40);
                    if (v && !partes.some(p => p.toLowerCase() === v.toLowerCase())) partes.push(v); });
  return partes.slice(0, 3).join(' / ');
}

// Já existe uma linha paga que é este mesmo pagamento? (mesmo valor e datas/nome batendo)
function pagamentoRepetido(vals, fornecedor, valor, venc, pago, pular) {
  const dias = (a, b) => (a instanceof Date && b instanceof Date) ? Math.abs(a - b) / 864e5 : 999;
  return vals.findIndex((r, i) => i !== pular && r[5] === 'Pago' && typeof r[3] === 'number' && typeof valor === 'number' &&
    Math.abs(r[3] - valor) < 0.005 &&
    ((mesmoNome(r[0], fornecedor) && (dias(r[2], venc) <= 10 || dias(r[13], pago) <= 3)) || (dias(r[2], venc) <= 3 && dias(r[13], pago) <= 3)));
}

function integracaoMarcarPago(req, programa) {
  const { contas, achadas } = integracaoAchar(req, true);
  const quando = dataIso(req.data) || new Date();
  const via = viaDoPagamento(req);
  const nota = 'pago pelo ' + programa + ' em ' + Utilities.formatDate(quando, Session.getScriptTimeZone(), 'dd/MM') + (via ? ' · via ' + via : '');
  if (achadas.length === 1) {
    const x = achadas[0];
    contas.getRange(x.l, 6).setValue('Pago');
    contas.getRange(x.l, 12).setValue((x.r[11] ? x.r[11] + ' · ' : '') + nota);
    contas.getRange(x.l, 14).setValue(quando);
    const nomeEnviado = chaveForn(req.fornecedor);
    const msgExtra = nomeEnviado && chaveForn(x.r[0]) !== nomeEnviado && !(chaveForn(x.r[0]).indexOf(nomeEnviado) >= 0 || nomeEnviado.indexOf(chaveForn(x.r[0])) >= 0)
      ? ' (recebido como "' + req.fornecedor + '")' : '';
    return { marcado: true, id: String(x.r[9]), fornecedor: x.r[0], valor: x.r[3], mensagem: x.r[0] + ' marcado como pago' + msgExtra };
  }
  if (achadas.length > 1) {
    throw erro('ambiguo', 'Mais de uma conta em aberto combina (' + achadas.slice(0, 5).map(x => x.r[0] + ' ' + x.r[3]).join('; ') +
      '). Envie o "id" (use a operação listar) ou o "vencimento".');
  }
  // Já estava pago na Central (marcado no app, pelo extrato ou por outro aviso): não duplica, só anota por onde foi pago
  {
    const vals = contas.getLastRow() > 1 ? contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).getValues() : [];
    const valorN = req.valor != null && req.valor !== '' ? Number(String(req.valor).replace(',', '.')) : null;
    const i = req.id ? vals.findIndex(r => String(r[9]) === String(req.id) && r[5] === 'Pago')
                     : pagamentoRepetido(vals, req.fornecedor, valorN, dataIso(req.vencimento), quando, -1);
    if (i >= 0) {
      const r = vals[i];
      if (via && String(r[11]).indexOf('via ' + via) < 0) contas.getRange(i + 2, 12).setValue((r[11] ? r[11] + ' · ' : '') + 'via ' + via);
      return { marcado: true, jaEstavaPago: true, id: String(r[9]), fornecedor: r[0], valor: r[3],
               mensagem: r[0] + ' já estava pago na Central' + (via ? ' (anotado: via ' + via + ')' : '') };
    }
  }
  if (req.criarSeNaoExistir) {
    const fornecedor = String(req.fornecedor || '').trim().slice(0, 60);
    const valor = req.valor != null && req.valor !== '' ? Number(String(req.valor).replace(',', '.')) : '';
    if (!fornecedor) throw erro('dados', 'Para criar a conta, informe "fornecedor".');
    const id = 'integ-' + Utilities.getUuid().slice(0, 8);
    contas.appendRow([fornecedor, new Date(), dataIso(req.vencimento) || quando, valor, '', 'Pago',
      String(req.descricao || 'Lançado pelo ' + programa).slice(0, 150), '', programa, id, '', nota, '', quando]);
    return { marcado: true, criado: true, id: id, fornecedor: fornecedor, valor: valor,
             mensagem: fornecedor + ' não estava na Central: lançado já como pago' };
  }
  throw erro('nao_achou', 'Nenhuma conta em aberto combina com ' + (req.id ? 'o id ' + req.id : '"' + (req.fornecedor || '') + '" de ' +
    (req.valor != null ? 'R$ ' + req.valor : 'qualquer valor')) + '. Use "criarSeNaoExistir": true para lançar como pago mesmo assim.');
}

function integracaoDesmarcar(req, programa) {
  const { contas, achadas } = integracaoAchar(req, false);
  const pagas = achadas.filter(x => x.r[5] === 'Pago');
  if (pagas.length !== 1) throw erro('nao_achou', pagas.length ? 'Mais de uma conta paga combina; envie o "id".' : 'Nenhuma conta paga combina.');
  const x = pagas[0];
  contas.getRange(x.l, 6).setValue('A pagar');
  contas.getRange(x.l, 14).setValue('');
  const limpa = String(x.r[11] || '').replace(/( · )?pago pelo [^·]*$/, '').trim();
  contas.getRange(x.l, 12).setValue((limpa ? limpa + ' · ' : '') + 'desmarcado pelo ' + programa);
  return { desmarcado: true, id: String(x.r[9]), mensagem: x.r[0] + ' voltou para "a pagar"' };
}

// ---------- Login ----------
function erro(codigo, msg) { const e = new Error(msg); e.codigo = codigo; return e; }

function fazerLogin(email, senha, aparelho) {
  const props = PropertiesService.getScriptProperties();
  const cad = JSON.parse(props.getProperty('LOGIN') || 'null');
  if (!cad) throw erro('login', 'Este app ainda não tem login criado. Na planilha, use o menu 💰 Boletos → Criar ou alterar meu login.');

  conferirSenha(cad, email, senha);
  return criarSessao(cad, aparelho);
}

// Confere e-mail e senha, com bloqueio de 15 min depois de 5 erros
function conferirSenha(cad, email, senha) {
  const cache = CacheService.getScriptCache();
  const falhas = Number(cache.get('falhas_login') || 0);
  if (falhas >= MAX_TENTATIVAS) throw erro('bloqueado', 'Muitas tentativas erradas. Aguarde 15 minutos e tente de novo.');
  const okEmail = String(email || '').trim().toLowerCase() === cad.email;
  const okSenha = iguais(hashSenha(String(senha || ''), cad.sal), cad.hash);
  if (!okEmail || !okSenha) {
    cache.put('falhas_login', String(falhas + 1), 900);
    Utilities.sleep(1200);
    throw erro('login', 'E-mail ou senha incorretos.');
  }
  cache.remove('falhas_login');
}

function criarSessao(cad, aparelho) {
  const token = gerarAleatorio(40);
  const sessoes = lerSessoes();
  sessoes[sha256(token)] = { exp: Date.now() + DIAS_SESSAO * 864e5, criada: Date.now(),
                             aparelho: String(aparelho || '').slice(0, 60) };
  gravarSessoes(sessoes);
  return { token: token, email: cad.email };
}

function lerCadastro() {
  const cad = JSON.parse(PropertiesService.getScriptProperties().getProperty('LOGIN') || 'null');
  if (!cad) throw erro('login', 'Este app ainda não tem login criado. Na planilha, use o menu 💰 Boletos → Criar ou alterar meu login.');
  return cad;
}

// Grava a nova senha e desconecta todos os aparelhos (o atual recebe uma sessão nova)
function gravarNovaSenha(cad, nova) {
  nova = String(nova || '');
  if (nova.length < 8) throw erro('senha', 'A nova senha precisa ter pelo menos 8 caracteres.');
  const sal = gerarAleatorio(24);
  const props = PropertiesService.getScriptProperties();
  props.setProperty('LOGIN', JSON.stringify({ email: cad.email, sal: sal, hash: hashSenha(nova, sal) }));
  props.deleteProperty('SESSOES');
  return { email: cad.email, sal: sal };
}

// ---------- Trocar senha (sabendo a atual) ----------
function trocarSenha(email, atual, nova, aparelho) {
  const cad = lerCadastro();
  conferirSenha(cad, email, atual);
  if (String(nova || '') === String(atual || '')) throw erro('senha', 'A nova senha precisa ser diferente da atual.');
  gravarNovaSenha(cad, nova);
  return criarSessao(cad, aparelho);
}

// ---------- Esqueci a senha: código de 6 números enviado para o próprio Gmail ----------
const MINUTOS_CODIGO = 15;
function enviarCodigoSenha(email) {
  const cad = lerCadastro();
  // Resposta igual para e-mail certo ou errado, para não revelar quem está cadastrado
  if (String(email || '').trim().toLowerCase() !== cad.email) { Utilities.sleep(800); return true; }
  const cache = CacheService.getScriptCache();
  if (cache.get('codigo_enviado_ha_pouco')) throw erro('espera', 'Já enviamos um código há menos de 1 minuto. Confira seu e-mail (e o spam) ou tente de novo daqui a pouco.');
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now() + Math.random());
  const codigo = String(((bytes[0] & 0xff) * 65536 + (bytes[1] & 0xff) * 256 + (bytes[2] & 0xff)) % 1000000).padStart(6, '0');
  cache.put('codigo_senha', JSON.stringify({ h: sha256('cod:' + codigo), t: 0 }), MINUTOS_CODIGO * 60);
  cache.put('codigo_enviado_ha_pouco', '1', 60);
  MailApp.sendEmail({
    to: cad.email,
    subject: 'Código para criar nova senha - Central dos Boletos',
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;color:#14201f">' +
      '<p>Alguém (provavelmente você) pediu para criar uma nova senha na Central dos Boletos.</p>' +
      '<p>Seu código é:</p><p style="font-size:32px;font-weight:bold;letter-spacing:6px;margin:8px 0">' + codigo + '</p>' +
      '<p>Ele vale por ' + MINUTOS_CODIGO + ' minutos. Se não foi você, ignore este e-mail: sua senha continua a mesma.</p></div>',
    body: 'Seu código para criar nova senha na Central dos Boletos: ' + codigo + ' (vale por ' + MINUTOS_CODIGO + ' minutos). Se não foi você, ignore este e-mail.'
  });
  return true;
}

function redefinirSenha(email, codigo, nova, aparelho) {
  const cad = lerCadastro();
  const cache = CacheService.getScriptCache();
  const salvo = JSON.parse(cache.get('codigo_senha') || 'null');
  const invalido = () => erro('codigo', 'Código incorreto ou vencido. Peça um novo código.');
  if (!salvo || String(email || '').trim().toLowerCase() !== cad.email) { Utilities.sleep(1000); throw invalido(); }
  if (!iguais(sha256('cod:' + String(codigo || '').replace(/\D/g, '')), salvo.h)) {
    salvo.t++;
    if (salvo.t >= MAX_TENTATIVAS) cache.remove('codigo_senha');
    else cache.put('codigo_senha', JSON.stringify(salvo), MINUTOS_CODIGO * 60);
    Utilities.sleep(1000);
    throw invalido();
  }
  gravarNovaSenha(cad, nova); // valida o tamanho antes de gastar o código
  cache.remove('codigo_senha');
  cache.remove('falhas_login');
  return criarSessao(cad, aparelho);
}

function validarSessao(token) {
  if (!token) return null;
  const sessoes = lerSessoes();
  const s = sessoes[sha256(String(token))];
  if (!s || s.exp < Date.now()) return null;
  return s;
}

function encerrarSessao(token) {
  const sessoes = lerSessoes();
  delete sessoes[sha256(String(token))];
  gravarSessoes(sessoes);
}

function lerSessoes() {
  const todas = JSON.parse(PropertiesService.getScriptProperties().getProperty('SESSOES') || '{}');
  const agora = Date.now();
  Object.keys(todas).forEach(k => { if (todas[k].exp < agora) delete todas[k]; });
  return todas;
}
function gravarSessoes(s) { PropertiesService.getScriptProperties().setProperty('SESSOES', JSON.stringify(s)); }

// Senha nunca é guardada: só um "hash" lento com sal, que não dá para desfazer
function hashSenha(senha, sal) {
  const chave = Utilities.newBlob(senha).getBytes();
  let h = Utilities.computeHmacSha256Signature(Utilities.newBlob('boletos:' + sal).getBytes(), chave);
  for (let i = 0; i < 3000; i++) h = Utilities.computeHmacSha256Signature(h, chave);
  return Utilities.base64Encode(h);
}
function sha256(txt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, txt));
}
function gerarAleatorio(n) {
  const letras = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  let bytes = [];
  while (bytes.length < n) bytes = bytes.concat(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    Utilities.getUuid() + Utilities.getUuid() + Date.now() + Math.random()));
  return bytes.slice(0, n).map(b => letras[(b + 256) % letras.length]).join('');
}

// Comparação que não revela, pelo tempo, quantos caracteres estão certos
function iguais(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let d = 0;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return d === 0;
}

function ehDono() {
  try {
    const quem = Session.getActiveUser().getEmail();
    return !!quem && quem.toLowerCase() === Session.getEffectiveUser().getEmail().toLowerCase();
  } catch (e) { return false; }
}

// ---------- Criar / alterar o login (menu da planilha) ----------
function abrirCriarLogin() {
  const email = Session.getEffectiveUser().getEmail();
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:14px">' +
    '<p>Seu e-mail de login: <b>' + email + '</b></p>' +
    '<label>Nova senha (mínimo 8 caracteres)<br><input id="s1" type="password" style="width:100%;padding:6px"></label><br><br>' +
    '<label>Repita a senha<br><input id="s2" type="password" style="width:100%;padding:6px"></label>' +
    '<p id="m" style="color:#c0392b;min-height:1.2em"></p>' +
    '<button id="b" style="padding:8px 16px">Salvar login</button>' +
    '<script>document.getElementById("b").onclick=function(){var a=s1.value,b=s2.value,m=document.getElementById("m");' +
    'if(a.length<8){m.textContent="A senha precisa ter pelo menos 8 caracteres.";return}' +
    'if(a!==b){m.textContent="As senhas não são iguais.";return}' +
    'this.disabled=true;m.style.color="#333";m.textContent="Salvando…";' +
    'google.script.run.withSuccessHandler(function(){m.style.color="#1b7f6b";m.textContent="Login salvo! Pode fechar esta janela.";})' +
    '.withFailureHandler(function(e){m.style.color="#c0392b";m.textContent=e.message;document.getElementById("b").disabled=false;}).salvarLogin(a);};</script></div>'
  ).setWidth(360).setHeight(280);
  SpreadsheetApp.getUi().showModalDialog(html, 'Criar ou alterar meu login');
}

function salvarLogin(senha) {
  senha = String(senha || '');
  if (senha.length < 8) throw new Error('A senha precisa ter pelo menos 8 caracteres.');
  const sal = gerarAleatorio(24);
  PropertiesService.getScriptProperties().setProperty('LOGIN', JSON.stringify({
    email: Session.getEffectiveUser().getEmail().toLowerCase(), sal: sal, hash: hashSenha(senha, sal)
  }));
  PropertiesService.getScriptProperties().deleteProperty('SESSOES'); // troca de senha desconecta todos os aparelhos
  PropertiesService.getScriptProperties().deleteProperty('SENHA_APP'); // senha antiga do app deixa de valer
  return true;
}

// Passo 3 da instalação: gera a mensagem que o novo usuário manda para quem administra o app
function mostrarCadastroApp() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('LOGIN')) { ui.alert('Antes, faça o passo 2: menu 💰 Boletos → 2. Criar ou alterar meu login.'); return; }
  const url = ScriptApp.getService().getUrl();
  if (!url || !/\/exec$/.test(url)) {
    ui.alert('Ainda falta publicar o motor: no editor do script, clique em Implantar → Nova implantação → ' +
             'App da Web, "Executar como: Eu", "Quem pode acessar: Qualquer pessoa" → Implantar. Depois volte aqui.');
    return;
  }
  const email = Session.getEffectiveUser().getEmail().toLowerCase();
  const hash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, email)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
  const msg = 'Cadastro Central dos Boletos (' + email + ')\n"' + hash + '": "' + url + '"';
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:14px">' +
    '<p>Copie a mensagem abaixo e envie para quem te convidou para o app (WhatsApp, e-mail…).</p>' +
    '<textarea id="t" readonly style="width:100%;height:110px;font-family:monospace;font-size:12px">' +
    msg.replace(/&/g, '&amp;').replace(/</g, '&lt;') + '</textarea>' +
    '<p><button onclick="t.select();document.execCommand(\'copy\');this.textContent=\'Copiado!\'">Copiar mensagem</button></p>' +
    '<p style="color:#555">Ela não contém sua senha. Quando seu acesso for liberado, entre em ' +
    '<b>nobregadelivery.github.io/centraldosboletos</b> com <b>' + email + '</b> e a senha que você criou.</p></div>'
  ).setWidth(440).setHeight(330);
  ui.showModalDialog(html, 'Seu cadastro para o app');
}

function sairDeTodosOsAparelhos() {
  PropertiesService.getScriptProperties().deleteProperty('SESSOES');
  try { SpreadsheetApp.getUi().alert('Pronto: todos os aparelhos foram desconectados.'); } catch (e) {}
}

function buscarAgora() {
  buscarBoletos();
  return getContas();
}

// ===================== BUSCA DE BOLETOS =====================
function buscarBoletos() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(120000)) return 0;
  try { return buscarBoletosSemTrava(); } finally { lock.releaseLock(); }
}

function buscarBoletosSemTrava() {
  const ss = planilha();
  const contas = ss.getSheetByName(ABA_CONTAS);
  const forn = ss.getSheetByName(ABA_FORN);
  if (!contas || !forn) throw new Error('Rode "Configurar (rodar 1ª vez)" no menu 💰 Boletos.');
  garantirCabecalho(contas);

  const ultima = contas.getLastRow();
  const vals = ultima > 1 ? contas.getRange(2, 1, ultima - 1, CAB_CONTAS.length).getValues() : [];
  const idsJaLidos = new Set(vals.map(r => String(r[9])));
  lerIdsArquivados().forEach(i => idsJaLidos.add(i)); // pagos já apagados do histórico e contas excluídas

  const fornecedores = forn.getLastRow() > 1
    ? forn.getRange(2, 1, forn.getLastRow() - 1, 4).getValues().filter(r => r[0] && r[1]) : [];

  preencherContaAntigas(contas);

  const novas = [];
  const asaasNovas = {};   // cobranças do Asaas criadas nesta rodada (para dois e-mails da mesma cobrança não virarem duas linhas)
  fornecedores.forEach(([nome, remetente, assunto, diaFixo]) => {
    let q = 'from:' + String(remetente).trim() + ' newer_than:' + CONFIG.BUSCAR_ULTIMOS_DIAS + 'd';
    if (assunto) q += ' subject:"' + String(assunto).replace(/"/g, '') + '"';

    GmailApp.search(q, 0, 20).forEach(thread => {
      thread.getMessages().forEach(msg => {
        const id = msg.getId();
        if (idsJaLidos.has(id)) return;
        if (String(msg.getFrom()).toLowerCase().indexOf(String(remetente).trim().toLowerCase()) < 0) return;

        // Aviso de DDA ("novos boletos emitidos no seu CNPJ/CPF"): só traz quem emitiu
        const aviso = avisoDDA(msg.getSubject(), msg.getPlainBody() || '', msg.getFrom());
        if (aviso) {
          const linkAviso = 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(minhaConta()) +
                            '#all/' + msg.getThread().getId();
          novas.push([aviso.emissor, msg.getDate(), '', '', '', 'A pagar', msg.getSubject(), linkAviso,
                      'aviso DDA (' + aviso.banco + ')', id, '',
                      'Confira valor e vencimento no app do ' + aviso.banco, contaDestino(msg), '']);
          idsJaLidos.add(id);
          return;
        }

        // Cobrança do Asaas: uma linha por cobrança (lembretes não duplicam), com boleto e Pix da página do Asaas
        const asaasId = asaasIdDoTexto(msg.getPlainBody() + ' ' + msg.getBody());
        if (asaasId) {
          const feito = asaasDoEmail(msg, asaasId, nome, vals, asaasNovas, contas);
          if (feito.nova) novas.push(feito.nova); else arquivarIds([id]);
          idsJaLidos.add(id);
          return;
        }

        let dados = extrairDados(msg.getPlainBody() || '');
        let origem = 'corpo do e-mail';

        if (CONFIG.LER_PDF_ANEXO && (!dados.vencimento || !dados.valor || !dados.pix)) {
          const doPdf = lerPdfs(msg);
          if (doPdf) {
            if ((!dados.vencimento || !dados.valor) && (doPdf.vencimento || doPdf.valor)) origem = 'PDF anexo';
            dados = {
              valor: dados.valor || doPdf.valor,
              vencimento: dados.vencimento || doPdf.vencimento,
              linha: dados.linha || doPdf.linha,
              pix: dados.pix || doPdf.pix
            };
          }
        }

        if (!dados.vencimento && diaFixo) {
          dados.vencimento = proximoDia(msg.getDate(), Number(diaFixo));
          origem += ' + dia fixo';
        }
        if (!dados.vencimento && !dados.valor) origem = 'não encontrado — confira o e-mail';

        const link = 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(minhaConta()) +
                     '#all/' + msg.getThread().getId();
        // Já foi pago e lançado por outro programa (ex.: RH Firme)? Não cria de novo como "a pagar".
        const jaPago = dados.valor && dados.vencimento ? vals.findIndex(r => String(r[9]).indexOf('integ-') === 0 &&
          r[5] === 'Pago' && mesmaConta(r[3], r[2], dados.valor, dados.vencimento)) : -1;
        if (jaPago >= 0) { arquivarIds([id]); idsJaLidos.add(id); return; }
        // Já existe a conta criada pela NF-e (mesmo valor, vencimento parecido)? Completa ela com o boleto.
        const daNota = dados.valor && dados.vencimento ? vals.findIndex(r => String(r[8]).indexOf('XML da NF-e') === 0 &&
          r[5] !== 'Pago' && mesmaConta(r[3], r[2], dados.valor, dados.vencimento)) : -1;
        if (daNota >= 0) {
          const l = daNota + 2, r = vals[daNota];
          contas.getRange(l, 2, 1, 12).setValues([[msg.getDate(), dados.vencimento, dados.valor, dados.linha || '', r[5],
            msg.getSubject(), link, 'XML da NF-e + ' + origem, r[9], dados.pix || r[10] || '', r[6], r[12] || contaDestino(msg)]]);
          vals[daNota][8] = 'XML da NF-e + ' + origem;
          arquivarIds([id]);                                     // este e-mail já foi aproveitado
          idsJaLidos.add(id);
          return;
        }
        novas.push([nome, msg.getDate(), dados.vencimento || '', dados.valor || '',
                    dados.linha || '', 'A pagar', msg.getSubject(), link, origem, id,
                    dados.pix || '', '', contaDestino(msg), '']);
        idsJaLidos.add(id);

        if (CONFIG.CRIAR_EVENTO_AGENDA && dados.vencimento) criarLembrete(nome, dados);
      });
    });
  });

  if (novas.length) {
    // appendRow linha a linha: seguro mesmo se outra conta estiver gravando ao mesmo tempo
    novas.forEach(r => contas.appendRow(r));
    const n = contas.getLastRow() - 1;
    contas.getRange(2, 1, n, CAB_CONTAS.length).sort({ column: 3, ascending: true });
  }
  registrarCaixa(novas.length);
  try { buscarSugestoesSeHoje(); } catch (e) { console.warn('Sugestões: ' + e); }
  try { pagarAutomaticas(); } catch (e) { console.warn('Automáticas: ' + e); }
  try { darBaixaPorComprovantes(); } catch (e) { console.warn('Comprovantes: ' + e); }
  try { limparHistorico(); } catch (e) { console.warn('Histórico: ' + e); }
  try { gerarContasFixas(); } catch (e) { console.warn('Contas fixas: ' + e); }
  try { buscarXmlsDaRodada(); } catch (e) { console.warn('XMLs: ' + e); }
  try { niboSincronizar(); } catch (e) { console.warn('Nibo: ' + e); }
  try { asaasAtualizar(); } catch (e) { console.warn('Asaas: ' + e); }
  try { juntarPagamentosRepetidos(); } catch (e) { console.warn('Pagos repetidos: ' + e); }
  try { ss.toast(novas.length + ' boleto(s) novo(s) encontrado(s).', 'Boletos', 5); } catch (e) {}
  return novas.length;
}

// ===================== HISTÓRICO DE PAGOS (30 DIAS) =====================
// Contas marcadas como pagas ficam no histórico por 30 dias e depois são apagadas.
// O ID do e-mail é guardado na aba "Arquivados" para o boleto não voltar na próxima busca.
const DIAS_HISTORICO = 30;
const ABA_ARQ = 'Arquivados';

function abaArquivados() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_ARQ);
  if (!aba) {
    aba = ss.insertSheet(ABA_ARQ);
    aba.getRange(1, 1, 1, 2).setValues([['ID', 'Arquivado em']]).setFontWeight('bold');
    aba.setFrozenRows(1);
    try { aba.hideSheet(); } catch (e) {}
  }
  return aba;
}

function lerIdsArquivados() {
  const aba = planilha().getSheetByName(ABA_ARQ);
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(r => String(r[0])).filter(Boolean);
}

function arquivarIds(ids) {
  const reais = ids.filter(i => i && !/^manual-/.test(i));
  if (!reais.length) return;
  const aba = abaArquivados();
  aba.getRange(aba.getLastRow() + 1, 1, reais.length, 2).setValues(reais.map(i => [i, new Date()]));
}

const DIAS_AVISO_DDA = 10;   // avisos do DDA saem da lista depois de 10 dias
function limparHistorico() {
  if (CONFIG.PLANILHA_PRINCIPAL) return; // só a conta principal faz a limpeza
  const contas = planilha().getSheetByName(ABA_CONTAS);
  const n = contas.getLastRow() - 1;
  if (n < 1) return 0;
  const vals = contas.getRange(2, 1, n, CAB_CONTAS.length).getValues();
  const limite = Date.now() - DIAS_HISTORICO * 864e5;
  const apagar = [];
  const avisoVelho = Date.now() - DIAS_AVISO_DDA * 864e5;
  vals.forEach((r, i) => {
    if (!r[0] && !(r[1] instanceof Date) && r[3] === '' && !r[8]) { apagar.push(i + 2); return; }  // linha vazia ou sobra
    if (r[5] !== 'Pago') {
      // aviso do DDA é só um lembrete para conferir no banco: some depois de alguns dias
      if (String(r[8]).indexOf('DDA') >= 0 && r[1] instanceof Date && r[1].getTime() < avisoVelho) apagar.push(i + 2);
      return;
    }
    if (!(r[13] instanceof Date)) { contas.getRange(i + 2, 14).setValue(new Date()); return; } // pagos antigos: conta a partir de hoje
    if (r[13].getTime() < limite) apagar.push(i + 2);
  });
  if (!apagar.length) return 0;
  guardarNoHistorico(apagar.map(l => vals[l - 2]).filter(r => r[5] === 'Pago'));
  arquivarIds(apagar.map(l => String(vals[l - 2][9])).filter(Boolean));
  apagar.reverse().forEach(l => contas.deleteRow(l));
  // IDs arquivados há mais de 120 dias já estão fora da janela de busca: pode limpar
  const arq = planilha().getSheetByName(ABA_ARQ);
  if (arq && arq.getLastRow() > 1) {
    const datas = arq.getRange(2, 2, arq.getLastRow() - 1, 1).getValues();
    for (let i = datas.length - 1; i >= 0; i--)
      if (datas[i][0] instanceof Date && datas[i][0].getTime() < Date.now() - 120 * 864e5) arq.deleteRow(i + 2);
  }
  return apagar.length;
}

// ===================== SUGESTÕES DE BOLETO PARA CADASTRO =====================
// Uma vez por dia procura e-mails com cara de boleto vindos de remetentes que ainda
// não são empresas cadastradas. Ficam na aba "Sugestões" até a pessoa adicionar ou ignorar.
const ABA_SUG = 'Sugestões';
const CAB_SUG = ['ID', 'E-mail do remetente', 'Nome', 'Assunto', 'Recebido em', 'Link', 'Conta', 'Status', 'Sinal'];

function abaSugestoes() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_SUG);
  if (!aba) {
    aba = ss.insertSheet(ABA_SUG);
    aba.getRange(1, 1, 1, CAB_SUG.length).setValues([CAB_SUG]).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

function buscarSugestoesSeHoje() {
  const props = PropertiesService.getScriptProperties();
  const ultima = Number(props.getProperty('SUG_ULTIMA') || 0);
  if (Date.now() - ultima < 20 * 3600 * 1000) return 0;
  const dias = ultima ? 3 : 30; // na primeira vez olha 30 dias para trás
  const n = buscarSugestoes(dias);
  props.setProperty('SUG_ULTIMA', String(Date.now()));
  return n;
}

function buscarSugestoes(dias) {
  const aba = abaSugestoes();
  const conhecidos = new Set(getFornecedores().map(f => f.email.toLowerCase()));
  const n = aba.getLastRow() - 1;
  const linhas = n > 0 ? aba.getRange(2, 1, n, CAB_SUG.length).getValues() : [];
  const jaVistos = new Set(linhas.map(r => String(r[1]).toLowerCase())); // um remetente só uma vez
  const eu = minhaConta();

  const q = 'newer_than:' + dias + 'd -category:promotions -category:social -in:chats -from:me ' +
            '(subject:(boleto OR fatura OR cobrança OR "segunda via" OR "2ª via") OR filename:boleto OR filename:fatura OR "linha digitável")';
  const novas = [];
  GmailApp.search(q, 0, 40).forEach(th => {
    th.getMessages().forEach(msg => {
      const de = String(msg.getFrom());
      const m = de.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/);
      if (!m) return;
      const email = m[0].toLowerCase();
      if (email === eu || conhecidos.has(email) || jaVistos.has(email)) return;
      const sinal = sinalDeBoleto(msg);
      if (!sinal) return;
      const nome = (de.replace(/<.*>/, '').replace(/"/g, '').trim()) || email.split('@')[1];
      novas.push([msg.getId(), email, nome.slice(0, 60), msg.getSubject().slice(0, 120), msg.getDate(),
                  'https://mail.google.com/mail/?authuser=' + encodeURIComponent(eu) + '#all/' + th.getId(),
                  contaDestino(msg), 'nova', sinal]);
      jaVistos.add(email);
    });
  });
  novas.forEach(r => aba.appendRow(r));
  return novas.length;
}

// Confere se o e-mail tem cara de boleto e diz por quê
function sinalDeBoleto(msg) {
  const assunto = String(msg.getSubject() || '');
  let corpo = '';
  try { corpo = String(msg.getPlainBody() || '').slice(0, 20000); } catch (e) {}
  const d = extrairDados(corpo);
  if (d.linha) return 'código de barras no e-mail';
  let pdfs = [];
  try { pdfs = msg.getAttachments().filter(a => /\.pdf$/i.test(a.getName()) || a.getContentType() === 'application/pdf'); } catch (e) {}
  if (pdfs.some(a => /boleto|fatura|cobran/i.test(a.getName()))) return 'PDF de boleto anexo';
  if (/boleto|fatura|cobran[cç]a|segunda via|2ª via/i.test(assunto) && (pdfs.length || d.pix || (d.valor && d.vencimento)))
    return pdfs.length ? 'assunto de cobrança + PDF anexo' : 'assunto de cobrança com valor e vencimento';
  return null;
}

function getSugestoes() {
  const aba = planilha().getSheetByName(ABA_SUG);
  if (!aba || aba.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  return aba.getRange(2, 1, aba.getLastRow() - 1, CAB_SUG.length).getValues()
    .filter(r => r[0] && r[7] === 'nova')
    .map(r => ({ id: String(r[0]), email: String(r[1]), nome: String(r[2]), assunto: String(r[3]),
                 recebido: r[4] instanceof Date ? Utilities.formatDate(r[4], tz, 'yyyy-MM-dd') : '',
                 link: String(r[5]), conta: String(r[6]), sinal: String(r[8]) }))
    .sort((a, b) => a.recebido < b.recebido ? 1 : -1);
}

function marcarSugestao(id, status) {
  const aba = planilha().getSheetByName(ABA_SUG);
  if (!aba || aba.getLastRow() < 2) throw new Error('Sugestão não encontrada.');
  const ids = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i < 0) throw new Error('Sugestão não encontrada.');
  aba.getRange(i + 2, 8).setValue(status);
  return aba.getRange(i + 2, 1, 1, CAB_SUG.length).getValues()[0];
}

function aceitarSugestao(id, nome) {
  const r = marcarSugestao(id, 'adicionada');
  return adicionarFornecedor({ nome: String(nome || r[2]).trim() || String(r[1]), email: String(r[1]), assunto: '', dia: '' });
}

function ignorarSugestao(id) {
  marcarSugestao(id, 'ignorada');
  return estado('Sugestão ignorada');
}

// ===================== AVISOS DE DDA =====================
// Ex.: Nubank "Novos boletos emitido no seu CNPJ" -> "...emitidos por BAHIANA DISTRIBUIDO."
function avisoDDA(assunto, corpo, de) {
  const t = String(corpo);
  if (!/novos boletos/i.test(String(assunto)) && !/identificou novos boletos/i.test(t)) return null;
  const m = t.match(/emitidos? por\s+(.+?)\.?\s*(?:\n|$)/i);
  const emissor = m ? m[1].trim().slice(0, 80) : 'Boleto novo no seu CNPJ/CPF';
  const banco = /nubank/i.test(t + ' ' + assunto + ' ' + (de || '')) ? 'Nubank' : 'banco';
  return { emissor: emissor, banco: banco };
}

// ===================== LEITURA DE PDF =====================
// Converte o PDF em Google Docs (OCR do próprio Google), lê o texto e apaga a cópia.
function lerPdfs(msg) {
  const pdfs = msg.getAttachments().filter(a =>
    a.getContentType() === 'application/pdf' || /\.pdf$/i.test(a.getName()));
  // Prioriza arquivos com "boleto" no nome, depois "fatura"
  const peso = n => /boleto/i.test(n) ? 0 : /fatura/i.test(n) ? 1 : 2;
  pdfs.sort((a, b) => peso(a.getName()) - peso(b.getName()));

  const r = { valor: null, vencimento: null, linha: null, pix: null };
  let achou = false;
  for (const pdf of pdfs) {
    try {
      const texto = textoDoPdf(pdf.copyBlob());
      const d = extrairDados(texto);
      // Linha digitável e vencimento vêm juntos do mesmo PDF; Pix pode estar em outro
      if (!r.linha && !r.vencimento && (d.linha || d.vencimento)) {
        r.linha = d.linha; r.vencimento = d.vencimento; r.valor = d.valor || r.valor;
      } else if (!r.valor && d.valor) r.valor = d.valor;
      if (!r.pix && d.pix) r.pix = d.pix;
      achou = achou || !!(d.linha || d.vencimento || d.valor || d.pix);
      if (r.linha && r.pix) break;
    } catch (e) {
      console.warn('Falha ao ler PDF ' + pdf.getName() + ': ' + e);
    }
  }
  return achou ? r : null;
}

// Converte um PDF em texto (Google Docs com OCR) e apaga o arquivo temporário
function textoDoPdf(blob) {
  let docId = null;
  try {
    const arq = Drive.Files.create({ name: 'tmp_boleto_' + Date.now(), mimeType: MimeType.GOOGLE_DOCS }, blob, { ocrLanguage: 'pt' });
    docId = arq.id;
    return DocumentApp.openById(docId).getBody().getText();
  } finally {
    if (docId) try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {}
  }
}

// ===================== EXTRAÇÃO DOS DADOS =====================
function extrairDados(texto) {
  const t = String(texto).replace(/ /g, ' ');
  const r = { valor: null, vencimento: null, linha: null, pix: extrairPix(t) };

  // 1) Linha digitável de boleto bancário (47 dígitos) — só aceita se os
  //    dígitos verificadores conferirem (evita confundir com chave de nota fiscal etc.)
  const cand47 = [...t.matchAll(/\d{5}[.\s]?\d{5}[ \t]*\d{5}[.\s]?\d{6}[ \t]*\d{5}[.\s]?\d{6}[ \t]*\d[ \t]*\d{14}/g)]
    .map(m => m[0].replace(/\D/g, '')).find(linha47Valida);
  // 2) Linha de conta de consumo/concessionária (48 dígitos, começa com 8)
  const cand48 = [...t.matchAll(/8\d{10}[-\s]?\d[ \t]*\d{11}[-\s]?\d[ \t]*\d{11}[-\s]?\d[ \t]*\d{11}[-\s]?\d/g)]
    .map(m => m[0].replace(/\D/g, '')).find(linha48Valida);

  if (cand47) {
    const l = cand47;
    r.linha = formatarLinha47(l);
    const fator = Number(l.substr(33, 4));
    const valor = Number(l.substr(37, 10)) / 100;
    if (valor > 0) r.valor = valor;
    if (fator > 0) r.vencimento = dataPorFator(fator);
  } else if (cand48) {
    const l = cand48;
    r.linha = l.replace(/(\d{11})(\d)/g, '$1-$2 ').trim();
    const barras = [0, 12, 24, 36].map(i => l.substr(i, 11)).join('');
    if (barras[2] === '6' || barras[2] === '7') {
      const valor = Number(barras.substr(4, 11)) / 100;
      if (valor > 0) r.valor = valor;
    }
  }

  // Vencimento escrito no texto (tem prioridade se existir)
  const mv = t.match(/venc[a-zçã]*[^\d]{0,40}(\d{2})[\/.-](\d{2})[\/.-](\d{2,4})/i);
  if (mv) {
    const ano = mv[3].length === 2 ? 2000 + Number(mv[3]) : Number(mv[3]);
    const d = new Date(ano, Number(mv[2]) - 1, Number(mv[1]));
    if (!isNaN(d)) r.vencimento = d;
  }

  // Valor escrito no texto, se a linha digitável não trouxe
  if (!r.valor) {
    const mval = t.match(/(?:valor\s*(?:do\s*documento|cobrado|total|a\s*pagar)?|total\s*a\s*pagar)[^\dR]{0,30}(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*,\d{2})/i)
              || t.match(/R\$\s*(\d{1,3}(?:\.\d{3})*,\d{2})/);
    if (mval) r.valor = Number(mval[1].replace(/\./g, '').replace(',', '.'));
  }
  return r;
}

// ---- Validação pelos dígitos verificadores (padrão FEBRABAN) ----
function mod10(num) {
  let soma = 0, peso = 2;
  for (let i = num.length - 1; i >= 0; i--) {
    let p = Number(num[i]) * peso;
    if (p > 9) p = Math.floor(p / 10) + (p % 10);
    soma += p; peso = peso === 2 ? 1 : 2;
  }
  return (10 - (soma % 10)) % 10;
}

function mod11Boleto(num) {
  let soma = 0, peso = 2;
  for (let i = num.length - 1; i >= 0; i--) {
    soma += Number(num[i]) * peso; peso = peso === 9 ? 2 : peso + 1;
  }
  const dv = 11 - (soma % 11);
  return (dv === 0 || dv === 10 || dv === 11) ? 1 : dv;
}

function mod11Consumo(num) {
  let soma = 0, peso = 2;
  for (let i = num.length - 1; i >= 0; i--) {
    soma += Number(num[i]) * peso; peso = peso === 9 ? 2 : peso + 1;
  }
  const r = soma % 11;
  return (r === 0 || r === 1) ? 0 : 11 - r;
}

function linha47Valida(l) {
  if (!l || l.length !== 47) return false;
  if (mod10(l.substr(0, 9)) !== Number(l[9])) return false;
  if (mod10(l.substr(10, 10)) !== Number(l[20])) return false;
  if (mod10(l.substr(21, 10)) !== Number(l[31])) return false;
  const barras = l.substr(0, 4) + l.substr(33, 14) + l.substr(4, 5) + l.substr(10, 10) + l.substr(21, 10);
  return mod11Boleto(barras) === Number(l[32]);
}

function linha48Valida(l) {
  if (!l || l.length !== 48 || l[0] !== '8') return false;
  const tipo = l[2];
  const f = (tipo === '6' || tipo === '7') ? mod10 : (tipo === '8' || tipo === '9') ? mod11Consumo : null;
  if (!f) return false;
  for (let i = 0; i < 4; i++) {
    if (f(l.substr(i * 12, 11)) !== Number(l[i * 12 + 11])) return false;
  }
  return true;
}

// ---- Pix "copia e cola" (padrão EMV do Banco Central) ----
function crc16Pix(str) {
  let crc = 0xFFFF;
  for (let i = 0; i < str.length; i++) {
    crc ^= str.charCodeAt(i) << 8;
    for (let j = 0; j < 8; j++) crc = (crc & 0x8000) ? ((crc << 1) ^ 0x1021) & 0xFFFF : (crc << 1) & 0xFFFF;
  }
  return crc.toString(16).toUpperCase().padStart(4, '0');
}

function pixValido(s) {
  if (!s || s.length < 50 || s.slice(0, 6) !== '000201' || !/BR\.GOV\.BCB\.PIX/i.test(s)) return false;
  return s.slice(-8, -4) === '6304' && crc16Pix(s.slice(0, -4)) === s.slice(-4).toUpperCase();
}

// Procura um código Pix no texto (o PDF costuma quebrar o código em várias linhas)
function extrairPix(texto) {
  const variantes = [String(texto).replace(/\r?\n/g, ''), String(texto).replace(/\s+/g, '')];
  for (const v of variantes) {
    let ini = v.indexOf('000201');
    while (ini >= 0) {
      let fim = v.indexOf('6304', ini + 20);
      while (fim >= 0 && fim - ini < 700) {
        const cand = v.substr(ini, fim + 8 - ini);
        if (pixValido(cand)) return cand;
        fim = v.indexOf('6304', fim + 1);
      }
      ini = v.indexOf('000201', ini + 1);
    }
  }
  return null;
}

// Código de barras de 44 dígitos (lido por leitor) -> linha digitável de 47
function barrasParaLinha(b) {
  if (!b || b.length !== 44) return null;
  if (mod11Boleto(b.slice(0, 4) + b.slice(5)) !== Number(b[4])) return null;
  const c1 = b.substr(0, 4) + b.substr(19, 5), c2 = b.substr(24, 10), c3 = b.substr(34, 10);
  return c1 + mod10(c1) + c2 + mod10(c2) + c3 + mod10(c3) + b[4] + b.substr(5, 14);
}

// Fator de vencimento FEBRABAN. Reiniciou em 1000 em 22/02/2025.
function dataPorFator(fator) {
  const dia = 24 * 3600 * 1000;
  const antigo = new Date(new Date(1997, 9, 7).getTime() + fator * dia);
  const novo = new Date(new Date(2025, 1, 22).getTime() + (fator - 1000) * dia);
  const hoje = Date.now();
  return Math.abs(novo - hoje) < Math.abs(antigo - hoje) ? novo : antigo;
}

function formatarLinha47(l) {
  return l.substr(0, 5) + '.' + l.substr(5, 5) + ' ' + l.substr(10, 5) + '.' + l.substr(15, 6) + ' ' +
         l.substr(21, 5) + '.' + l.substr(26, 6) + ' ' + l.substr(32, 1) + ' ' + l.substr(33, 14);
}

function proximoDia(base, dia) {
  const d = new Date(base.getFullYear(), base.getMonth(), dia);
  if (d < base) d.setMonth(d.getMonth() + 1);
  return d;
}

// ===================== AGENDA =====================
function criarLembrete(nome, dados) {
  try {
    const valor = dados.valor ? ' — ' + moeda(dados.valor) : '';
    const ev = CalendarApp.getDefaultCalendar().createAllDayEvent(
      '💰 Vence boleto ' + nome + valor, dados.vencimento,
      { description: dados.linha ? 'Linha digitável: ' + dados.linha : '' });
    ev.removeAllReminders();
    ev.addPopupReminder(60 * 24 * 3); // 3 dias antes
    ev.addPopupReminder(60 * 12);     // na véspera
  } catch (e) { console.warn('Agenda: ' + e); }
}

// ===================== ALERTA DIÁRIO =====================
function enviarAlerta() {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  if (!contas || contas.getLastRow() < 2) return;
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  const limite = new Date(hoje.getTime() + CONFIG.DIAS_ALERTA * 24 * 3600 * 1000);

  const todas = contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).getValues()
    .filter(r => r[5] !== 'Pago' && (r[0] || r[9]));
  const ehDDA = r => String(r[8]).indexOf('DDA') >= 0;
  const recente = r => r[1] instanceof Date && r[1].getTime() >= Date.now() - 864e5;   // chegou nas últimas 24h
  // Só entram na conta as que têm vencimento até o limite (vencendo ou vencidas). Avisos do DDA e
  // e-mails sem vencimento não têm o que pagar no app: aparecem só no dia em que chegam.
  let linhas = todas.filter(r => !ehDDA(r) && r[2] instanceof Date && r[2] <= limite);
  const novosDDA = todas.filter(r => ehDDA(r) && recente(r));
  const novosSemData = todas.filter(r => !ehDDA(r) && !(r[2] instanceof Date) && recente(r));
  const cfgEmp = lerConfigEmpresas();
  const automaticas = linhas.filter(r => (cfgEmp[chaveForn(r[0])] || {}).auto);
  linhas = linhas.filter(r => !(cfgEmp[chaveForn(r[0])] || {}).auto);
  let esperadas = [], aumentos = {};
  try {
    const lista = getContas();
    esperadas = analisarPadroes(lista).filter(e => e.faltam <= 3);
    lista.forEach(x => { if (x.aumento) aumentos[x.id] = x.aumento; });
  } catch (e) { console.warn('Padrões no alerta: ' + e); }
  if (!linhas.length && !esperadas.length && !novosDDA.length && !novosSemData.length) return;
  const htmlNovos = (novosDDA.length ? '<p style="margin-top:18px"><b>Novos boletos no seu CPF/CNPJ (DDA)</b> — confira no app do banco: ' +
      novosDDA.map(r => r[0]).join(', ') + '.</p>' : '') +
    (novosSemData.length ? '<p><b>Chegaram e-mails sem vencimento identificado</b> — abra no app para conferir: ' +
      novosSemData.map(r => r[0]).join(', ') + '.</p>' : '');
  const htmlAuto = !automaticas.length ? '' : '<p style="font-size:13px;color:#666">Saem no pagamento automático (só confira no banco): ' +
    automaticas.map(r => r[0] + (r[3] ? ' ' + moeda(r[3]) : '')).join(', ') + '.</p>';

  const html = linhas.map(r => {
    const venc = r[2] instanceof Date ? r[2] : null;
    const atrasado = venc && venc < hoje;
    const cor = atrasado ? '#c0392b' : '#333';
    return '<tr style="color:' + cor + '"><td>' + r[0] + '</td><td>' +
      (venc ? Utilities.formatDate(venc, Session.getScriptTimeZone(), 'dd/MM/yyyy') : '?') +
      (atrasado ? ' (VENCIDO)' : '') + '</td><td>' + (r[3] ? moeda(r[3]) : '?') +
      (aumentos[String(r[9])] ? '<br><b style="color:#c0392b">↑ ' + aumentos[String(r[9])].pct + '% acima da média (' +
        moeda(aumentos[String(r[9])].media) + ')</b>' : '') +
      '</td><td style="font-family:monospace;font-size:12px">' + (r[4] || '') +
      '</td><td><a href="' + r[7] + '">abrir</a></td></tr>';
  }).join('');

  const htmlEsp = !esperadas.length ? '' :
    '<p style="margin-top:18px"><b>Contas que costumam chegar e ainda não chegaram:</b></p><ul>' +
    esperadas.map(e => '<li>' + e.fornecedor + ' — costuma vencer dia ' + e.dia + ' (~' + moeda(e.valor) + ')' +
      (e.faltam < 0 ? ' <b style="color:#c0392b">já passou do dia</b>' : '') + '</li>').join('') +
    '</ul><p style="font-size:13px;color:#666">Confira se o boleto chegou por outro caminho ou se precisa pedir a segunda via.</p>';
  const vencidas = linhas.filter(r => r[2] < hoje).length;
  const assunto = linhas.length
    ? '💰 ' + linhas.length + ' boleto(s) a pagar nos próximos ' + CONFIG.DIAS_ALERTA + ' dias' + (vencidas ? ' (' + vencidas + ' vencido(s))' : '') +
      (esperadas.length ? ' + ' + esperadas.length + ' esperado(s)' : '')
    : esperadas.length ? '💰 ' + esperadas.length + ' conta(s) esperada(s) ainda não chegaram'
    : '💰 Novos avisos de boleto para conferir';
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: assunto,
    htmlBody: (linhas.length ? '<p>Contas a pagar nos próximos ' + CONFIG.DIAS_ALERTA + ' dias:</p>' +
      '<table cellpadding="6" style="border-collapse:collapse" border="1">' +
      '<tr><th>Fornecedor</th><th>Vencimento</th><th>Valor</th><th>Linha digitável</th><th>E-mail</th></tr>' +
      html + '</table>' : '<p>Nenhuma conta vencendo nos próximos ' + CONFIG.DIAS_ALERTA + ' dias.</p>') +
      htmlEsp + htmlNovos + htmlAuto + '<p><a href="https://nobregadelivery.github.io/centraldosboletos/">Abrir a Central dos Boletos</a> — marque como "Pago" depois de pagar.</p>'
  });
}

function moeda(v) {
  return 'R$ ' + Number(v).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

// ===================== NOTAS FISCAIS EM XML =====================
// Procura e-mails com anexo .xml (NF-e, NFC-e, NFS-e, CT-e), lê os dados principais,
// guarda uma cópia na pasta "Central dos Boletos - XMLs" do Drive (uma subpasta por mês)
// e registra na aba "XMLs". O conteúdo fica também na aba oculta "XMLs (arquivos)",
// para o app conseguir baixar o arquivo de qualquer conta conectada.
const ABA_XML = 'XMLs';
const ABA_XML_ARQ = 'XMLs (arquivos)';
const CAB_XML = ['ID', 'Recebido em', 'Tipo', 'Número', 'Emitente', 'CNPJ/CPF do emitente', 'Destinatário',
                 'Valor', 'Emitida em', 'Chave de acesso', 'Arquivo', 'Remetente', 'Assunto', 'Link do e-mail',
                 'Conta que recebeu', 'Arquivo no Drive', 'Baixado em', 'Lançado na contabilidade em'];
const XML_DIAS_INICIO = 90;   // na primeira busca olha 90 dias para trás
const XML_DIAS_ROTINA = 7;    // nas seguintes, a última semana
const XML_PASTA = 'Central dos Boletos - XMLs';
const XML_PEDACO = 45000;     // uma célula aceita até 50 mil caracteres

function abaXml() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_XML);
  if (!aba) {
    aba = ss.insertSheet(ABA_XML);
    aba.getRange(1, 1, 1, CAB_XML.length).setValues([CAB_XML]).setFontWeight('bold');
    aba.setFrozenRows(1);
    aba.getRange('H2:H').setNumberFormat('R$ #,##0.00');
    ['D2:D', 'F2:F', 'J2:J'].forEach(a => aba.getRange(a).setNumberFormat('@')); // número, CNPJ e chave como texto
  }
  if (aba.getLastColumn() < CAB_XML.length || aba.getRange(1, CAB_XML.length).getValue() === '') {
    aba.getRange(1, 1, 1, CAB_XML.length).setValues([CAB_XML]).setFontWeight('bold');
    aba.getRange('Q2:R').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  return aba;
}
function abaXmlArq() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_XML_ARQ);
  if (!aba) {
    aba = ss.insertSheet(ABA_XML_ARQ);
    aba.getRange(1, 1, 1, 2).setValues([['ID', 'Conteúdo (em pedaços)']]).setFontWeight('bold');
    aba.hideSheet();
  }
  return aba;
}

function buscarXmlsDaRodada() {
  const props = PropertiesService.getScriptProperties();
  const primeira = !props.getProperty('XML_INICIO');
  const n = buscarXmlsComTrava(primeira ? XML_DIAS_INICIO : XML_DIAS_ROTINA);
  props.setProperty('XML_INICIO', String(Date.now()));
  return n;
}

// Uma busca de XML por vez (contas diferentes gravam na mesma planilha)
function buscarXmlsComTrava(dias) {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(150000)) return 0;
  try {
    removerXmlsRepetidos();
    try { relerXmlsSemDados(); } catch (e) { console.warn(e); }
    try { parcelasDosXmlsAntigos(); } catch (e) { console.warn('Parcelas antigas: ' + e); }
    try { renomearContasDaNota(); } catch (e) { console.warn('Renomear: ' + e); }
    const n = buscarXmls(dias);
    let nf = 0;
    try {
      const props = PropertiesService.getScriptProperties();
      nf = buscarNfse(props.getProperty('NFSE_INICIO') ? dias : XML_DIAS_INICIO);
      props.setProperty('NFSE_INICIO', String(Date.now()));
    } catch (e) { console.warn('NFS-e: ' + e); }
    ULTIMA_BUSCA_NOTAS = { xml: n, nfse: nf };
    return n + nf;
  } finally { lock.releaseLock(); }
}

function removerXmlsRepetidos() {
  [abaXml(), abaXmlArq()].forEach(aba => {
    const n = aba.getLastRow() - 1;
    if (n < 2) return;
    const ids = aba.getRange(2, 1, n, 1).getValues().map(r => String(r[0]));
    const vistos = new Set(), apagar = [];
    ids.forEach((id, i) => { if (vistos.has(id)) apagar.push(i + 2); else vistos.add(id); });
    apagar.reverse().forEach(l => aba.deleteRow(l));
  });
}

// Lê de novo os XMLs que ficaram sem dados (formatos que o app aprendeu depois)
function relerXmlsSemDados() {
  const aba = abaXml(), arq = abaXmlArq();
  const n = aba.getLastRow() - 1, na = arq.getLastRow() - 1;
  if (n < 1 || na < 1) return;
  const linhas = aba.getRange(2, 1, n, 10).getValues();
  const ids = arq.getRange(2, 1, na, 1).getValues().map(r => String(r[0]));
  linhas.forEach((r, i) => {
    if (String(r[2]) !== 'XML') return;
    const j = ids.indexOf(String(r[0]));
    if (j < 0) return;
    const texto = arq.getRange(j + 2, 2, 1, Math.max(1, arq.getLastColumn() - 1)).getValues()[0].join('');
    const d = lerXmlFiscal(texto);
    if (d.tipo === 'XML') return;
    aba.getRange(i + 2, 3, 1, 8).setValues([[d.tipo, d.numero, d.emitente || r[4], d.cnpjEmit, d.destinatario,
      d.valor === null ? '' : d.valor, d.emissao || '', d.chave]]);
  });
}

function buscarXmls(dias) {
  const aba = abaXml();
  const n = aba.getLastRow() - 1;
  const linhas = n > 0 ? aba.getRange(2, 1, n, CAB_XML.length).getValues() : [];
  const ids = new Set(linhas.map(r => String(r[0])));
  const chaves = new Set(linhas.filter(r => r[9]).map(r => String(r[9]) + '|' + String(r[2])));
  const eu = minhaConta();
  const inicio = Date.now();

  const q = 'has:attachment filename:xml newer_than:' + dias + 'd -in:chats';
  const novas = [];
  const parcelasNovas = [];
  const conteudos = [];
  for (const th of GmailApp.search(q, 0, 100)) {
    if (Date.now() - inicio > 240000) break; // não passa do tempo limite do Google
    for (const msg of th.getMessages()) {
      let anexos = [];
      try { anexos = msg.getAttachments({ includeInlineImages: false }); } catch (e) { continue; }
      anexos.forEach((a, i) => {
        const nomeArq = a.getName();
        if (!/\.xml$/i.test(nomeArq) && !/xml/i.test(a.getContentType())) return;
        const id = msg.getId() + '#' + i;
        if (ids.has(id)) return;
        let texto = '';
        try { texto = a.getDataAsString('UTF-8'); } catch (e) { return; }
        if (/encoding=["']ISO-8859-1["']/i.test(texto.slice(0, 200))) {
          try { texto = a.getDataAsString('ISO-8859-1'); } catch (e) {}
        }
        const d = lerXmlFiscal(texto);
        if (d.chave && chaves.has(d.chave + '|' + d.tipo)) { ids.add(id); return; } // mesma nota em outro e-mail
        const de = String(msg.getFrom());
        let linkDrive = '';
        try { linkDrive = salvarXmlNoDrive(a.copyBlob(), d, msg.getDate()); } catch (e) { console.warn('Drive XML: ' + e); }
        const emailDe = (de.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/) || [''])[0].toLowerCase();
        novas.push([id, msg.getDate(), d.tipo, d.numero, d.emitente || de.replace(/<.*>/, '').replace(/"/g, '').trim() || emailDe,
                    d.cnpjEmit, d.destinatario, d.valor === null ? '' : d.valor, d.emissao || '', d.chave,
                    nomeArq, (de.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/) || [''])[0].toLowerCase(),
                    String(msg.getSubject() || '').slice(0, 150),
                    'https://mail.google.com/mail/?authuser=' + encodeURIComponent(eu) + '#all/' + th.getId(),
                    contaDestino(msg), linkDrive]);
        conteudos.push([id, texto]);
        ids.add(id);
        if (d.chave) chaves.add(d.chave + '|' + d.tipo);
        if (d.parcelas && d.parcelas.length) parcelasNovas.push({ d: d, remetente: emailDe, recebido: msg.getDate(),
          link: 'https://mail.google.com/mail/?authuser=' + encodeURIComponent(eu) + '#all/' + th.getId(), conta: contaDestino(msg) });
      });
    }
  }
  if (novas.length) {
    novas.forEach(r => aba.appendRow(r));
    const arq = abaXmlArq();
    conteudos.forEach(([id, texto]) => {
      const pedacos = [];
      for (let i = 0; i < texto.length; i += XML_PEDACO) pedacos.push(texto.slice(i, i + XML_PEDACO));
      arq.appendRow([id].concat(pedacos));
    });
  }
  if (parcelasNovas.length) { try { criarContasDasParcelas(parcelasNovas); } catch (e) { console.warn('Parcelas: ' + e); } }
  return novas.length;
}

// ---------- Contas a pagar criadas pelas parcelas da NF-e ----------
// Só parcelas que ainda vão vencer. Se já existe uma conta com o mesmo valor e vencimento
// parecido (até 5 dias), entende que é o boleto dessa parcela e não duplica.
const DIAS_JUNTAR = 5;
function criarContasDasParcelas(itens) {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  if (!contas) return 0;
  const n = contas.getLastRow() - 1;
  const vals = n > 0 ? contas.getRange(2, 1, n, CAB_CONTAS.length).getValues() : [];
  const ids = new Set(vals.map(r => String(r[9])));
  lerIdsArquivados().forEach(i => ids.add(i));
  const acharNome = nomeDoFornecedor();
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  const novas = [];
  itens.forEach(it => {
    const d = it.d, total = d.parcelas.length;
    const nome = acharNome(it.remetente) || nomeCurto(d.emitente) || it.remetente;
    d.parcelas.forEach(p => {
      if (p.venc < hoje) return;                               // parcela antiga: não cobra
      const id = 'nfe-' + d.chave + '-' + p.n;
      if (ids.has(id)) return;
      const par = vals.find(r => mesmaConta(r[3], r[2], p.valor, p.venc));
      if (par) {                                               // o boleto já está lá: só anota a nota
        if (!par[11]) { const l = linhaDaConta(contas, par[9]); if (l > 0) contas.getRange(l, 12).setValue('NF-e nº ' + d.numero); }
        return;
      }
      novas.push([nome, it.recebido, p.venc, p.valor, '', 'A pagar',
                  'NF-e nº ' + d.numero + (total > 1 ? ' · parcela ' + p.n + ' de ' + total : ''),
                  it.link, 'XML da NF-e', id, '', 'Pela nota fiscal; o boleto pode chegar depois', it.conta, '']);
      ids.add(id);
    });
  });
  if (novas.length) {
    novas.forEach(r => contas.appendRow(r));
    contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).sort({ column: 3, ascending: true });
  }
  return novas.length;
}
// Nome cadastrado da empresa pelo e-mail exato ou, se não houver, pelo domínio (ex.: @ultragaz.com.br)
const DOMINIOS_COMUNS = /^(gmail|googlemail|hotmail|outlook|live|yahoo|icloud|uol|bol|terra|ig)\./;
function nomeDoFornecedor() {
  const porEmail = {}, porDominio = {};
  getFornecedores().forEach(f => {
    const e = String(f.email || '').toLowerCase().trim();
    if (!e) return;
    if (!porEmail[e]) porEmail[e] = f.nome;
    const dom = e.split('@')[1];
    if (dom && !DOMINIOS_COMUNS.test(dom) && !porDominio[dom]) porDominio[dom] = f.nome;
  });
  return email => {
    const e = String(email || '').toLowerCase().trim();
    return porEmail[e] || porDominio[e.split('@')[1]] || '';
  };
}

// Uma vez só: corrige o nome das contas criadas pela NF-e usando o domínio do remetente
function renomearContasDaNota() {
  const props = PropertiesService.getScriptProperties();
  if (CONFIG.PLANILHA_PRINCIPAL || props.getProperty('RENOMEAR_NFE_OK')) return;
  const contas = planilha().getSheetByName(ABA_CONTAS), xml = planilha().getSheetByName(ABA_XML);
  if (contas && xml && contas.getLastRow() > 1 && xml.getLastRow() > 1) {
    const remPorChave = {};
    xml.getRange(2, 1, xml.getLastRow() - 1, CAB_XML.length).getValues().forEach(r => { if (r[9]) remPorChave[String(r[9])] = String(r[11]); });
    const acharNome = nomeDoFornecedor();
    const vals = contas.getRange(2, 1, contas.getLastRow() - 1, 10).getValues();
    vals.forEach((r, i) => {
      const m = String(r[9]).match(/^nfe-(\d{44})-/);
      if (!m) return;
      const nome = acharNome(remPorChave[m[1]]);
      if (nome && nome !== r[0]) contas.getRange(i + 2, 1).setValue(nome);
    });
  }
  props.setProperty('RENOMEAR_NFE_OK', '1');
}

function mesmaConta(valorA, vencA, valorB, vencB) {
  if (typeof valorA !== 'number' || typeof valorB !== 'number') return false;
  if (Math.abs(valorA - valorB) > 0.009) return false;
  if (!(vencA instanceof Date) || !(vencB instanceof Date)) return false;
  return Math.abs(vencA.getTime() - vencB.getTime()) <= DIAS_JUNTAR * 864e5;
}
function nomeCurto(razao) {
  return String(razao || '').replace(/\s+(S\.?\/?A\.?|LTDA\.?|ME|EPP|EIRELI)\b.*$/i, '').trim().slice(0, 40);
}

function salvarXmlNoDrive(blob, d, data) {
  const raiz = pastaPorNome(DriveApp.getRootFolder(), XML_PASTA);
  const mes = Utilities.formatDate(d.emissao instanceof Date ? d.emissao : data, Session.getScriptTimeZone(), 'yyyy-MM');
  const pasta = pastaPorNome(raiz, mes);
  const nome = blob.getName();
  const existe = pasta.getFilesByName(nome);
  if (existe.hasNext()) return existe.next().getUrl();
  return pasta.createFile(blob).getUrl();
}
function pastaPorNome(mae, nome) {
  const it = mae.getFoldersByName(nome);
  return it.hasNext() ? it.next() : mae.createFolder(nome);
}

// Lê os campos principais dos XMLs fiscais mais comuns, sem depender do formato exato
function lerXmlFiscal(texto) {
  const r = { tipo: 'XML', numero: '', emitente: '', cnpjEmit: '', destinatario: '', valor: null, emissao: null, chave: '' };
  let raiz;
  try { raiz = XmlService.parse(String(texto).replace(/^﻿/, '')).getRootElement(); }
  catch (e) { r.tipo = 'XML (não lido)'; return r; }

  const todos = [];
  (function andar(el) { todos.push(el); el.getChildren().forEach(andar); })(raiz);
  const achar = (nome, dentro) => {
    const lista = dentro ? descendentes(dentro) : todos;
    return lista.find(e => e.getName() === nome) || null;
  };
  const txt = (nome, dentro) => { const e = achar(nome, dentro); return e ? e.getText().trim() : ''; };
  const num = s => { const v = parseFloat(String(s).replace(',', '.')); return isNaN(v) ? null : v; };
  const data = s => { if (!s) return null; const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
  const doc = el => el ? (txt('CNPJ', el) || txt('Cnpj', el) || txt('CPF', el) || txt('Cpf', el)) : '';
  const nomeRaiz = raiz.getName();
  const tem = n => todos.some(e => e.getName() === n);

  if (tem('infNFe')) {                                   // NF-e (55) e NFC-e (65)
    const inf = achar('infNFe');
    const mod = txt('mod', inf);
    r.tipo = mod === '65' ? 'NFC-e' : 'NF-e';
    r.numero = txt('nNF', inf) + (txt('serie', inf) ? ' / série ' + txt('serie', inf) : '');
    const emit = achar('emit', inf), dest = achar('dest', inf);
    r.emitente = emit ? txt('xNome', emit) : '';
    r.cnpjEmit = doc(emit);
    r.destinatario = dest ? txt('xNome', dest) : '';
    r.valor = num(txt('vNF', inf));
    r.emissao = data(txt('dhEmi', inf) || txt('dEmi', inf));
    const idAttr = inf.getAttribute('Id');
    r.chave = (idAttr ? idAttr.getValue() : '').replace(/\D/g, '') || txt('chNFe');
    // Parcelas da cobrança (duplicatas): número, vencimento e valor de cada boleto da nota
    r.parcelas = descendentes(inf).filter(e => e.getName() === 'dup').map((e, i) => ({
      n: txt('nDup', e) || String(i + 1), venc: data(txt('dVenc', e)), valor: num(txt('vDup', e))
    })).filter(p => p.venc && p.valor);
  } else if (tem('infCte')) {                            // CT-e
    const inf = achar('infCte');
    r.tipo = 'CT-e';
    r.numero = txt('nCT', inf);
    const emit = achar('emit', inf), dest = achar('dest', inf) || achar('rem', inf);
    r.emitente = emit ? txt('xNome', emit) : '';
    r.cnpjEmit = doc(emit);
    r.destinatario = dest ? txt('xNome', dest) : '';
    r.valor = num(txt('vTPrest', inf));
    r.emissao = data(txt('dhEmi', inf));
    const idAttr = inf.getAttribute('Id');
    r.chave = (idAttr ? idAttr.getValue() : '').replace(/\D/g, '');
  } else if (tem('infNFSe')) {                           // NFS-e padrão nacional
    const inf = achar('infNFSe');
    r.tipo = 'NFS-e';
    r.numero = txt('nNFSe', inf);
    const emit = achar('emit', inf), toma = achar('toma', inf);
    r.emitente = emit ? txt('xNome', emit) : '';
    r.cnpjEmit = doc(emit);
    r.destinatario = toma ? txt('xNome', toma) : '';
    r.valor = num(txt('vLiq', inf)) ?? num(txt('vServ', inf));
    r.emissao = data(txt('dhEmi', inf) || txt('dhProc', inf));
    const idAttr = inf.getAttribute('Id');
    r.chave = (idAttr ? idAttr.getValue() : '').replace(/\D/g, '');
  } else if (tem('InfNfse') || tem('Nfse') || /nfse/i.test(nomeRaiz)) { // NFS-e municipal (ABRASF e parecidos)
    const inf = achar('InfNfse') || raiz;
    r.tipo = 'NFS-e';
    r.numero = txt('Numero', inf) || txt('NumeroNfse', inf);
    const prest = achar('PrestadorServico', inf) || achar('Prestador', inf);
    const toma = achar('TomadorServico', inf) || achar('Tomador', inf);
    r.emitente = prest ? (txt('RazaoSocial', prest) || txt('NomeFantasia', prest)) : '';
    r.cnpjEmit = doc(prest);
    r.destinatario = toma ? txt('RazaoSocial', toma) : '';
    r.valor = num(txt('ValorLiquidoNfse', inf)) ?? num(txt('ValorServicos', inf));
    r.emissao = data(txt('DataEmissao', inf) || txt('DataEmissaoNfse', inf));
    r.chave = txt('CodigoVerificacao', inf) ? 'NFSe-' + r.cnpjEmit + '-' + r.numero : '';
  } else if (tem('InfDeclaracaoPrestacaoServico') || tem('InfRps')) { // RPS (pedido de NFS-e) em lote
    const inf = achar('InfDeclaracaoPrestacaoServico') || achar('InfRps');
    r.tipo = 'RPS (NFS-e)';
    const idRps = achar('IdentificacaoRps', inf);
    r.numero = idRps ? txt('Numero', idRps) + (txt('Serie', idRps) ? ' / série ' + txt('Serie', idRps) : '') : '';
    const prest = achar('Prestador', inf) || achar('Prestador') || achar('PrestadorServico', inf);
    const toma = achar('TomadorServico', inf) || achar('Tomador', inf);
    r.emitente = prest ? (txt('RazaoSocial', prest) || txt('NomeFantasia', prest)) : '';
    r.cnpjEmit = doc(prest);
    r.destinatario = toma ? txt('RazaoSocial', toma) : '';
    r.valor = num(txt('ValorServicos', inf));
    r.emissao = data(txt('DataEmissao', inf) || txt('Competencia', inf));
    r.chave = r.cnpjEmit && r.numero ? 'RPS-' + r.cnpjEmit + '-' + r.numero : '';
  } else if (tem('infEvento')) {                         // cancelamento, carta de correção etc.
    const inf = achar('infEvento');
    const desc = txt('descEvento', inf) || txt('xEvento', inf) || 'Evento';
    r.tipo = 'Evento: ' + desc;
    r.chave = txt('chNFe', inf) || txt('chCTe', inf);
    r.numero = r.chave ? r.chave.substr(25, 9).replace(/^0+/, '') : '';
    r.cnpjEmit = txt('CNPJ', inf);
    r.emissao = data(txt('dhEvento', inf));
  }
  return r;
}
function descendentes(el) {
  const out = [];
  (function andar(e) { e.getChildren().forEach(f => { out.push(f); andar(f); }); })(el);
  return out;
}

function getXmls() {
  const aba = planilha().getSheetByName(ABA_XML);
  if (!aba || aba.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  const fmt = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  return aba.getRange(2, 1, aba.getLastRow() - 1, CAB_XML.length).getValues().filter(r => r[0]).map(r => ({
    id: String(r[0]), recebido: fmt(r[1]), tipo: String(r[2]), numero: String(r[3]), emitente: String(r[4]),
    cnpj: String(r[5]), destinatario: String(r[6]), valor: typeof r[7] === 'number' ? r[7] : null,
    emissao: fmt(r[8]), chave: String(r[9]), arquivo: String(r[10]), remetente: String(r[11]),
    assunto: String(r[12]), link: String(r[13]), conta: String(r[14]), drive: String(r[15]),
    baixado: r[16] instanceof Date ? Utilities.formatDate(r[16], tz, "yyyy-MM-dd'T'HH:mm") : '',
    lancado: r[17] instanceof Date ? Utilities.formatDate(r[17], tz, "yyyy-MM-dd'T'HH:mm") : ''
  })).sort((a, b) => ((b.emissao || b.recebido) > (a.emissao || a.recebido) ? 1 : -1));
}

function getXml(id) {
  const aba = planilha().getSheetByName(ABA_XML_ARQ);
  if (aba && aba.getLastRow() > 1) {
    const ids = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
    const i = ids.indexOf(String(id));
    if (i >= 0) {
      const lin = aba.getRange(i + 2, 1, 1, aba.getLastColumn()).getValues()[0];
      const reg = getXmls().find(x => x.id === String(id));
      const quando = marcarXml(id, 17, new Date());          // registra o download
      return { nome: reg ? reg.arquivo : 'nota.xml', conteudo: lin.slice(1).join(''), baixado: quando };
    }
  }
  throw new Error('Não encontrei o conteúdo deste XML.');
}

// ===================== PADRÕES: HISTÓRICO, AUMENTOS E CONTAS ESPERADAS =====================
// Os pagos saem da aba Contas depois de 30 dias; antes disso, fornecedor, vencimento e valor
// ficam guardados na aba oculta "Histórico de valores", para comparar mês a mês.
const ABA_HIST = 'Histórico de valores';
const AUMENTO_MIN = 0.15;     // 15% acima da média
const AUMENTO_MIN_REAIS = 5;  // e pelo menos R$ 5 a mais

function abaHistorico() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_HIST);
  if (!aba) {
    aba = ss.insertSheet(ABA_HIST);
    aba.getRange(1, 1, 1, 5).setValues([['ID', 'Fornecedor', 'Vencimento', 'Valor', 'Pago em']]).setFontWeight('bold');
    aba.setFrozenRows(1);
    try { aba.hideSheet(); } catch (e) {}
  }
  return aba;
}

function guardarNoHistorico(linhas) {
  const boas = linhas.filter(r => typeof r[3] === 'number' && r[2] instanceof Date && String(r[8]).indexOf('DDA') < 0);
  if (!boas.length) return;
  const aba = abaHistorico();
  const ja = new Set(aba.getLastRow() > 1 ? aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : []);
  const novas = boas.filter(r => !ja.has(String(r[9]))).map(r => [String(r[9]), r[0], r[2], r[3], r[13] || '']);
  if (novas.length) aba.getRange(aba.getLastRow() + 1, 1, novas.length, 5).setValues(novas);
}

function chaveForn(nome) {
  return String(nome || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
}

// Junta histórico + contas atuais e marca em cada conta: aumento de valor e últimos valores.
// Devolve a lista de contas que costumam chegar todo mês e ainda não chegaram.
function analisarPadroes(contas, hojeTeste) {
  const tz = Session.getScriptTimeZone();
  const fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const pontos = {};   // chave -> [{id, nome, d: 'yyyy-mm-dd', v}]
  const add = (id, nome, d, v) => {
    if (!d || typeof v !== 'number' || !(v > 0)) return;
    const k = chaveForn(nome);
    if (!k) return;
    (pontos[k] = pontos[k] || []);
    if (!pontos[k].some(p => p.id === id)) pontos[k].push({ id: id, nome: nome, d: d, v: v });
  };
  const aba = planilha().getSheetByName(ABA_HIST);
  if (aba && aba.getLastRow() > 1)
    aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues().forEach(r => {
      if (r[2] instanceof Date) add(String(r[0]), String(r[1]), fmt(r[2]), r[3]);
    });
  contas.forEach(c => { if (c.origem.indexOf('DDA') < 0) add(c.id, c.fornecedor, c.vencimento, c.valor); });
  Object.keys(pontos).forEach(k => pontos[k].sort((a, b) => a.d < b.d ? -1 : 1));

  // Aumento de valor e últimos valores
  contas.forEach(c => {
    const lista = pontos[chaveForn(c.fornecedor)] || [];
    const antes = lista.filter(p => p.id !== c.id && (!c.vencimento || p.d < c.vencimento));
    c.historico = antes.slice(-6).reverse().map(p => ({ d: p.d, v: p.v }));
    if (c.status !== 'Pago' && typeof c.valor === 'number' && antes.length >= 2) {
      const ult = antes.slice(-3);
      const media = ult.reduce((s, p) => s + p.v, 0) / ult.length;
      if (c.valor > media * (1 + AUMENTO_MIN) && c.valor - media >= AUMENTO_MIN_REAIS)
        c.aumento = { pct: Math.round((c.valor / media - 1) * 100), media: Math.round(media * 100) / 100 };
    }
  });

  // Contas esperadas: apareceram em pelo menos 2 dos 3 últimos meses (incluindo o mês passado)
  const hoje = hojeTeste ? new Date(hojeTeste) : new Date(); hoje.setHours(0, 0, 0, 0);
  const mesAtual = fmt(hoje).slice(0, 7);
  const mesesAtras = n => { const d = new Date(hoje.getFullYear(), hoje.getMonth() - n, 1); return fmt(d).slice(0, 7); };
  const ultimos3 = [mesesAtras(1), mesesAtras(2), mesesAtras(3)];
  const dispensadas = JSON.parse(PropertiesService.getScriptProperties().getProperty('ESPERADAS_DISPENSADAS') || '{}');
  const esperadas = [];
  Object.keys(pontos).forEach(k => {
    const lista = pontos[k];
    const meses = new Set(lista.map(p => p.d.slice(0, 7)));
    if (!meses.has(ultimos3[0]) || ultimos3.filter(m => meses.has(m)).length < 2) return;
    const recentes = lista.filter(p => ultimos3.indexOf(p.d.slice(0, 7)) >= 0);
    const diasMes = recentes.map(p => +p.d.slice(8, 10)).sort((a, b) => a - b);
    const dia = diasMes[Math.floor(diasMes.length / 2)];
    const ultimoDia = new Date(hoje.getFullYear(), hoje.getMonth() + 1, 0).getDate();
    const previsto = new Date(hoje.getFullYear(), hoje.getMonth(), Math.min(dia, ultimoDia));
    const faltam = Math.round((previsto - hoje) / 864e5);
    if (faltam > 5 || faltam < -10) return;                     // mostra de 5 dias antes até 10 dias depois
    const chegou = lista.some(p => Math.abs(new Date(p.d + 'T00:00:00') - previsto) <= 12 * 864e5);
    if (chegou || dispensadas[k + '|' + mesAtual]) return;
    const valores = recentes.map(p => p.v).sort((a, b) => a - b);
    esperadas.push({ chave: k, mes: mesAtual, fornecedor: lista[lista.length - 1].nome, dia: dia,
                     previsto: fmt(previsto), faltam: faltam, valor: valores[Math.floor(valores.length / 2)] });
  });
  esperadas.sort((a, b) => a.faltam - b.faltam);
  return esperadas;
}

function dispensarEsperada(chave, mes) {
  const props = PropertiesService.getScriptProperties();
  const d = JSON.parse(props.getProperty('ESPERADAS_DISPENSADAS') || '{}');
  d[String(chave) + '|' + String(mes)] = Date.now();
  Object.keys(d).forEach(k => { if (d[k] < Date.now() - 120 * 864e5) delete d[k]; });
  props.setProperty('ESPERADAS_DISPENSADAS', JSON.stringify(d));
}

// Uma vez só: cria as contas das parcelas futuras das NF-e que já estavam registradas
function parcelasDosXmlsAntigos() {
  const props = PropertiesService.getScriptProperties();
  if (CONFIG.PLANILHA_PRINCIPAL || props.getProperty('PARCELAS_ANTIGAS_OK')) return 0;
  const aba = planilha().getSheetByName(ABA_XML), arq = planilha().getSheetByName(ABA_XML_ARQ);
  if (!aba || !arq || aba.getLastRow() < 2 || arq.getLastRow() < 2) { props.setProperty('PARCELAS_ANTIGAS_OK', '1'); return 0; }
  const regs = aba.getRange(2, 1, aba.getLastRow() - 1, CAB_XML.length).getValues();
  const conteudo = {};
  arq.getRange(2, 1, arq.getLastRow() - 1, Math.max(2, arq.getLastColumn())).getValues()
     .forEach(r => { conteudo[String(r[0])] = r.slice(1).join(''); });
  const itens = [];
  regs.forEach(r => {
    if (String(r[2]) !== 'NF-e' || !conteudo[String(r[0])]) return;
    const d = lerXmlFiscal(conteudo[String(r[0])]);
    if (d.parcelas && d.parcelas.length)
      itens.push({ d: d, remetente: String(r[11]).toLowerCase(), recebido: r[1], link: String(r[13]), conta: String(r[14]) });
  });
  const n = itens.length ? criarContasDasParcelas(itens) : 0;
  props.setProperty('PARCELAS_ANTIGAS_OK', '1');
  return n;
}

// ===================== CONFIGURAÇÕES POR EMPRESA =====================
// Por empresa (pelo nome): categoria (Empresa ou Casa) e se é paga sozinha (débito automático / Pix Automático)
function lerConfigEmpresas() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('CONFIG_EMPRESAS') || '{}');
}
function definirEmpresa(nome, cfg) {
  const k = chaveForn(nome);
  if (!k) throw new Error('Empresa sem nome.');
  const todas = lerConfigEmpresas();
  const atual = todas[k] || {};
  if (cfg && 'cat' in cfg) atual.cat = ['Empresa', 'Casa'].indexOf(cfg.cat) >= 0 ? cfg.cat : '';
  if (cfg && 'auto' in cfg) atual.auto = !!cfg.auto;
  atual.nome = String(nome).slice(0, 60);
  if (!atual.cat && !atual.auto) delete todas[k]; else todas[k] = atual;
  PropertiesService.getScriptProperties().setProperty('CONFIG_EMPRESAS', JSON.stringify(todas));
}

// Contas de empresas com pagamento automático viram "Pago" no dia seguinte ao vencimento
function pagarAutomaticas() {
  if (CONFIG.PLANILHA_PRINCIPAL) return 0;
  const cfg = lerConfigEmpresas();
  if (!Object.keys(cfg).some(k => cfg[k].auto)) return 0;
  const contas = planilha().getSheetByName(ABA_CONTAS);
  if (!contas || contas.getLastRow() < 2) return 0;
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  const vals = contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).getValues();
  let n = 0;
  vals.forEach((r, i) => {
    if (r[5] === 'Pago' || !(r[2] instanceof Date) || r[2] >= hoje || !(cfg[chaveForn(r[0])] || {}).auto) return;
    contas.getRange(i + 2, 6).setValue('Pago');
    contas.getRange(i + 2, 12).setValue((r[11] ? r[11] + ' · ' : '') + 'pago automaticamente (confira no banco)');
    contas.getRange(i + 2, 14).setValue(new Date());
    n++;
  });
  return n;
}

// ===================== CONTAS FIXAS (REPETEM TODO MÊS) =====================
// Aluguel, condomínio, salários: não chegam por e-mail. A conta de cada mês é criada 15 dias antes do vencimento.
const ABA_FIXAS = 'Contas fixas';
const DIAS_ANTES_FIXA = 15;
function abaFixas() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_FIXAS);
  if (!aba) {
    aba = ss.insertSheet(ABA_FIXAS);
    aba.getRange(1, 1, 1, 7).setValues([['ID', 'Nome', 'Valor', 'Dia do vencimento', 'Observação', 'Ativa', 'Criada em']]).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}
function getFixas() {
  const aba = planilha().getSheetByName(ABA_FIXAS);
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues()
    .filter(r => r[0] && r[5] !== false && String(r[5]).toLowerCase() !== 'não')
    .map(r => ({ id: String(r[0]), nome: String(r[1]), valor: typeof r[2] === 'number' ? r[2] : null,
                 dia: Number(r[3]) || 1, obs: String(r[4] || '') }));
}
function vencDaFixa(dia, ano, mes) {
  const ultimo = new Date(ano, mes + 1, 0).getDate();
  return new Date(ano, mes, Math.min(dia, ultimo));
}
function adicionarFixa(f) {
  const nome = String(f.nome || '').trim().slice(0, 60);
  if (!nome) throw new Error('Informe o nome da conta fixa.');
  const p = String(f.vencimento || '').split('-');
  if (p.length !== 3) throw new Error('Informe o primeiro vencimento.');
  const primeiro = new Date(+p[0], +p[1] - 1, +p[2]);
  const valor = f.valor != null && f.valor !== '' && !isNaN(f.valor) ? Number(f.valor) : '';
  const id = 'F' + Date.now().toString(36);
  abaFixas().appendRow([id, nome, valor, primeiro.getDate(), String(f.obs || '').slice(0, 200), true, new Date()]);
  // a primeira já entra agora, com a data informada
  const contas = planilha().getSheetByName(ABA_CONTAS);
  garantirCabecalho(contas);
  const mes = Utilities.formatDate(primeiro, Session.getScriptTimeZone(), 'yyyy-MM');
  contas.appendRow([nome, new Date(), primeiro, valor, '', 'A pagar', 'Conta fixa mensal', '', 'conta fixa',
                    'fixa-' + id + '-' + mes, '', String(f.obs || ''), '', '']);
  contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).sort({ column: 3, ascending: true });
  if (CONFIG.CRIAR_EVENTO_AGENDA) try { criarLembrete(nome, { vencimento: primeiro, valor: valor, linha: '' }); } catch (e) {}
  return id;
}
function pararFixa(id) {
  const aba = planilha().getSheetByName(ABA_FIXAS);
  if (!aba || aba.getLastRow() < 2) return;
  const ids = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i >= 0) aba.getRange(i + 2, 6).setValue(false);
}
function gerarContasFixas(hojeTeste) {
  if (CONFIG.PLANILHA_PRINCIPAL) return 0;
  const fixas = getFixas();
  if (!fixas.length) return 0;
  const contas = planilha().getSheetByName(ABA_CONTAS);
  const n = contas.getLastRow() - 1;
  const ids = new Set(n > 0 ? contas.getRange(2, 10, n, 1).getValues().map(r => String(r[0])) : []);
  lerIdsArquivados().forEach(i => ids.add(i));
  const criadas = {};
  const aba = planilha().getSheetByName(ABA_FIXAS);
  aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues().forEach(r => { if (r[6] instanceof Date) criadas[String(r[0])] = r[6]; });
  const tz = Session.getScriptTimeZone();
  const hoje = hojeTeste ? new Date(hojeTeste) : new Date(); hoje.setHours(0, 0, 0, 0);
  const novas = [];
  fixas.forEach(f => {
    [0, 1].forEach(soma => {
      const venc = vencDaFixa(f.dia, hoje.getFullYear(), hoje.getMonth() + soma);
      const id = 'fixa-' + f.id + '-' + Utilities.formatDate(venc, tz, 'yyyy-MM');
      if (ids.has(id)) return;
      if ((venc - hoje) / 864e5 > DIAS_ANTES_FIXA) return;       // ainda falta muito
      const criada = criadas[f.id]; if (criada && venc < new Date(criada.getFullYear(), criada.getMonth(), criada.getDate())) return;
      if ((hoje - venc) / 864e5 > 20) return;                   // mês já passou faz tempo
      novas.push([f.nome, new Date(), venc, f.valor === null ? '' : f.valor, '', 'A pagar', 'Conta fixa mensal', '',
                  'conta fixa', id, '', f.obs, '', '']);
      ids.add(id);
    });
  });
  if (novas.length) {
    novas.forEach(r => contas.appendRow(r));
    contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).sort({ column: 3, ascending: true });
  }
  return novas.length;
}

// Grava data/hora numa coluna da aba XMLs (17 = baixado, 18 = lançado na contabilidade)
function marcarXml(id, coluna, valor) {
  const aba = abaXml();
  if (aba.getLastRow() < 2) return '';
  const ids = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i < 0) throw new Error('Nota não encontrada.');
  aba.getRange(i + 2, coluna).setValue(valor);
  return valor instanceof Date ? Utilities.formatDate(valor, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm") : '';
}

// ===================== BAIXA AUTOMÁTICA PELO COMPROVANTE =====================
// Quando o banco manda o comprovante por e-mail, a conta correspondente é marcada como paga.
// Os remetentes ficam na aba "Comprovantes" da planilha principal (as contas extras também leem).
// Casamento: 1) pelo código do boleto (linha digitável / código de barras) que aparecer no comprovante;
//            2) se não houver código, pelo valor exato, quando só uma conta em aberto tiver esse valor
//               e vencer até 10 dias antes ou depois do pagamento.
const ABA_COMPROV = 'Comprovantes';
function abaComprovantes() {
  const ss = planilha();
  let aba = ss.getSheetByName(ABA_COMPROV);
  if (!aba) {
    aba = ss.insertSheet(ABA_COMPROV);
    aba.getRange(1, 1, 1, 3).setValues([['E-mail do banco', 'Palavra no assunto (opcional)', 'Nome']]).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}
function getRemetentesComprovante() {
  const aba = planilha().getSheetByName(ABA_COMPROV);
  if (!aba || aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, 3).getValues().filter(r => r[0])
    .map(r => ({ email: String(r[0]).trim().toLowerCase(), assunto: String(r[1] || ''), nome: String(r[2] || '') }));
}
function adicionarRemetenteComprovante(r) {
  const email = String(r.email || '').trim().toLowerCase();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('E-mail inválido.');
  if (getRemetentesComprovante().some(x => x.email === email && x.assunto === String(r.assunto || ''))) return;
  abaComprovantes().appendRow([email, String(r.assunto || '').slice(0, 80), String(r.nome || '').slice(0, 40)]);
}
function removerRemetenteComprovante(email) {
  const aba = planilha().getSheetByName(ABA_COMPROV);
  if (!aba || aba.getLastRow() < 2) return;
  const vals = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).trim().toLowerCase() === String(email).toLowerCase()) aba.deleteRow(i + 2);
}

function darBaixaPorComprovantes() {
  const rem = getRemetentesComprovante();
  if (!rem.length) return 0;
  const contas = planilha().getSheetByName(ABA_CONTAS);
  if (!contas || contas.getLastRow() < 2) return 0;
  const lidos = new Set(lerIdsArquivados());
  const vals = contas.getRange(2, 1, contas.getLastRow() - 1, CAB_CONTAS.length).getValues();
  let n = 0;
  rem.forEach(r => {
    const q = 'from:' + r.email + (r.assunto ? ' subject:"' + r.assunto.replace(/"/g, '') + '"' : '') + ' newer_than:10d';
    GmailApp.search(q, 0, 30).forEach(th => th.getMessages().forEach(msg => {
      const idc = 'comp-' + msg.getId();
      if (lidos.has(idc)) return;
      const comp = lerComprovante(msg.getPlainBody() || '', msg.getSubject() || '');
      const i = acharContaDoComprovante(vals, comp, msg.getDate());
      if (i >= 0) {
        contas.getRange(i + 2, 6).setValue('Pago');
        contas.getRange(i + 2, 12).setValue((vals[i][11] ? vals[i][11] + ' · ' : '') + 'baixa pelo comprovante de ' +
          Utilities.formatDate(msg.getDate(), Session.getScriptTimeZone(), 'dd/MM'));
        contas.getRange(i + 2, 14).setValue(msg.getDate());
        vals[i][5] = 'Pago';
        n++;
      }
      arquivarIds([idc]);   // não lê o mesmo comprovante de novo
      lidos.add(idc);
    }));
  });
  return n;
}

// Extrai do texto do comprovante: códigos de boleto (44 a 48 dígitos) e o valor pago
function lerComprovante(texto, assunto) {
  const t = (assunto + '\n' + texto).replace(/ /g, ' ');
  const codigos = (t.match(/(?:\d[\d.\s-]{42,70}\d)/g) || []).map(s => s.replace(/\D/g, '')).filter(s => s.length >= 44 && s.length <= 48);
  let valor = null;
  const m = t.match(/(?:valor(?:\s+(?:pago|total|do pagamento|cobrado))?|total)\s*:?\s*R\$\s*([\d.]+,\d{2})/i) ||
            t.match(/R\$\s*([\d.]+,\d{2})/);
  if (m) valor = Number(m[1].replace(/\./g, '').replace(',', '.'));
  return { codigos: codigos, valor: valor };
}
function acharContaDoComprovante(vals, comp, dataPag) {
  const abertas = vals.map((r, i) => ({ r: r, i: i })).filter(x => x.r[5] !== 'Pago');
  // 1) pelo código do boleto (compara os dígitos; linha digitável ou código de barras)
  for (const cod of comp.codigos) {
    const achou = abertas.find(x => {
      const dig = String(x.r[4]).replace(/\D/g, '');
      if (!dig) return false;
      if (dig === cod) return true;
      const barras = dig.length === 47 ? linhaParaBarras(dig) : '';
      return barras && barras === cod;
    });
    if (achou) return achou.i;
  }
  // 2) pelo valor exato, se só uma conta bater
  if (comp.valor) {
    const cands = abertas.filter(x => typeof x.r[3] === 'number' && Math.abs(x.r[3] - comp.valor) < 0.005 &&
      (!(x.r[2] instanceof Date) || Math.abs(x.r[2] - dataPag) <= 10 * 864e5));
    if (cands.length === 1) return cands[0].i;
  }
  return -1;
}
// Linha digitável de 47 dígitos -> código de barras de 44
function linhaParaBarras(l) {
  return l.length !== 47 ? '' : l.slice(0, 4) + l.slice(32, 47) + l.slice(4, 9) + l.slice(10, 20) + l.slice(21, 31);
}

// Renomeia a empresa em todos os lugares: cadastro, contas, histórico de valores, contas fixas e configurações
function renomearEmpresa(antigo, novo) {
  antigo = String(antigo || '').trim(); novo = String(novo || '').trim().slice(0, 60);
  if (!antigo || !novo) throw new Error('Informe o nome atual e o novo.');
  if (antigo === novo) return 0;
  const ss = planilha();
  let n = 0;
  const trocar = (nomeAba, col) => {
    const aba = ss.getSheetByName(nomeAba);
    if (!aba || aba.getLastRow() < 2) return;
    const rg = aba.getRange(2, col, aba.getLastRow() - 1, 1);
    const v = rg.getValues();
    let mudou = false;
    v.forEach(r => { if (String(r[0]).trim() === antigo) { r[0] = novo; mudou = true; n++; } });
    if (mudou) rg.setValues(v);
  };
  trocar(ABA_FORN, 1); trocar(ABA_CONTAS, 1); trocar(ABA_HIST, 2); trocar(ABA_FIXAS, 2);
  const cfg = lerConfigEmpresas(), ka = chaveForn(antigo), kn = chaveForn(novo);
  if (cfg[ka]) { cfg[kn] = Object.assign({}, cfg[ka], { nome: novo }); delete cfg[ka];
    PropertiesService.getScriptProperties().setProperty('CONFIG_EMPRESAS', JSON.stringify(cfg)); }
  return n;
}

// ===================== NIBO (GUIAS DA CONTABILIDADE) =====================
// Conecta no Portal do Cliente do Nibo (o mesmo acesso que a IA usa, via MCP) e traz as guias
// que o escritório contábil enviou: DAS, FGTS, DARF, ICMS... com valor, vencimento, código de barras e Pix.
// Marcar pago aqui avisa o escritório no Nibo; guia marcada paga no Nibo fica paga aqui.
const NIBO_MCP = 'https://mcp-portaldocliente.nibo.com.br/mcp';
const NIBO_AUTH = 'https://passport.nibo.com.br';
const NIBO_VOLTA = 'https://nobregadelivery.github.io/centraldosboletos/';  // página do app que recebe o retorno do login
const NIBO_ESCOPO = 'openid email profile offline_access';

function niboProps() { return PropertiesService.getScriptProperties(); }
function niboLer(k) { try { return JSON.parse(niboProps().getProperty(k) || 'null'); } catch (e) { return null; } }
function niboGravar(k, v) { if (v == null) niboProps().deleteProperty(k); else niboProps().setProperty(k, JSON.stringify(v)); }
function base64Url(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ''); }

function niboStatus() {
  if (CONFIG.PLANILHA_PRINCIPAL) return null;
  const t = niboLer('NIBO_TOKEN'), info = niboLer('NIBO_INFO') || {};
  return { conectado: !!(t && t.r), empresas: (niboLer('NIBO_EMPRESAS') || []).map(e => e.nome),
           ultima: info.ultima || '', resumo: info.resumo || '', erro: info.erro || '' };
}

function niboIniciar() {
  if (CONFIG.PLANILHA_PRINCIPAL) throw new Error('Conecte o Nibo pela conta principal.');
  let cli = niboLer('NIBO_CLIENTE');
  if (!cli || cli.volta !== NIBO_VOLTA) {
    const r = UrlFetchApp.fetch(NIBO_AUTH + '/register', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ client_name: 'Central dos Boletos', redirect_uris: [NIBO_VOLTA], grant_types: ['authorization_code', 'refresh_token'],
                                response_types: ['code'], token_endpoint_auth_method: 'none', scope: NIBO_ESCOPO }) });
    if (r.getResponseCode() >= 300) throw new Error('O Nibo recusou o cadastro da Central (' + r.getResponseCode() + ').');
    cli = { id: JSON.parse(r.getContentText()).client_id, volta: NIBO_VOLTA };
    niboGravar('NIBO_CLIENTE', cli);
  }
  const verif = gerarAleatorio(64).replace(/[^A-Za-z0-9]/g, 'a');
  const desafio = base64Url(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, verif, Utilities.Charset.US_ASCII));
  const state = 'cb' + gerarAleatorio(24).replace(/[^A-Za-z0-9]/g, 'x');
  niboGravar('NIBO_PKCE', { v: verif, s: state, t: Date.now() });
  const q = { response_type: 'code', client_id: cli.id, redirect_uri: NIBO_VOLTA, scope: NIBO_ESCOPO,
              code_challenge: desafio, code_challenge_method: 'S256', state: state, resource: NIBO_MCP };
  return { url: NIBO_AUTH + '/Authorize?' + Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&') };
}

function niboConcluir(code, state) {
  const p = niboLer('NIBO_PKCE'), cli = niboLer('NIBO_CLIENTE');
  if (!p || !cli || p.s !== state || Date.now() - p.t > 30 * 60e3) throw new Error('O retorno do Nibo não confere. Clique em "Conectar ao Nibo" de novo.');
  niboToken({ grant_type: 'authorization_code', code: String(code), redirect_uri: NIBO_VOLTA, client_id: cli.id, code_verifier: p.v, resource: NIBO_MCP });
  niboGravar('NIBO_PKCE', null);
  const emp = niboFerramenta('listar_empresas', {});
  niboGravar('NIBO_EMPRESAS', (emp || []).map(e => ({ id: e.customerId, nome: e.name, cnpj: e.cnpj })));
  const r = niboSincronizar(true);
  return estado('Nibo conectado · ' + r.msg);
}

function niboDesconectar() { ['NIBO_TOKEN', 'NIBO_EMPRESAS', 'NIBO_INFO', 'NIBO_PKCE'].forEach(k => niboProps().deleteProperty(k)); }

// Pede/renova o acesso no Nibo e guarda
function niboToken(form) {
  const r = UrlFetchApp.fetch(NIBO_AUTH + '/token', { method: 'post', payload: form, muteHttpExceptions: true });
  const txt = r.getContentText();
  let j = {}; try { j = JSON.parse(txt); } catch (e) {}
  if (r.getResponseCode() >= 300 || !j.access_token) {
    const e = new Error('O Nibo não liberou o acesso (' + r.getResponseCode() + (j.error ? ' ' + j.error : '') + ').');
    e.codigo = j.error || 'token'; throw e;
  }
  const antigo = niboLer('NIBO_TOKEN') || {};
  const t = { a: j.access_token, r: j.refresh_token || antigo.r, exp: Date.now() + (Number(j.expires_in) || 1800) * 1000 };
  niboGravar('NIBO_TOKEN', t);
  return t;
}

function niboAcesso(forcar) {
  const t = niboLer('NIBO_TOKEN'), cli = niboLer('NIBO_CLIENTE');
  if (!t || !t.r || !cli) throw new Error('Nibo não conectado.');
  if (!forcar && t.exp - Date.now() > 120e3) return t.a;
  try {
    return niboToken({ grant_type: 'refresh_token', refresh_token: t.r, client_id: cli.id, resource: NIBO_MCP }).a;
  } catch (e) {
    if (/invalid_grant|invalid_client/.test(e.codigo)) {
      niboGravar('NIBO_TOKEN', null);
      niboInfo({ erro: 'O acesso ao Nibo expirou. Abra Empresas e clique em "Conectar ao Nibo".' });
    }
    throw e;
  }
}

// Chama uma ferramenta do MCP do Portal do Cliente e devolve o JSON do resultado
function niboFerramenta(nome, args, tentou) {
  const r = UrlFetchApp.fetch(NIBO_MCP, { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + niboAcesso(tentou), Accept: 'application/json, text/event-stream' },
    payload: JSON.stringify({ jsonrpc: '2.0', id: Date.now(), method: 'tools/call', params: { name: nome, arguments: args || {} } }) });
  if (r.getResponseCode() === 401 && !tentou) return niboFerramenta(nome, args, true);
  const txt = r.getContentText();
  if (r.getResponseCode() >= 300) throw new Error('Nibo respondeu ' + r.getResponseCode() + ': ' + txt.slice(0, 150));
  const dados = txt.match(/^data: (.*)$/gm);
  const j = JSON.parse(dados ? dados[dados.length - 1].slice(6) : txt);
  if (j.error) throw new Error('Nibo: ' + (j.error.message || JSON.stringify(j.error)).slice(0, 200));
  const texto = ((j.result && j.result.content) || []).map(x => x.text || '').join('');
  if (j.result && j.result.isError) throw new Error('Nibo: ' + texto.slice(0, 200));
  try { return JSON.parse(texto); } catch (e) { return texto; }
}

function niboInfo(campos) { niboGravar('NIBO_INFO', Object.assign(niboLer('NIBO_INFO') || {}, campos)); }

// Nome que aparece na lista: "DAS - Documento de Arrecadação do Simples Nacional" -> "DAS Simples Nacional"
function niboNomeGuia(n) {
  n = String(n || '').trim();
  if (/^DAS\b/i.test(n)) return 'DAS Simples Nacional';
  if (/^DARF\b/i.test(n)) return n.replace(/\s+E\s+/g, ' e ');
  return n.slice(0, 60);
}
function niboData(s) { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : ''; }

function niboListar(empresaId, situacao, maximo) {
  const itens = [];
  for (let pular = 0; pular < maximo; pular += 50) {
    const r = niboFerramenta('listar_documentos_recebidos', { empresaId: empresaId, situacao: situacao, pular: pular, quantidade: 50 });
    (r && r.items || []).forEach(i => itens.push(i));
    if (!r || !r.hasMore) break;
  }
  return itens;
}

// Traz as guias novas, atualiza as existentes e acerta quem está pago dos dois lados
function niboSincronizar(manual) {
  if (CONFIG.PLANILHA_PRINCIPAL) return { msg: '' };
  const tok = niboLer('NIBO_TOKEN');
  if (!tok || !tok.r) return { msg: 'Nibo não conectado' };
  const contas = planilha().getSheetByName(ABA_CONTAS);
  garantirCabecalho(contas);
  const n = contas.getLastRow() - 1;
  const vals = n > 0 ? contas.getRange(2, 1, n, CAB_CONTAS.length).getValues() : [];
  const linhaDe = {}; vals.forEach((r, i) => { if (String(r[9]).indexOf('nibo-') === 0) linhaDe[String(r[9])] = i; });
  const arquivados = new Set(lerIdsArquivados());
  const tz = Session.getScriptTimeZone();
  let novas = 0, pagasAqui = 0, avisadas = 0, atualizadas = 0;
  const sumiram = [];
  try {
    (niboLer('NIBO_EMPRESAS') || []).forEach(emp => {
      const abertas = niboListar(emp.id, 'a_pagar', 200);
      abertas.forEach(g => {
        if (!g.isPayment || g.isPaid) return;
        const id = 'nibo-' + g.id;
        const dados = g.barcode ? extrairDados(String(g.barcode)) : { linha: '', valor: null };
        const pix = g.qrCode && pixValido(String(g.qrCode)) ? String(g.qrCode) : '';
        const valor = typeof g.value === 'number' && g.value > 0 ? g.value : (dados.valor || valorDoPix(pix));
        if (!valor && !dados.linha && !pix) return;                 // recibo/resumo sem guia para pagar
        const venc = niboData(g.dueDate);
        const assunto = (g.name + (g.accrual ? ' · competência ' + g.accrual : '') + (g.complement ? ' · ' + g.complement : '')).slice(0, 150);
        if (id in linhaDe) {
          const i = linhaDe[id], r = vals[i], l = i + 2;
          if (r[5] === 'Pago') {                                    // pago aqui: avisa o escritório
            try { niboFerramenta('marcar_documento_pago', { empresaId: emp.id, documentoId: g.id }); avisadas++; } catch (e) { console.warn('Nibo marcar: ' + e); }
            return;
          }
          const mudou = (valor && r[3] !== valor && !(typeof r[3] === 'number' && Math.abs(r[3] - valor) < 0.005)) || (venc && (!(r[2] instanceof Date) || r[2].getTime() !== venc.getTime())) ||
                        (dados.linha && !r[4]) || (pix && !r[10]);
          if (mudou) {
            contas.getRange(l, 3, 1, 3).setValues([[venc || r[2], valor || r[3], r[4] || dados.linha || '']]);
            if (pix && !r[10]) contas.getRange(l, 11).setValue(pix);
            atualizadas++;
          }
          return;
        }
        if (arquivados.has(id)) return;
        contas.appendRow([niboNomeGuia(g.name), niboData(g.sentDate) || new Date(), venc, valor || '', dados.linha || '', 'A pagar',
          assunto, 'https://empresa.nibo.com.br/', 'Nibo (contabilidade)', id, pix,
          String(g.note || '').slice(0, 200), 'Nibo · ' + emp.nome, '']);
        novas++;
        if (CONFIG.CRIAR_EVENTO_AGENDA && venc) { try { criarLembrete(niboNomeGuia(g.name), { vencimento: venc, valor: valor, linha: dados.linha }); } catch (e) {} }
      });
      // guias que constam pagas no Nibo: dá baixa aqui também
      niboListar(emp.id, 'pagas', 50).forEach(g => {
        const id = 'nibo-' + g.id;
        if (!(id in linhaDe)) return;
        const i = linhaDe[id], r = vals[i];
        if (r[5] === 'Pago') return;
        const quando = niboData(g.paidDate) || new Date();
        contas.getRange(i + 2, 6).setValue('Pago');
        contas.getRange(i + 2, 12).setValue((r[11] ? r[11] + ' · ' : '') + 'pago (informado no Nibo em ' + Utilities.formatDate(quando, tz, 'dd/MM') + ')');
        contas.getRange(i + 2, 14).setValue(quando);
        r[5] = 'Pago';
        pagasAqui++;
      });
      // guias em aberto aqui que não estão mais em aberto no Nibo: o escritório substituiu/cancelou, ou foi paga
      const abertasNibo = new Set(abertas.map(g => 'nibo-' + g.id));
      const varias = (niboLer('NIBO_EMPRESAS') || []).length > 1;
      Object.keys(linhaDe).forEach(id => {
        const i = linhaDe[id], r = vals[i];
        if (r[5] === 'Pago' || abertasNibo.has(id)) return;
        if (varias && String(r[12]) !== 'Nibo · ' + emp.nome) return;
        let res;
        try { res = niboFerramenta('listar_documentos_recebidos', { empresaId: emp.id, id: Number(id.slice(5)), quantidade: 1 }); }
        catch (e) { console.warn('Nibo conferir ' + id + ': ' + e); return; }
        const g = res && Array.isArray(res.items) ? res.items[0] : undefined;
        if (res && Array.isArray(res.items) && !g) { sumiram.push(i); return; }      // não existe mais no Nibo
        if (g && g.isPaid) {
          const quando = niboData(g.paidDate) || new Date();
          contas.getRange(i + 2, 6).setValue('Pago');
          contas.getRange(i + 2, 12).setValue((r[11] ? r[11] + ' · ' : '') + 'pago (informado no Nibo em ' + Utilities.formatDate(quando, tz, 'dd/MM') + ')');
          contas.getRange(i + 2, 14).setValue(quando);
          r[5] = 'Pago'; pagasAqui++;
        }
      });
    });
  } catch (e) {
    const semAcesso = !niboLer('NIBO_TOKEN');
    niboInfo({ ultima: Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm'),
               erro: semAcesso ? 'O acesso ao Nibo expirou. Clique em "Conectar ao Nibo" de novo.' : String(e.message || e).slice(0, 200) });
    if (manual) throw e;
    return { msg: 'Nibo: ' + e.message };
  }
  // tira da lista as guias que o escritório apagou ou trocou por outra no Nibo (antes de reordenar)
  const tirar = sumiram.sort((a, b) => b - a).filter(i => String(contas.getRange(i + 2, 10).getValue()) === String(vals[i][9]));
  if (tirar.length) { arquivarIds(tirar.map(i => String(vals[i][9]))); tirar.forEach(i => contas.deleteRow(i + 2)); }
  if (novas) { const t = contas.getLastRow() - 1; if (t > 1) contas.getRange(2, 1, t, CAB_CONTAS.length).sort({ column: 3, ascending: true }); }
  const partes = [];
  if (novas) partes.push(novas + ' guia(s) nova(s)');
  if (atualizadas) partes.push(atualizadas + ' atualizada(s)');
  if (pagasAqui) partes.push(pagasAqui + ' paga(s) no Nibo');
  if (tirar.length) partes.push(tirar.length + ' removida(s) do Nibo pelo escritório');
  if (avisadas) partes.push(avisadas + ' informada(s) como paga(s) ao contador');
  const msg = partes.length ? partes.join(', ') : 'nenhuma guia nova do Nibo';
  niboInfo({ ultima: Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm'), resumo: msg, erro: '' });
  return { msg: msg, novas: novas };
}

// Quando a pessoa marca/desmarca pago no app, avisa o escritório no Nibo na hora (se falhar, a próxima rodada acerta)
function niboAvisarPagamento(id, pago) {
  if (!niboLer('NIBO_TOKEN')) return;
  const docId = Number(String(id).replace('nibo-', ''));
  const empresas = niboLer('NIBO_EMPRESAS') || [];
  for (const e of empresas) {
    try { niboFerramenta(pago ? 'marcar_documento_pago' : 'desmarcar_documento_pago', { empresaId: e.id, documentoId: docId }); return; }
    catch (err) { console.warn('Nibo ' + (pago ? 'marcar' : 'desmarcar') + ' (' + e.nome + '): ' + err); }
  }
}

// PDF da guia, para o app (ver/baixar e ler o QR Code)
function niboPdf(id) {
  const docId = Number(String(id).replace('nibo-', ''));
  for (const e of (niboLer('NIBO_EMPRESAS') || [])) {
    try {
      const r = niboFerramenta('baixar_documento_recebido', { empresaId: e.id, documentoId: docId });
      const url = typeof r === 'string' ? (r.match(/https?:\/\/\S+/) || [''])[0] : (r.url || r.link || r.downloadUrl || '');
      if (!url) continue;
      const f = UrlFetchApp.fetch(url.replace(/[)"'\]]+$/, ''), { muteHttpExceptions: true });
      if (f.getResponseCode() >= 300) continue;
      return [{ nome: (r.fileName || 'guia.pdf'), b64: Utilities.base64Encode(f.getContent()) }];
    } catch (err) { console.warn('Nibo PDF: ' + err); }
  }
  throw new Error('Não consegui baixar a guia no Nibo agora.');
}

// Valor de um Pix copia e cola (campo 54 do padrão EMV), se tiver
function valorDoPix(s) {
  s = String(s || '');
  for (let i = 0; i + 4 <= s.length;) {
    const id = s.substr(i, 2), n = Number(s.substr(i + 2, 2));
    if (isNaN(n)) return null;
    if (id === '54') { const v = Number(s.substr(i + 4, n)); return v > 0 ? v : null; }
    i += 4 + n;
  }
  return null;
}

// ===================== COBRANÇAS DO ASAAS =====================
// O e-mail do Asaas só traz valor, vencimento e o link "Visualizar cobrança" (asaas.com/i/ID).
// A página do Asaas é pública: dali vêm o PDF do boleto (linha digitável), o Pix copia e cola e se já foi pago.
const ASAAS = 'https://www.asaas.com';
function asaasIdDoTexto(t) { const m = String(t || '').match(/asaas\.com\/i\/([a-z0-9]{8,30})/i); return m ? m[1].toLowerCase() : ''; }
function asaasIdDaLinha(r) { return asaasIdDoTexto(r[7]); }
function asaasLink(id) { return ASAAS + '/i/' + id; }

// Consulta a cobrança no Asaas: { pago, linha, valor, vencimento, pix }
function asaasDados(id, comBoleto) {
  const r = { pago: false, linha: '', valor: null, vencimento: null, pix: '' };
  const opc = { muteHttpExceptions: true, headers: { 'X-Requested-With': 'XMLHttpRequest' } };
  try {
    const p = UrlFetchApp.fetch(ASAAS + '/payment/isReceivedPayment/' + id, opc);
    if (p.getResponseCode() === 200) r.pago = JSON.parse(p.getContentText()).success === true;
  } catch (e) { console.warn('Asaas status ' + id + ': ' + e); }
  if (r.pago || !comBoleto) return r;
  try {
    const p = UrlFetchApp.fetch(ASAAS + '/pixQrCode/createPaymentQrCode/pay_' + id, Object.assign({ method: 'post' }, opc));
    if (p.getResponseCode() === 200) { const j = JSON.parse(p.getContentText()); if (j.payload && pixValido(j.payload)) r.pix = j.payload; }
  } catch (e) { console.warn('Asaas Pix ' + id + ': ' + e); }
  try {
    const b = UrlFetchApp.fetch(ASAAS + '/b/pdf/' + id, { muteHttpExceptions: true });
    if (b.getResponseCode() === 200 && /pdf/i.test(String(b.getHeaders()['Content-Type'] || b.getHeaders()['content-type'] || ''))) {
      const d = extrairDados(textoDoPdf(b.getBlob().setName('boleto.pdf')));
      r.linha = d.linha || ''; r.valor = d.valor; r.vencimento = d.vencimento;
    }
  } catch (e) { console.warn('Asaas boleto ' + id + ': ' + e); }
  return r;
}

// Trata um e-mail do Asaas. Devolve { nova: linha } se for uma cobrança nova; senão atualiza a existente.
function asaasDoEmail(msg, asaasId, nome, vals, asaasNovas, contas) {
  const assunto = msg.getSubject(), corpo = msg.getPlainBody() || '';
  const pagou = /pagamento\s+(foi\s+)?(confirmado|recebido)|recebemos\s+(o\s+)?seu\s+pagamento|cobran[cç]a\s+(foi\s+)?paga/i.test(assunto + ' ' + corpo.slice(0, 600));
  const i = vals.findIndex(r => asaasIdDaLinha(r) === asaasId);
  const pend = asaasNovas[asaasId];
  if (i >= 0 || pend) {
    if (pagou) {
      if (pend && pend[5] !== 'Pago') { pend[5] = 'Pago'; pend[13] = msg.getDate(); pend[11] = 'pago (confirmado pelo Asaas)'; }
      if (i >= 0 && vals[i][5] !== 'Pago') {
        contas.getRange(i + 2, 6).setValue('Pago');
        contas.getRange(i + 2, 12).setValue((vals[i][11] ? vals[i][11] + ' · ' : '') + 'pago (confirmado pelo Asaas)');
        contas.getRange(i + 2, 14).setValue(msg.getDate());
        vals[i][5] = 'Pago';
      }
    }
    return {};                                          // lembrete da mesma cobrança: não cria outra linha
  }
  const doEmail = extrairDados(corpo);
  const a = pagou ? { pago: true } : asaasDados(asaasId, true);
  const pago = pagou || a.pago;
  const nova = [nome, msg.getDate(), a.vencimento || doEmail.vencimento || '', a.valor || doEmail.valor || '', a.linha || '',
                pago ? 'Pago' : 'A pagar', assunto, asaasLink(asaasId), a.linha || a.pix ? 'página do Asaas' : 'e-mail do Asaas',
                msg.getId(), a.pix || '', pago ? 'pago (confirmado pelo Asaas)' : '', contaDestino(msg), pago ? msg.getDate() : ''];
  asaasNovas[asaasId] = nova;
  if (CONFIG.CRIAR_EVENTO_AGENDA && !pago && nova[2]) { try { criarLembrete(nome, { vencimento: nova[2], valor: nova[3], linha: nova[4] }); } catch (e) {} }
  return { nova: nova };
}

// Toda rodada: junta linhas repetidas da mesma cobrança, completa boleto/Pix que faltam e dá baixa no que o Asaas já recebeu
function asaasAtualizar() {
  const contas = planilha().getSheetByName(ABA_CONTAS);
  const n = contas.getLastRow() - 1;
  if (n < 1) return;
  const vals = contas.getRange(2, 1, n, CAB_CONTAS.length).getValues();
  const remAsaas = {};
  getFornecedores().forEach(f => { if (/asaas\.com/i.test(f.email)) remAsaas[f.nome] = true; });
  const props = PropertiesService.getScriptProperties();
  let resolvidos = {}; try { resolvidos = JSON.parse(props.getProperty('ASAAS_RESOLVIDOS') || '{}'); } catch (e) {}
  let gmailLidos = 0, mudouResolvidos = false;

  // 1) descobre a cobrança de cada linha (link novo, ou lendo o e-mail das linhas antigas)
  const porCobranca = {};
  vals.forEach((r, i) => {
    let aid = asaasIdDaLinha(r);
    const msgId = String(r[9]);
    if (!aid && remAsaas[r[0]] && /^[0-9a-f]{12,20}$/.test(msgId)) {
      if (msgId in resolvidos) aid = resolvidos[msgId];
      else if (gmailLidos < 30) {
        gmailLidos++;
        try { const m = GmailApp.getMessageById(msgId); aid = asaasIdDoTexto(m.getPlainBody() + ' ' + m.getBody()); } catch (e) { aid = ''; }
        resolvidos[msgId] = aid; mudouResolvidos = true;
      }
    }
    if (aid) (porCobranca[aid] = porCobranca[aid] || []).push(i);
  });
  if (mudouResolvidos) {
    const ks = Object.keys(resolvidos); if (ks.length > 400) ks.slice(0, ks.length - 400).forEach(k => delete resolvidos[k]);
    props.setProperty('ASAAS_RESOLVIDOS', JSON.stringify(resolvidos));
  }

  // 2) uma linha por cobrança: fica a paga (se houver) ou a mais antiga
  const apagar = [];
  let consultas = 0;
  Object.keys(porCobranca).forEach(aid => {
    const idx = porCobranca[aid];
    const paga = idx.find(i => vals[i][5] === 'Pago');
    const fica = paga !== undefined ? paga : idx.slice().sort((a, b) => (vals[a][1] || 0) - (vals[b][1] || 0))[0];
    idx.forEach(i => { if (i !== fica) apagar.push(i); });
    const r = vals[fica], l = fica + 2;
    // completa com a melhor informação das repetidas (vencimento/valor mais recentes)
    idx.forEach(i => { if (i === fica) return; const o = vals[i];
      if (o[2] instanceof Date && (!(r[2] instanceof Date) || o[1] > r[1])) r[2] = o[2];
      if (typeof o[3] === 'number' && r[3] === '') r[3] = o[3];
      if (!r[4] && o[4]) r[4] = o[4]; if (!r[10] && o[10]) r[10] = o[10]; });
    r[7] = asaasLink(aid);
    // 3) em aberto: confere no Asaas se já foi pago e busca boleto/Pix que faltam
    if (r[5] !== 'Pago' && consultas < 15) {
      consultas++;
      const a = asaasDados(aid, !r[4] || !r[10]);
      if (a.pago) { r[5] = 'Pago'; r[13] = new Date(); r[11] = (r[11] ? r[11] + ' · ' : '') + 'pago (confirmado pelo Asaas)'; }
      else {
        if (!r[4] && a.linha) r[4] = a.linha;
        if (!r[10] && a.pix) r[10] = a.pix;
        if (a.vencimento && !(r[2] instanceof Date)) r[2] = a.vencimento;
        if (a.valor && r[3] === '') r[3] = a.valor;
        if (a.linha || a.pix) r[8] = 'página do Asaas';
      }
    }
    if (String(contas.getRange(l, 10).getValue()) === String(r[9])) contas.getRange(l, 1, 1, CAB_CONTAS.length).setValues([r]);
  });
  if (apagar.length) {
    const ok = apagar.sort((a, b) => b - a).filter(i => String(contas.getRange(i + 2, 10).getValue()) === String(vals[i][9]));
    arquivarIds(ok.map(i => String(vals[i][9])));
    ok.forEach(i => contas.deleteRow(i + 2));
  }
}

// ===================== CONVITES (uso único) =====================
// Quem administra gera um código no app (Empresas → Convidar alguém). A pessoa convidada instala a própria cópia,
// cria o login e usa o menu "3. Ativar meu acesso": o motor dela manda o código para o motor central, que libera
// o acesso na hora (sem mexer no GitHub). Cada código vale uma vez só e expira em 7 dias.
const MOTOR_CENTRAL = 'https://script.google.com/macros/s/AKfycbxRVB3s2yvY0SoTLsOvQS0WclWFzH4JDkJNpgtgRsij9KorFX22SMwEc_oiDiwws0wpAA/exec';
const DONO_CENTRAL = '44d964380f06a13d3131fe8bb33b95eb1e69988a720785d6b990a01cbef664fe';   // hash do e-mail de quem administra (o mesmo do motores.json)
const CONVITE_DIAS = 7;

function hexSha(txt) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(txt))
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function souCentral() {
  if (CONFIG.PLANILHA_PRINCIPAL) return false;
  try { return hexSha(Session.getEffectiveUser().getEmail().toLowerCase()) === DONO_CENTRAL; } catch (e) { return false; }
}
function lerJsonProp(k, padrao) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(k) || 'null') || padrao; } catch (e) { return padrao; } }
function gravarJsonProp(k, v) { PropertiesService.getScriptProperties().setProperty(k, JSON.stringify(v)); }
function normalizarCodigo(c) { const s = String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); return s.length === 8 ? s.slice(0, 4) + '-' + s.slice(4) : s; }

function criarConvite(nome) {
  if (!souCentral()) throw new Error('Só quem administra o app pode criar convites.');
  const letras = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  let cod = ''; for (let i = 0; i < 8; i++) cod += letras[(bytes[i] + 256) % 32];
  cod = cod.slice(0, 4) + '-' + cod.slice(4);
  const l = lerJsonProp('CONVITES', []);
  const c = { id: gerarAleatorio(8), h: hexSha(cod), nome: String(nome || '').trim().slice(0, 40), criado: Date.now(),
              expira: Date.now() + CONVITE_DIAS * 864e5 };
  l.push(c);
  gravarJsonProp('CONVITES', l.slice(-100));
  const link = 'https://nobregadelivery.github.io/centraldosboletos/instalar.html?convite=' + cod;
  return { codigo: cod, link: link, convites: listarConvites(),
           mensagem: 'Oi' + (c.nome ? ', ' + c.nome : '') + '! Te convidei para usar a Central dos Boletos, que junta os boletos do seu Gmail num app só.\n\n' +
                     'Siga o passo a passo (uns 10 minutos, pelo computador):\n' + link + '\n\n' +
                     'Seu código de convite: ' + cod + '\nEle vale uma vez só, por ' + CONVITE_DIAS + ' dias.' };
}

function listarConvites() {
  if (!souCentral()) return [];
  const dir = lerJsonProp('DIRETORIO', {});
  return lerJsonProp('CONVITES', []).slice().reverse().map(c => ({
    id: c.id, nome: c.nome, criado: c.criado, expira: c.expira, usadoEm: c.usadoEm || null, usadoPor: c.usadoPor || '',
    situacao: c.usadoEm ? (c.hashEmail && dir[c.hashEmail] ? 'em uso' : 'removido') : (Date.now() > c.expira ? 'vencido' : 'aguardando')
  }));
}

// Convite ainda não usado: apaga. Já usado: tira o acesso da pessoa.
function cancelarConvite(id) {
  if (!souCentral()) throw new Error('Só quem administra o app pode fazer isso.');
  const l = lerJsonProp('CONVITES', []), c = l.find(x => x.id === id);
  if (!c) return;
  if (c.usadoEm) {
    const dir = lerJsonProp('DIRETORIO', {});
    if (c.hashEmail) { delete dir[c.hashEmail]; gravarJsonProp('DIRETORIO', dir); }
    c.removidoEm = Date.now();
    gravarJsonProp('CONVITES', l);
  } else gravarJsonProp('CONVITES', l.filter(x => x.id !== id));
}

// Chamado pelo motor da pessoa convidada
function atenderConvite(req) {
  if (!souCentral()) throw new Error('Este não é o motor central da Central dos Boletos.');
  const cache = CacheService.getScriptCache();
  const falhas = Number(cache.get('convite_falhas') || 0);
  if (falhas >= 30) throw new Error('Muitas tentativas. Espere uma hora e tente de novo.');
  const falhar = msg => { cache.put('convite_falhas', String(falhas + 1), 3600); throw new Error(msg); };
  const hash = String(req.hash || '').toLowerCase(), url = String(req.url || '');
  if (!/^[0-9a-f]{64}$/.test(hash)) falhar('Cadastro inválido.');
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]{20,}\/exec$/.test(url)) falhar('O motor ainda não foi publicado (passo 3 do guia).');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const l = lerJsonProp('CONVITES', []), h = hexSha(normalizarCodigo(req.codigo));
    const c = l.find(x => x.h === h);
    if (!c) falhar('Código de convite não encontrado. Confira as letras e os números.');
    if (c.usadoEm) {
      if (c.hashEmail === hash && !c.removidoEm) {   // a mesma pessoa reinstalou: só atualiza o endereço
        const dir = lerJsonProp('DIRETORIO', {}); dir[hash] = url; gravarJsonProp('DIRETORIO', dir);
        return { mensagem: 'Acesso atualizado. Entre no app com o seu e-mail e senha.' };
      }
      falhar('Este convite já foi usado. Peça um novo para quem te convidou.');
    }
    if (Date.now() > c.expira) falhar('Este convite venceu. Peça um novo para quem te convidou.');
    const dir = lerJsonProp('DIRETORIO', {}); dir[hash] = url; gravarJsonProp('DIRETORIO', dir);
    c.usadoEm = Date.now(); c.hashEmail = hash; c.usadoPor = String(req.email || '').slice(0, 80);
    gravarJsonProp('CONVITES', l);
    return { mensagem: 'Acesso liberado! Entre no app com o seu e-mail e senha.' };
  } finally { lock.releaseLock(); }
}

// O app pergunta onde fica o motor de um e-mail (pelo hash), para quem entrou por convite
function atenderDiretorio(req) {
  if (!souCentral()) return { url: null };
  return { url: lerJsonProp('DIRETORIO', {})[String(req.hash || '').toLowerCase()] || null };
}

// Menu da pessoa convidada: "3. Ativar meu acesso (código de convite)"
function ativarComConvite() {
  const ui = SpreadsheetApp.getUi();
  if (!PropertiesService.getScriptProperties().getProperty('LOGIN')) { ui.alert('Antes, faça o passo 2: menu 💰 Boletos → 2. Criar ou alterar meu login.'); return; }
  const url = ScriptApp.getService().getUrl();
  if (!url || !/\/exec$/.test(url)) {
    ui.alert('Ainda falta publicar o motor: em Extensões → Apps Script, clique em Implantar → Nova implantação → ' +
             'App da Web, "Executar como: Eu", "Quem pode acessar: Qualquer pessoa" → Implantar. Depois volte aqui.');
    return;
  }
  const r = ui.prompt('Ativar meu acesso', 'Digite o código de convite que você recebeu (ex.: ABCD-1234):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const email = Session.getEffectiveUser().getEmail().toLowerCase();
  let resp;
  try {
    const f = UrlFetchApp.fetch(MOTOR_CENTRAL, { method: 'post', contentType: 'text/plain', muteHttpExceptions: true, followRedirects: true,
      payload: JSON.stringify({ acao: 'convite', codigo: r.getResponseText(), hash: hexSha(email), email: email, url: url }) });
    resp = JSON.parse(f.getContentText());
  } catch (e) { ui.alert('Não consegui falar com a Central agora. Tente de novo em alguns minutos.\n(' + e.message + ')'); return; }
  if (!resp.ok) { ui.alert('Não deu certo: ' + resp.mensagem); return; }
  ui.alert(resp.dados.mensagem + '\n\nApp: nobregadelivery.github.io/centraldosboletos\nE-mail: ' + email);
}

// ===================== NFS-e QUE CHEGAM SEM XML =====================
// Muitas prefeituras e emissores mandam a NFS-e só com o PDF ou só com um link para o portal da prefeitura.
// Esta busca lê os dados do próprio e-mail (número, data, prestador, valor, código de verificação, link)
// e guarda o PDF no Drive quando vier. Entra na mesma aba "Notas XML", com o tipo "NFS-e".
let ULTIMA_BUSCA_NOTAS = { xml: 0, nfse: 0 };
const NFSE_BUSCA = '(NFS-e OR NFSe OR "nota fiscal de serviço" OR "nota fiscal de serviços" OR "nota fiscal eletrônica de serviço" OR "nota fiscal eletrônica de serviços")';

// Chaves que identificam a mesma NFS-e vinda em e-mails diferentes (nota + lembrete do boleto, por exemplo)
function chavesNfse(numero, cnpj, codigo, remetente) {
  const soDig = s => String(s || '').replace(/\D/g, '').replace(/^0+/, '');
  const k = [];
  if (codigo && String(codigo).length >= 5) k.push('c|' + String(codigo).toUpperCase());
  if (numero && cnpj) k.push('n|' + soDig(numero) + '|' + soDig(cnpj));
  if (numero && remetente) k.push('r|' + soDig(numero) + '|' + String(remetente).toLowerCase());
  return k;
}

// Junta NFS-e repetidas que já estão na aba: fica a primeira, completada com valor/CNPJ/data das outras
function juntarNfseRepetidas(aba) {
  const n = aba.getLastRow() - 1;
  if (n < 2) return;
  const rows = aba.getRange(2, 1, n, CAB_XML.length).getValues();
  const dono = {}, apagar = [];
  rows.forEach((r, i) => {
    if (!/#nfse$/.test(String(r[0]))) return;
    const ks = chavesNfse(r[3], r[5], r[9], r[11]);
    const j = ks.map(k => dono[k]).find(x => x !== undefined);
    if (j === undefined) { ks.forEach(k => dono[k] = i); return; }
    const a = rows[j];
    [5, 6, 7, 8, 9].forEach(col => { if (a[col] === '' || a[col] === null) a[col] = r[col]; });
    if (!/\.pdf$/i.test(a[10]) && /\.pdf$/i.test(r[10])) { a[10] = r[10]; a[15] = r[15]; }
    if (!a[16] && r[16]) a[16] = r[16]; if (!a[17] && r[17]) a[17] = r[17];
    aba.getRange(j + 2, 1, 1, CAB_XML.length).setValues([a]);
    chavesNfse(a[3], a[5], a[9], a[11]).forEach(k => dono[k] = j);
    apagar.push(i + 2);
  });
  apagar.reverse().forEach(l => aba.deleteRow(l));
}

function buscarNfse(dias) {
  const aba = abaXml();
  try { juntarNfseRepetidas(aba); } catch (e) { console.warn('Juntar NFS-e: ' + e); }
  const n = aba.getLastRow() - 1;
  const linhas = n > 0 ? aba.getRange(2, 1, n, CAB_XML.length).getValues() : [];
  const ids = new Set(linhas.map(r => String(r[0])));
  const soDig = s => String(s || '').replace(/\D/g, '').replace(/^0+/, '');
  const jaTem = new Set();
  linhas.filter(r => /NFS/i.test(r[2]) && r[3]).forEach(r => chavesNfse(r[3], r[5], r[9], r[11]).forEach(k => jaTem.add(k)));
  const eu = minhaConta(), acharNome = nomeDoFornecedor(), inicio = Date.now();
  const q = NFSE_BUSCA + ' newer_than:' + dias + 'd -in:chats -in:sent -from:me';
  const novas = [];
  for (const th of GmailApp.search(q, 0, 100)) {
    if (Date.now() - inicio > 150000) break;
    for (const msg of th.getMessages()) {
      const id = msg.getId() + '#nfse';
      if (ids.has(id)) continue;
      let anexos = [];
      try { anexos = msg.getAttachments({ includeInlineImages: false }); } catch (e) {}
      if (anexos.some(a => /\.xml$/i.test(a.getName()) || /xml/i.test(a.getContentType()))) { ids.add(id); continue; } // a busca de XML já pega
      const d = lerNfseDoEmail(msg.getSubject(), msg.getPlainBody() || '');
      const pdf = anexos.find(a => (/\.pdf$/i.test(a.getName()) || /pdf/i.test(a.getContentType())) && !/boleto|fatura|cobran/i.test(a.getName()));
      if (!d.numero || !(d.prestador || d.cnpj || d.link || pdf)) { ids.add(id); continue; }   // não é uma nota (ex.: lembrete)
      const de = String(msg.getFrom()), emailDe = (de.match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/) || [''])[0].toLowerCase();
      const ks = chavesNfse(d.numero, d.cnpj, d.codigo, emailDe);
      if (ks.some(k => jaTem.has(k))) {             // mesma nota: completa valor/CNPJ que faltavam na linha que já existe
        const i = linhas.findIndex(r => /#nfse$/.test(String(r[0])) && chavesNfse(r[3], r[5], r[9], r[11]).some(k => ks.indexOf(k) >= 0));
        if (i >= 0) {
          const r = linhas[i]; let mudou = false;
          if (r[7] === '' && d.valor !== null) { r[7] = d.valor; mudou = true; }
          if (!r[5] && d.cnpj) { r[5] = d.cnpj; mudou = true; }
          if (!r[6] && d.tomador) { r[6] = d.tomador.slice(0, 120); mudou = true; }
          if (mudou) aba.getRange(i + 2, 1, 1, CAB_XML.length).setValues([r]);
        } else {                                     // a outra veio nesta mesma busca
          const r = novas.find(x => chavesNfse(x[3], x[5], x[9], x[11]).some(k => ks.indexOf(k) >= 0));
          if (r) { if (r[7] === '' && d.valor !== null) r[7] = d.valor; if (!r[5] && d.cnpj) r[5] = d.cnpj; if (!r[6] && d.tomador) r[6] = d.tomador.slice(0, 120); }
        }
        ids.add(id); continue;
      }
      let arquivo = '', onde = '';
      if (pdf) {
        try { arquivo = pdf.getName(); onde = salvarXmlNoDrive(pdf.copyBlob(), { emissao: d.emissao }, msg.getDate()); }
        catch (e) { console.warn('Drive NFS-e: ' + e); }
      }
      if (!onde && d.link) { arquivo = 'link da prefeitura'; onde = d.link; }
      const prestador = d.prestador || acharNome(emailDe) || de.replace(/<.*>/, '').replace(/"/g, '').trim() || emailDe;
      novas.push([id, msg.getDate(), 'NFS-e', d.numero, prestador.slice(0, 120), d.cnpj, d.tomador.slice(0, 120),
                  d.valor === null ? '' : d.valor, d.emissao || '', d.codigo, arquivo, emailDe,
                  String(msg.getSubject() || '').slice(0, 150),
                  'https://mail.google.com/mail/?authuser=' + encodeURIComponent(eu) + '#all/' + th.getId(),
                  contaDestino(msg), onde]);
      ids.add(id); ks.forEach(k => jaTem.add(k));
    }
  }
  novas.forEach(r => aba.appendRow(r));
  return novas.length;
}

// Lê os dados de uma NFS-e no texto do e-mail (cada prefeitura escreve de um jeito)
function lerNfseDoEmail(assunto, corpo) {
  const t = String(corpo || '').replace(/\r/g, '').replace(/\|/g, ' ').replace(/[ \t]+/g, ' ');
  const tudo = String(assunto || '') + '\n' + t;
  const pega = (re, txt) => { const m = (txt || tudo).match(re); return m ? m[1].trim() : ''; };
  const r = { numero: '', emissao: null, prestador: '', cnpj: '', tomador: '', valor: null, codigo: '', link: '' };
  r.numero = pega(/N[uú]mero(?:\s+da)?\s+NFS-?e\s*:?\s*\n*\s*(\d{1,15})/i) ||
             pega(/NFS-?e\s+(?:n[ºo°.]*\s*)?(\d{3,15})\b/i) ||
             pega(/Servi[çc]os?\s+(?:Eletr[ôo]nica\s+)?(?:de\s+)?n[uú]mero\s+(\d{3,15})/i) ||
             pega(/Servi[çc]os?\s+N[ºo°]\.?\s*:?\s*(\d{3,15})/i) ||
             pega(/Eletr[ôo]nica\s+[A-Z]?\/?0*(\d{1,15})\b/) ||
             pega(/\bN[uú]mero\s*:\s*(\d{1,15})/i);
  r.numero = r.numero.replace(/^0+(?=\d)/, '');
  const dt = pega(/Data(?:\s+de)?(?:\s+emiss[aã]o)?\s*:?\s*\n*\s*(\d{2}\/\d{2}\/\d{4})/i) || pega(/(\d{2}\/\d{2}\/\d{4})/);
  if (dt) { const [dd, mm, aa] = dt.split('/').map(Number); r.emissao = new Date(aa, mm - 1, dd); }
  r.prestador = pega(/Nome do prestador(?:\/emissor)?\s*:\s*([^\n(]+)/i) ||
                pega(/prestador[^\n]*\n+\s*NOME\s*\/\s*RAZ[AÃ]O SOCIAL\s*:\s*([^\n]+)/i) ||
                pega(/Raz[aã]o social\s*:\s*([^\n]+)/i) ||
                pega(/(?:Prestador|Remetente|Emitente)\s*:\s*\n*\s*([A-ZÀ-Ú0-9][^\n]{3,})/i) ||
                pega(/emitida por\s+([^(\n]+)/i);
  const cnpjs = tudo.match(/\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}/g) || [];
  r.cnpj = (pega(/CNPJ do prestador[^:\n]*:\s*([\d./-]{18})/i) || cnpjs[0] || '').replace(/\D/g, '');
  r.tomador = pega(/Nome do tomador\s*:\s*([^\n(]+)/i) ||
              pega(/tomador de servi[çc]os:\s*\n+\s*NOME\s*\/\s*RAZ[AÃ]O SOCIAL\s*:\s*([^\n]+)/i) ||
              pega(/emitida para\s+([^:\n]+)/i) ||
              pega(/Destinat[aá]rio\s*:\s*\n*\s*([^\n]+)/i);
  const v = pega(/Valor(?:\s+(?:total|dos servi[çc]os|l[ií]quido|da nota))?\s*(?:\(R\$\))?\s*:?\s*R?\$?\s*([\d.]+,\d{2})/i);
  if (v) r.valor = Number(v.replace(/\./g, '').replace(',', '.'));
  r.codigo = pega(/(?:C[oó]digo de verifica[çc][aã]o|Chave de valida[çc][aã]o|Chave de acesso|C[oó]digo de autenticidade)\s*:?\s*([A-Za-z0-9]{5,60})/i);
  const urls = (t.match(/https?:\/\/[^\s<>"')\]]+/g) || []).filter(u => /nfs|nfe|nota|autentic|prefeitura|gov\.br|fazenda/i.test(u) && !/portal\/?$|www\.nfe\.fazenda\.gov\.br/i.test(u));
  r.link = urls[0] || '';
  return r;
}

// Linhas lançadas por integração (integ-) que repetem um pagamento que já estava na Central: junta numa só.
// Fica a linha original (do boleto); ela ganha a anotação de quem pagou e por onde.
function juntarPagamentosRepetidos() {
  if (CONFIG.PLANILHA_PRINCIPAL) return 0;
  const contas = planilha().getSheetByName(ABA_CONTAS);
  const n = contas.getLastRow() - 1;
  if (n < 2) return 0;
  const vals = contas.getRange(2, 1, n, CAB_CONTAS.length).getValues();
  const apagar = new Set();
  // as originais primeiro; entre duas de integração, fica a mais antiga
  const ordem = vals.map((r, i) => i).filter(i => /^integ-/.test(String(vals[i][9])) && vals[i][5] === 'Pago')
                    .sort((a, b) => (vals[a][1] || 0) - (vals[b][1] || 0));
  ordem.forEach(i => {
    if (apagar.has(i)) return;
    const r = vals[i];
    const j = vals.findIndex((o, k) => k !== i && !apagar.has(k) && o[5] === 'Pago' && typeof o[3] === 'number' && typeof r[3] === 'number' &&
      Math.abs(o[3] - r[3]) < 0.005 && (!/^integ-/.test(String(o[9])) || ordem.indexOf(k) < ordem.indexOf(i)) &&
      pagamentoRepetido([o], r[0], r[3], r[2], r[13], -1) === 0);
    if (j < 0) return;
    const o = vals[j];
    const nota = String(r[11] || '').replace(/^.*?(pago pelo )/, '$1');
    if (nota && String(o[11]).indexOf('pago pelo ') < 0) {
      o[11] = (o[11] ? o[11] + ' · ' : '') + nota;
      if (String(contas.getRange(j + 2, 10).getValue()) === String(o[9])) contas.getRange(j + 2, 12).setValue(o[11]);
    }
    apagar.add(i);
  });
  const lista = Array.from(apagar).sort((a, b) => b - a).filter(i => String(contas.getRange(i + 2, 10).getValue()) === String(vals[i][9]));
  arquivarIds(lista.map(i => String(vals[i][9])));
  lista.forEach(i => contas.deleteRow(i + 2));
  return lista.length;
}
