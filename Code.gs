// =============================
// CONFIGURAÇÕES GERAIS
// =============================
const PLANILHA_ID = '1SIciHP5MAmdsLi4wCouCCvumtud7TnoMiZHvL_q5WVA'; // <--- seu ID aqui
const ESTOQUE = 'Estoque';
const MOVIMENTACOES = 'Movimentações';
const NOTIFICACOES = 'Notificações';

// =============================
// OBTÉM A PLANILHA PELO ID
// =============================
function getSpreadsheet() {
  try {
    return SpreadsheetApp.openById(PLANILHA_ID);
  } catch (e) {
    throw new Error('Não foi possível abrir a planilha pelo ID. Verifique PLANILHA_ID e permissões.');
  }
}

// =============================
// GARANTE QUE AS ABAS EXISTEM (CRIA SE NAO HOUVER)
// =============================
function ensureSheetsExist() {
  const ss = getSpreadsheet();

  // Estoque
  let sEst = ss.getSheetByName(ESTOQUE);
  if (!sEst) {
    sEst = ss.insertSheet(ESTOQUE);
    sEst.clear();
    sEst.appendRow(['Código', 'Reagente', 'Quantidade', 'Fornecedor', 'Email', 'Última Entrada', 'Capacidade Máxima']);
  } else {
    // se existir, garante que pelo menos o cabeçalho exista
    if (sEst.getLastRow() === 0) sEst.appendRow(['Código', 'Reagente', 'Quantidade', 'Fornecedor', 'Email', 'Última Entrada', 'Capacidade Máxima']);
  }

  // Movimentações
  let sMov = ss.getSheetByName(MOVIMENTACOES);
  if (!sMov) {
    sMov = ss.insertSheet(MOVIMENTACOES);
    sMov.clear();
    sMov.appendRow(['Data', 'Tipo', 'Código', 'Reagente', 'Quantidade', 'Fornecedor', 'Email']);
  } else {
    if (sMov.getLastRow() === 0) sMov.appendRow(['Data', 'Tipo', 'Código', 'Reagente', 'Quantidade', 'Fornecedor', 'Email']);
  }

  // Notificações
  let sNot = ss.getSheetByName(NOTIFICACOES);
  if (!sNot) {
    sNot = ss.insertSheet(NOTIFICACOES);
    sNot.clear();
    sNot.appendRow(['Emails para notificação']);
    // deixar vazio a partir da linha 2 para inserir emails
  } else {
    if (sNot.getLastRow() === 0) sNot.appendRow(['Emails para notificação']);
  }

  return ss;
}

// =============================
// DOGET - FRONT-END
// =============================
function doGet() {
  // garante planilha e abas antes de mostrar UI
  ensureSheetsExist();
  return HtmlService.createHtmlOutputFromFile('index').setTitle('Controle de Reagentes');
}

// =============================
// AUX: OBTÉM UMA ABA IGNORANDO CASE
// =============================
function getSheetIgnoreCase(nome) {
  const ss = getSpreadsheet();
  const sheets = ss.getSheets();
  const target = nome.toLowerCase();
  for (let s of sheets) {
    const nm = s.getName();
    if (nm && nm.toLowerCase() === target) return s;
  }
  return null;
}

// =============================
// REGISTRAR MOVIMENTAÇÃO (entrada/saida)
// =============================
function registrarMovimentacao(dados, tipo) {
  // validação básica
  if (!dados || !tipo) throw new Error('Dados ou tipo ausentes.');

  // garante abas
  ensureSheetsExist();

  const ss = getSpreadsheet();
  const estoque = getSheetIgnoreCase(ESTOQUE);
  const mov = getSheetIgnoreCase(MOVIMENTACOES);
  if (!estoque || !mov) throw new Error('Abas do sistema não encontradas.');

  // normaliza campos
  const codigo = String(dados.codigo || '').trim().toUpperCase();
  const reagente = String(dados.reagente || '').trim();
  const fornecedor = String(dados.fornecedor || '').trim();
  const email = String(dados.email || '').trim();
  const qtd = Number(dados.quantidade);
  if (!codigo) throw new Error('Código é obrigatório.');
  if (!reagente) throw new Error('Reagente é obrigatório.');
  if (isNaN(qtd) || qtd <= 0) throw new Error('Quantidade inválida.');

  const data = new Date();

  // lê códigos existentes (normalizados)
  const ultimaLinha = estoque.getLastRow();
  const codigos = ultimaLinha > 1
    ? estoque.getRange(2, 1, ultimaLinha - 1, 1).getValues().flat().map(c => String(c).trim().toUpperCase())
    : [];

  const idx = codigos.indexOf(codigo);

  if (tipo === 'entrada') {
    if (idx >= 0) {
      const linha = idx + 2;
      const qtdAtual = Number(estoque.getRange(linha, 3).getValue()) || 0;
      estoque.getRange(linha, 3).setValue(qtdAtual + qtd);
      estoque.getRange(linha, 6).setValue(data); // última entrada
    } else {
      // se não existir, insere com capacidade padrão 100 (pode ser alterado manualmente)
      estoque.appendRow([codigo, reagente, qtd, fornecedor, email, data, 100]);
    }
    mov.appendRow([data, 'ENTRADA', codigo, reagente, qtd, fornecedor, email]);
  }
  else if (tipo === 'saida') {
    if (idx < 0) throw new Error('Código de barras não encontrado no estoque.');
    const linha = idx + 2;
    const qtdAtual = Number(estoque.getRange(linha, 3).getValue()) || 0;
    if (qtdAtual < qtd) throw new Error(`Estoque insuficiente. Restam apenas ${qtdAtual} unidades.`);
    const novoSaldo = qtdAtual - qtd;
    estoque.getRange(linha, 3).setValue(novoSaldo);
    mov.appendRow([data, 'SAÍDA', codigo, reagente, qtd, fornecedor, email]);
    verificarNivelBaixo(estoque, linha, codigo, reagente, novoSaldo);
  }
  else {
    throw new Error('Tipo de movimentação inválido (use "entrada" ou "saida").');
  }

  const saldo = obterSaldoAtual(codigo);
  return { mensagem: `Movimentação de ${tipo} registrada com sucesso!`, saldo };
}

// =============================
// OBTER SALDO ATUAL
// =============================
function obterSaldoAtual(codigo) {
  const estoque = getSheetIgnoreCase(ESTOQUE);
  if (!estoque) return 0;
  const ultimaLinha = estoque.getLastRow();
  if (ultimaLinha < 2) return 0;
  const codigos = estoque.getRange(2, 1, ultimaLinha - 1, 1).getValues().flat().map(c => String(c).trim().toUpperCase());
  const idx = codigos.indexOf(String(codigo || '').trim().toUpperCase());
  if (idx < 0) return 0;
  const linha = idx + 2;
  return Number(estoque.getRange(linha, 3).getValue()) || 0;
}

// =============================
// ABRIR PLANILHA (retorna URL)
// =============================
function abrirPlanilha() {
  const ss = getSpreadsheet();
  return ss.getUrl();
}

// =============================
// ALERTA: VERIFICA NIVEL BAIXO (<=30%)
// =============================
function verificarNivelBaixo(estoqueSheet, linha, codigo, reagente, novoSaldo) {
  // capacidade máxima na coluna 7 (G)
  const capacidadeMax = Number(estoqueSheet.getRange(linha, 7).getValue()) || 0;
  if (capacidadeMax <= 0) return;

  const percentual = (novoSaldo / capacidadeMax) * 100;
  if (percentual <= 30) {
    const emails = getEmailsNotificacao();
    if (!emails || emails.length === 0) return;
    const assunto = `⚠️ Alerta: Estoque baixo - ${reagente}`;
    const corpo = `O reagente "${reagente}" (código: ${codigo}) está com ${percentual.toFixed(1)}% do estoque.\n\nSaldo atual: ${novoSaldo}\nCapacidade máxima: ${capacidadeMax}\n\nVerifique a planilha de controle.`;
    MailApp.sendEmail(emails.join(','), assunto, corpo);
  }
}

// =============================
// OBTER E-MAILS DE NOTIFICAÇÃO
// =============================
function getEmailsNotificacao() {
  const ss = getSpreadsheet();
  let aba = ss.getSheetByName(NOTIFICACOES);
  if (!aba) {
    // tenta criar caso não exista (pouco provável aqui porque ensureSheetsExist já cria)
    aba = ss.insertSheet(NOTIFICACOES);
    aba.appendRow(['Emails para notificação']);
    return [];
  }
  const last = aba.getLastRow();
  if (last < 2) return [];
  return aba.getRange(2, 1, last - 1, 1).getValues().flat().map(e => String(e).trim()).filter(e => e.includes('@'));
}

// =============================
// DEBUG: LISTA NOMES DAS ABAS
// =============================
function listSheetNames() {
  const ss = getSpreadsheet();
  return ss.getSheets().map(s => s.getName());
}

