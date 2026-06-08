// ============================================================
// RELATÓRIO DE VIAGEM - Google Apps Script
// Versão: 2.0
// ============================================================
// CONFIGURAÇÃO OBRIGATÓRIA:
// 1. No Google Drive, crie uma pasta chamada "Relatórios de Viagem"
//    e cole o ID dela na variável PASTA_DRIVE_ID abaixo.
//    O ID está na URL da pasta:
//    drive.google.com/drive/folders/[ID AQUI]
//
// 2. Para adicionar o logo: substitua LOGO_URL pela URL pública
//    da imagem hospedada no Drive (com compartilhamento "qualquer
//    pessoa com o link pode visualizar") ou em outro servidor.
//
// 3. Permissões necessárias (serão solicitadas na 1ª execução):
//    - Google Drive
//    - Google Sheets UI
// ============================================================

const PASTA_DRIVE_ID = "1EHdHBeiciH08GVgheLNf2JLXgmpUueHc"; // ← OBRIGATÓRIO
const LOGO_URL = "https://drive.google.com/uc?export=view&id=1d8X8r7K-V1fG_HdkvVpGGCpS6kAs2z_v";  // ← URL pública do logo (deixe "" para espaço reservado)

// ============================================================
// MENU NA PLANILHA
// ============================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("✈️ Relatório de Viagem")
    .addItem("📋 Novo Relatório", "abrirFormulario")
    .addItem("📁 Abrir Pasta no Drive", "abrirPastaDrive")
    .addToUi();
}

function abrirPastaDrive() {
  const url = "https://drive.google.com/drive/folders/" + PASTA_DRIVE_ID;
  const html = HtmlService.createHtmlOutput(
    "<script>window.open('" + url + "','_blank');google.script.host.close();</script>"
  ).setWidth(10).setHeight(10);
  SpreadsheetApp.getUi().showModalDialog(html, "Abrindo pasta...");
}

// ============================================================
// ABRE O FORMULÁRIO PRINCIPAL
// ============================================================
function abrirFormulario() {
  const html = HtmlService.createHtmlOutput(getFormularioHTML())
    .setTitle("Relatório de Viagem")
    .setWidth(920)
    .setHeight(780);
  SpreadsheetApp.getUi().showModalDialog(html, "Novo Relatório de Viagem");
}

// ============================================================
// RECEBE DADOS DO FORMULÁRIO, GERA PDF E SALVA NO DRIVE
// ============================================================
function processarFormulario(dados) {
  try {
    // Valida ID da pasta
    if (!PASTA_DRIVE_ID || PASTA_DRIVE_ID === "COLE_O_ID_DA_PASTA_AQUI") {
      return { sucesso: false, erro: "Configure o ID da pasta no código (variável PASTA_DRIVE_ID)." };
    }

    var pasta;
    try {
      pasta = DriveApp.getFolderById(PASTA_DRIVE_ID);
    } catch (e) {
      return { sucesso: false, erro: "Pasta não encontrada. Verifique o PASTA_DRIVE_ID. Detalhe: " + e.message };
    }

    var pdfBlob = gerarPDF(dados);

    var solicitante = (dados.solicitante || "SemNome").replace(/\s+/g, "_");
    var rota = (dados.rota || "SemRota").replace(/\s+/g, "_");
    var rev = dados.revisao || "00";
    var dataHora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd_HHmm");
    var nomeArquivo = "Relatorio_" + solicitante + "_" + rota + "_Rev" + rev + "_" + dataHora + ".pdf";

    var arquivo = pasta.createFile(pdfBlob.setName(nomeArquivo));
    var urlArquivo = arquivo.getUrl();

    return { sucesso: true, url: urlArquivo, nome: nomeArquivo };
  } catch (e) {
    return { sucesso: false, erro: e.message };
  }
}

// ============================================================
// GERA PDF CONVERTENDO HTML → PDF VIA GOOGLE DRIVE
// ============================================================
function gerarPDF(d) {
  var htmlContent = gerarHTMLRelatorio(d);
  var blob = Utilities.newBlob(htmlContent, "text/html", "relatorio_temp.html");
  var tempFile = DriveApp.createFile(blob);
  var pdf = tempFile.getAs("application/pdf");
  tempFile.setTrashed(true);
  return pdf;
}

// ============================================================
// MONTA O HTML DO RELATÓRIO (layout do PDF)
// ============================================================
function gerarHTMLRelatorio(d) {
  var fmt = function(v) { return v || "—"; };
  var moeda = function(v) {
    var n = parseFloat(v);
    if (isNaN(n)) return "R$ 0,00";
    return "R$ " + n.toFixed(2).replace(".", ",").replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  };

  // Totais
  var totalHospedagem = 0;
  var hotelRows = "";
  var hoteis = d.hoteis || [];
  for (var i = 0; i < hoteis.length; i++) {
    var h = hoteis[i];
    var tH = (parseFloat(h.nDiarias) || 0) * (parseFloat(h.valorDiaria) || 0);
    totalHospedagem += tH;
    hotelRows += '<div class="secao-sub">' +
      '<div class="secao-sub-titulo">&#127968; Hotel ' + (i + 1) + '</div>' +
      '<table class="tabela-dados">' +
      '<tr><td class="label">Nome do Hotel</td><td>' + fmt(h.nome) + '</td><td class="label">Endere&ccedil;o</td><td>' + fmt(h.endereco) + '</td></tr>' +
      '<tr><td class="label">Telefone</td><td>' + fmt(h.telefone) + '</td><td class="label">Check-in</td><td>' + fmt(h.checkIn) + '</td></tr>' +
      '<tr><td class="label">Check-out</td><td>' + fmt(h.checkOut) + '</td><td class="label">N&ordm; de Di&aacute;rias</td><td>' + fmt(h.nDiarias) + '</td></tr>' +
      '<tr><td class="label">Valor da Di&aacute;ria</td><td>' + moeda(h.valorDiaria) + '</td><td class="label total-cell">Total Hotel ' + (i + 1) + '</td><td class="total-val">' + moeda(tH) + '</td></tr>' +
      '</table></div>';
  }

  var totalVeiculo = (parseFloat(d.qtdDiariasVeiculo) || 0) * (parseFloat(d.valorDiariaVeiculo) || 0);
  var totalAlimentacao = (parseFloat(d.diariasAlimentacao) || 0) * (parseFloat(d.valorDiariaAlimentacao) || 0);
  var totalPassagem = d.transporteAereo ? ((parseFloat(d.valorPassagemIda) || 0) + (parseFloat(d.valorPassagemVolta) || 0)) : 0;
  var totalGeral = totalHospedagem + totalVeiculo + totalAlimentacao +
    (parseFloat(d.aplicativosTransporte) || 0) +
    (parseFloat(d.combustivel) || 0) +
    (parseFloat(d.pedagio) || 0) +
    totalPassagem;

  // Destinos adicionais
  var destinosHTML = "";
  var destinos = d.destinosAdicionais || [];
  for (var j = 0; j < destinos.length; j++) {
    destinosHTML += '<tr><td class="label">Destino ' + (j + 2) + '</td><td>' + fmt(destinos[j]) + '</td><td></td><td></td></tr>';
  }

  // Aéreo
  var aereoHTML = "";
  if (d.transporteAereo) {
    aereoHTML = '<div class="secao">' +
      '<div class="secao-titulo">&#9992;&#65039; Transporte A&eacute;reo</div>' +
      '<div class="secao-conteudo"><table class="tabela-dados">' +
      '<tr><td class="label">Companhia</td><td>' + fmt(d.companhiaAerea) + '</td><td class="label">Origem</td><td>' + fmt(d.origemAereo) + '</td></tr>' +
      '<tr><td class="label">Destino</td><td>' + fmt(d.destinoAereo) + '</td><td class="label">Despachar Mala</td><td>' + fmt(d.despacharMala) + '</td></tr>' +
      '<tr><td class="label">Data Embarque</td><td>' + fmt(d.dataEmbarque) + '</td><td class="label">Hor&aacute;rio Sa&iacute;da</td><td>' + fmt(d.horarioSaida) + '</td></tr>' +
      '<tr><td class="label">Hor&aacute;rio Chegada (Ida)</td><td>' + fmt(d.horarioChegadaIda) + '</td><td class="label">Data Retorno</td><td>' + fmt(d.dataRetorno) + '</td></tr>' +
      '<tr><td class="label">Hor&aacute;rio Retorno</td><td>' + fmt(d.horarioRetorno) + '</td><td class="label">Hor&aacute;rio Chegada (Volta)</td><td>' + fmt(d.horarioChegadaVolta) + '</td></tr>' +
      '<tr><td class="label">Passagem Ida</td><td>' + moeda(d.valorPassagemIda) + '</td><td class="label">Passagem Volta</td><td>' + moeda(d.valorPassagemVolta) + '</td></tr>' +
      '<tr><td class="label total-cell" colspan="2">Total Passagens (Ida + Volta)</td><td class="total-val" colspan="2">' + moeda(totalPassagem) + '</td></tr>' +
      '</table></div></div>';
  }

  var logoBase64 = "";
try {
  var logoId = "1d8X8r7K-V1fG_HdkvVpGGCpS6kAs2z_v";
  var logoBlob = DriveApp.getFileById(logoId).getBlob();
  logoBase64 = "data:image/png;base64," + Utilities.base64Encode(logoBlob.getBytes());
} catch(e) {}

var logoHTML = logoBase64
  ? '<img src="' + logoBase64 + '" style="max-height:70px;max-width:200px;object-fit:contain;" alt="Logo"/>'
  : '<div style="width:180px;height:60px;border:2px dashed #90CAF9;display:flex;align-items:center;justify-content:center;color:#90CAF9;font-size:10px;border-radius:6px;text-align:center;padding:4px;">INSIRA O LOGO</div>';

  var dataGeracao = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy 'às' HH:mm");

  return '<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8"/>' +
    '<style>' +
    '* { box-sizing: border-box; margin: 0; padding: 0; }' +
    'body { font-family: Arial, sans-serif; font-size: 9.5pt; color: #1a1a2e; background: #fff; }' +
    '.pagina { padding: 24px 28px; max-width: 780px; margin: 0 auto; }' +
    '.cabecalho { display: flex; justify-content: space-between; align-items: center; border-bottom: 3px solid #1565C0; padding-bottom: 12px; margin-bottom: 16px; }' +
    '.cab-titulo { font-size: 17pt; font-weight: 700; color: #1565C0; }' +
    '.cab-subtitulo { font-size: 8.5pt; color: #666; margin-top: 3px; }' +
    '.cab-meta { display: flex; gap: 16px; margin-top: 8px; }' +
    '.cab-meta-item { background: #E3F2FD; border-left: 3px solid #1565C0; padding: 4px 10px; border-radius: 0 4px 4px 0; }' +
    '.meta-label { font-size: 7pt; color: #555; font-weight: 700; text-transform: uppercase; }' +
    '.meta-val { font-size: 10pt; font-weight: 700; color: #1565C0; }' +
    '.secao { margin-bottom: 12px; border: 1px solid #BBDEFB; border-radius: 7px; overflow: hidden; }' +
    '.secao-titulo { background: #fff; color: #2E7D32; font-weight: 700; font-size: 10pt; padding: 6px 14px; }' +
    '.secao-conteudo { padding: 8px 10px; }' +
    '.secao-sub { margin: 8px 0 4px 0; border: 1px solid #E3F2FD; border-radius: 5px; overflow: hidden; }' +
    '.secao-sub-titulo { background: #E3F2FD; color: #1565C0; font-weight: 700; font-size: 9pt; padding: 5px 12px; }' +
    '.tabela-dados { width: 100%; border-collapse: collapse; }' +
    '.tabela-dados td { padding: 5px 9px; border-bottom: 1px solid #F0F4FF; font-size: 9pt; vertical-align: middle; }' +
    '.tabela-dados tr:last-child td { border-bottom: none; }' +
    '.tabela-dados tr:nth-child(even) { background: #F8FBFF; }' +
    'td.label { font-weight: 700; color: #1565C0; width: 17%; font-size: 8pt; text-transform: uppercase; background: transparent !important; white-space: nowrap; }' +
    'td.total-cell { font-weight: 700; color: #0D47A1; font-size: 8.5pt; text-transform: uppercase; }' +
    'td.total-val { font-weight: 700; color: #0D47A1; font-size: 11pt; }' +
    '.total-geral { background: #fff; color: #2E7D32; border-radius: 8px; padding: 13px 18px; margin-top: 14px; display: flex; justify-content: space-between; align-items: center; }' +
    '.total-geral-label { font-size: 11pt; font-weight: 700; text-transform: uppercase; }' +
    '.total-geral-valor { font-size: 20pt; font-weight: 700; }' +
    '.assinaturas { display: flex; justify-content: space-around; margin-top: 32px; }' +
    '.assinatura-linha { border-top: 1px solid #333; display: inline-block; width: 200px; padding-top: 5px; font-size: 8.5pt; color: #444; text-align: center; }' +
    '.rodape { margin-top: 20px; border-top: 1px solid #BBDEFB; padding-top: 10px; display: flex; justify-content: space-between; font-size: 7.5pt; color: #999; }' +
    '</style></head><body><div class="pagina">' +

    // CABEÇALHO
    '<div class="cabecalho">' +
    '<div>' +
    '<div class="cab-titulo">Solicita&ccedil;&atilde;o de Viagem</div>' +
    '<div class="cab-subtitulo">Relat&oacute;rio gerado em ' + dataGeracao + '</div>' +
    '<div class="cab-meta">' +
    '<div class="cab-meta-item"><div class="meta-label">Rota</div><div class="meta-val">' + fmt(d.rota) + '</div></div>' +
    '<div class="cab-meta-item"><div class="meta-label">Revis&atilde;o</div><div class="meta-val">Rev. ' + fmt(d.revisao) + '</div></div>' +
    '</div></div>' +
    '<div>' + logoHTML + '</div>' +
    '</div>' +

    // SOLICITANTE
    '<div class="secao"><div class="secao-titulo">&#128100; Dados do Solicitante</div><div class="secao-conteudo">' +
    '<table class="tabela-dados">' +
    '<tr><td class="label">Solicitante</td><td>' + fmt(d.solicitante) + '</td><td class="label">Colaborador</td><td>' + fmt(d.colaborador) + '</td></tr>' +
    '<tr><td class="label">CPF</td><td>' + fmt(d.cpf) + '</td><td class="label">CNH</td><td>' + fmt(d.cnh) + '</td></tr>' +
    '<tr><td class="label">E-mail</td><td>' + fmt(d.email) + '</td><td class="label">Dt. Nascimento</td><td>' + fmt(d.dataNascimento) + '</td></tr>' +
    '<tr><td class="label">Telefone</td><td>' + fmt(d.telefone) + '</td><td class="label">Setor</td><td>' + fmt(d.setor) + '</td></tr>' +
    '<tr><td class="label">Origem</td><td>' + fmt(d.origem) + '</td><td class="label">Destino 1</td><td>' + fmt(d.destino) + '</td></tr>' +
    destinosHTML +
    '<tr><td class="label">Finalidade</td><td>' + fmt(d.finalidade) + '</td><td class="label">Local</td><td>' + fmt(d.local) + '</td></tr>' +
    '</table></div></div>' +

    // HOSPEDAGEM
    '<div class="secao"><div class="secao-titulo">&#127968; Hospedagem</div><div class="secao-conteudo">' +
    hotelRows +
    '<table class="tabela-dados" style="margin-top:6px;"><tr>' +
    '<td class="label total-cell" style="width:60%">Total Geral Hospedagem</td>' +
    '<td class="total-val">' + moeda(totalHospedagem) + '</td>' +
    '</tr></table>' +
    '</div></div>' +

    // VEÍCULOS
    '<div class="secao"><div class="secao-titulo">&#128663; Loca&ccedil;&atilde;o de Ve&iacute;culos</div><div class="secao-conteudo">' +
    '<table class="tabela-dados">' +
    '<tr><td class="label">Ag&ecirc;ncia Retirada</td><td>' + fmt(d.agenciaRetirada) + '</td><td class="label">Data Retirada</td><td>' + fmt(d.dataRetirada) + '</td></tr>' +
    '<tr><td class="label">Hor&aacute;rio Retirada</td><td>' + fmt(d.horarioRetirada) + '</td><td class="label">Ag&ecirc;ncia Devolu&ccedil;&atilde;o</td><td>' + fmt(d.agenciaDevolucao) + '</td></tr>' +
    '<tr><td class="label">Data Devolu&ccedil;&atilde;o</td><td>' + fmt(d.dataDevolucao) + '</td><td class="label">Hor&aacute;rio Devolu&ccedil;&atilde;o</td><td>' + fmt(d.horarioDevolucao) + '</td></tr>' +
    '<tr><td class="label">Qtd. Di&aacute;rias</td><td>' + fmt(d.qtdDiariasVeiculo) + '</td><td class="label">Valor da Di&aacute;ria</td><td>' + moeda(d.valorDiariaVeiculo) + '</td></tr>' +
    '<tr><td class="label total-cell" colspan="2">Total Loca&ccedil;&atilde;o de Ve&iacute;culos</td><td class="total-val" colspan="2">' + moeda(totalVeiculo) + '</td></tr>' +
    '</table></div></div>' +

    // OUTROS GASTOS
    '<div class="secao"><div class="secao-titulo">&#128176; Outros Gastos</div><div class="secao-conteudo">' +
    '<table class="tabela-dados">' +
    '<tr><td class="label">Di&aacute;rias Alimenta&ccedil;&atilde;o</td><td>' + fmt(d.diariasAlimentacao) + '</td><td class="label">Valor Di&aacute;ria Alim.</td><td>' + moeda(d.valorDiariaAlimentacao) + '</td></tr>' +
    '<tr><td class="label total-cell">Total Alimenta&ccedil;&atilde;o</td><td class="total-val">' + moeda(totalAlimentacao) + '</td><td class="label">Aplicativos Transp.</td><td>' + moeda(d.aplicativosTransporte) + '</td></tr>' +
    '<tr><td class="label">Combust&iacute;vel</td><td>' + moeda(d.combustivel) + '</td><td class="label">Ped&aacute;gio</td><td>' + moeda(d.pedagio) + '</td></tr>' +
    '</table></div></div>' +

    // AÉREO (condicional)
    aereoHTML +

    // TOTAL GERAL
    '<div class="total-geral">' +
    '<span class="total-geral-label">&#128188; Valor Total Gasto na Viagem</span>' +
    '<span class="total-geral-valor">' + moeda(totalGeral) + '</span>' +
    '</div>' +

    // ASSINATURAS
    '<div class="assinaturas">' +
    '<div><div class="assinatura-linha">Solicitante</div></div>' +
    '<div><div class="assinatura-linha">Aprovador</div></div>' +
    '<div><div class="assinatura-linha">Financeiro</div></div>' +
    '</div>' +

    // RODAPÉ
    '<div class="rodape"><span>Rota: ' + fmt(d.rota) + ' | Rev. ' + fmt(d.revisao) + '</span><span>Documento gerado automaticamente via Google Sheets</span></div>' +

    '</div></body></html>';
}

// ============================================================
// HTML DO FORMULÁRIO
// ============================================================
function getFormularioHTML() {
  return '<!DOCTYPE html>\n<html lang="pt-BR">\n<head>\n<meta charset="UTF-8"/>\n<meta name="viewport" content="width=device-width, initial-scale=1"/>\n<style>\n' +
  '* { box-sizing: border-box; margin: 0; padding: 0; }\n' +
  'body { font-family: "Segoe UI", Arial, sans-serif; font-size: 13px; background: #f0f4f8; color: #1a1a2e; }\n' +
  '.topo { background: linear-gradient(135deg,#1565C0,#1976D2); color:#fff; padding:14px 20px; display:flex; justify-content:space-between; align-items:center; position:sticky; top:0; z-index:50; }\n' +
  '.topo h1 { font-size:14pt; font-weight:700; }\n' +
  '.topo-campos { display:flex; gap:12px; align-items:center; }\n' +
  '.topo-campo { display:flex; flex-direction:column; }\n' +
  '.topo-campo label { font-size:8pt; opacity:0.8; margin-bottom:2px; }\n' +
  '.topo-campo input { background:rgba(255,255,255,0.2); border:1px solid rgba(255,255,255,0.4); color:#fff; border-radius:5px; padding:5px 9px; font-size:10pt; width:130px; }\n' +
  '.topo-campo input::placeholder { color:rgba(255,255,255,0.6); }\n' +
  '.conteudo { padding:14px 16px; overflow-y:auto; max-height:calc(100vh - 155px); }\n' +
  '.secao { background:#fff; border-radius:10px; margin-bottom:12px; box-shadow:0 2px 8px rgba(0,0,0,0.07); overflow:hidden; }\n' +
  '.secao-header { background:linear-gradient(90deg,#1565C0,#1976D2); color:#fff; padding:8px 16px; font-weight:700; font-size:10pt; }\n' +
  '.secao-body { padding:12px 14px; }\n' +
  '.grid { display:grid; grid-template-columns:1fr 1fr; gap:9px; }\n' +
  '.full { grid-column:1/-1; }\n' +
  '.campo { display:flex; flex-direction:column; gap:3px; }\n' +
  '.campo label { font-size:8pt; font-weight:700; color:#1565C0; text-transform:uppercase; letter-spacing:0.3px; }\n' +
  '.campo input, .campo select { border:1.5px solid #BBDEFB; border-radius:6px; padding:7px 10px; font-size:10.5pt; background:#FAFEFF; outline:none; transition:border 0.2s; }\n' +
  '.campo input:focus, .campo select:focus { border-color:#1565C0; background:#fff; }\n' +
  '.lista-dinamica { display:flex; flex-direction:column; gap:7px; }\n' +
  '.item-row { display:flex; gap:6px; align-items:center; }\n' +
  '.item-row input { flex:1; border:1.5px solid #BBDEFB; border-radius:6px; padding:7px 10px; font-size:10.5pt; outline:none; }\n' +
  '.item-row input:focus { border-color:#1565C0; }\n' +
  '.btn-add { background:#1565C0; color:#fff; border:none; border-radius:6px; padding:7px 13px; cursor:pointer; font-size:13pt; font-weight:700; white-space:nowrap; line-height:1; }\n' +
  '.btn-add:hover { background:#0D47A1; }\n' +
  '.btn-rem { background:#ef5350; color:#fff; border:none; border-radius:6px; padding:7px 11px; cursor:pointer; font-weight:700; font-size:11pt; line-height:1; }\n' +
  '.btn-rem:hover { background:#c62828; }\n' +
  '.checkbox-row { display:flex; align-items:center; gap:10px; padding:10px 0 4px; }\n' +
  '.checkbox-row input[type=checkbox] { width:18px; height:18px; cursor:pointer; accent-color:#1565C0; }\n' +
  '.checkbox-row label { font-weight:600; color:#1565C0; cursor:pointer; font-size:10.5pt; }\n' +
  '.secao-oculta { display:none; margin-top:10px; border-top:1px solid #E3F2FD; padding-top:10px; }\n' +
  '.total-preview { background:#E3F2FD; border-left:4px solid #1565C0; border-radius:0 6px 6px 0; padding:7px 13px; margin-top:5px; font-size:10pt; font-weight:700; color:#0D47A1; }\n' +
  '.rodape-fixo { position:fixed; bottom:0; left:0; right:0; background:#fff; border-top:2px solid #BBDEFB; padding:10px 16px; display:flex; gap:10px; justify-content:flex-end; z-index:100; }\n' +
  '.btn-salvar { background:linear-gradient(90deg,#1565C0,#1976D2); color:#fff; border:none; border-radius:8px; padding:10px 26px; font-size:11pt; font-weight:700; cursor:pointer; box-shadow:0 3px 10px rgba(21,101,192,0.3); }\n' +
  '.btn-salvar:hover { background:linear-gradient(90deg,#0D47A1,#1565C0); }\n' +
  '.btn-cancelar { background:#fff; color:#666; border:1.5px solid #ccc; border-radius:8px; padding:10px 20px; font-size:11pt; cursor:pointer; }\n' +
  '.btn-cancelar:hover { background:#f5f5f5; }\n' +
  '.overlay { display:none; position:fixed; inset:0; background:rgba(0,0,0,0.5); z-index:200; align-items:center; justify-content:center; }\n' +
  '.overlay.ativo { display:flex; }\n' +
  '.modal { background:#fff; border-radius:12px; max-width:580px; width:92%; max-height:88vh; overflow-y:auto; box-shadow:0 8px 40px rgba(0,0,0,0.25); }\n' +
  '.modal-header { background:linear-gradient(90deg,#1565C0,#1976D2); color:#fff; padding:13px 18px; border-radius:12px 12px 0 0; font-size:12pt; font-weight:700; }\n' +
  '.modal-body { padding:16px 18px; }\n' +
  '.modal-secao { margin-bottom:13px; }\n' +
  '.modal-secao-titulo { font-weight:700; color:#1565C0; border-bottom:1px solid #E3F2FD; padding-bottom:4px; margin-bottom:7px; font-size:9.5pt; text-transform:uppercase; }\n' +
  '.modal-grid { display:grid; grid-template-columns:1fr 1fr; gap:5px; }\n' +
  '.modal-item label { font-size:7.5pt; color:#888; font-weight:700; text-transform:uppercase; }\n' +
  '.modal-item span { font-size:9.5pt; color:#1a1a2e; display:block; }\n' +
  '.modal-total { background:linear-gradient(90deg,#0D47A1,#1565C0); color:#fff; border-radius:8px; padding:12px 16px; display:flex; justify-content:space-between; align-items:center; margin-top:10px; }\n' +
  '.modal-total-label { font-size:10pt; font-weight:700; }\n' +
  '.modal-total-val { font-size:17pt; font-weight:700; }\n' +
  '.modal-rodape { display:flex; gap:10px; justify-content:flex-end; padding:12px 18px; border-top:1px solid #eee; }\n' +
  '.btn-confirmar { background:#2E7D32; color:#fff; border:none; border-radius:8px; padding:10px 22px; font-size:11pt; font-weight:700; cursor:pointer; }\n' +
  '.btn-confirmar:hover { background:#1B5E20; }\n' +
  '.btn-editar { background:#fff; color:#1565C0; border:1.5px solid #1565C0; border-radius:8px; padding:10px 18px; font-size:11pt; cursor:pointer; }\n' +
  '.loading { display:none; text-align:center; padding:22px; }\n' +
  '.loading p { margin-top:12px; color:#1565C0; font-weight:600; }\n' +
  '.sucesso { display:none; text-align:center; padding:22px; }\n' +
  '.sucesso-icon { font-size:38pt; }\n' +
  '.sucesso p { margin-top:8px; color:#2E7D32; font-size:11pt; font-weight:600; }\n' +
  '.sucesso a { color:#1565C0; font-size:10pt; display:inline-block; margin-top:8px; }\n' +
  '.erro-msg { background:#FFEBEE; color:#C62828; border-radius:6px; padding:10px 14px; margin-top:8px; display:none; font-size:10pt; }\n' +
  '</style>\n</head>\n<body>\n' +

  // TOPO
  '<div class="topo">' +
  '<h1>✈️ Solicitação de Viagem</h1>' +
  '<div class="topo-campos">' +
  '<div class="topo-campo"><label>Rota</label><input type="text" id="rota" placeholder="Ex: SP → RJ"/></div>' +
  '<div class="topo-campo"><label>Revisão</label><input type="text" id="revisao" placeholder="00" style="width:60px;"/></div>' +
  '</div></div>' +

  '<div class="conteudo">' +

  // SOLICITANTE
  '<div class="secao"><div class="secao-header">👤 Dados do Solicitante</div><div class="secao-body">' +
  '<div class="grid">' +
  '<div class="campo"><label>Solicitante</label><input type="text" id="solicitante" placeholder="Nome do solicitante"/></div>' +
  '<div class="campo"><label>Colaborador</label><input type="text" id="colaborador" placeholder="Nome do colaborador"/></div>' +
  '<div class="campo"><label>CPF</label><input type="text" id="cpf" placeholder="000.000.000-00" oninput="mascaraCPF(this)"/></div>' +
  '<div class="campo"><label>CNH</label><input type="text" id="cnh" placeholder="Nº da CNH"/></div>' +
  '<div class="campo"><label>E-mail</label><input type="email" id="email" placeholder="email@empresa.com"/></div>' +
  '<div class="campo"><label>Data de Nascimento</label><input type="date" id="dataNascimento"/></div>' +
  '<div class="campo"><label>Telefone</label><input type="text" id="telefone" placeholder="(00) 00000-0000" oninput="mascaraTel(this)"/></div>' +
  '<div class="campo"><label>Setor</label><input type="text" id="setor" placeholder="Setor/Departamento"/></div>' +
  '<div class="campo"><label>Origem</label><input type="text" id="origem" placeholder="Cidade de origem"/></div>' +
  '<div class="campo full"><label>Destino(s)</label>' +
  '<div class="lista-dinamica" id="destinosContainer">' +
  '<div class="item-row"><input type="text" id="destino" placeholder="Destino 1"/>' +
  '<button class="btn-add" onclick="addDestino()" title="Adicionar destino">＋</button></div>' +
  '</div></div>' +
  '<div class="campo full"><label>Finalidade da Viagem</label><input type="text" id="finalidade" placeholder="Objetivo da viagem"/></div>' +
  '<div class="campo full"><label>Local</label><input type="text" id="local" placeholder="Local da atividade"/></div>' +
  '</div></div></div>' +

  // HOSPEDAGEM
  '<div class="secao"><div class="secao-header">🏨 Hospedagem</div><div class="secao-body">' +
  '<div id="hoteisContainer"></div>' +
  '<button class="btn-add" style="margin-top:10px;font-size:10pt;padding:8px 16px;" onclick="addHotel()">＋ Adicionar Hotel</button>' +
  '<div class="total-preview" id="totalHospGeral" style="margin-top:10px;">Total Geral Hospedagem: R$ 0,00</div>' +
  '</div></div>' +

  // VEÍCULOS
  '<div class="secao"><div class="secao-header">🚗 Locação de Veículos</div><div class="secao-body">' +
  '<div class="grid">' +
  '<div class="campo"><label>Agência de Retirada</label><input type="text" id="agenciaRetirada" placeholder="Local de retirada" oninput="espelharAgencia()"/></div>' +
  '<div class="campo"><label>Data de Retirada</label><input type="date" id="dataRetirada"/></div>' +
  '<div class="campo"><label>Horário de Retirada</label><input type="time" id="horarioRetirada"/></div>' +
  '<div class="campo"><label>Agência de Devolução</label><input type="text" id="agenciaDevolucao" placeholder="(igual à retirada)"/></div>' +
  '<div class="campo"><label>Data de Devolução</label><input type="date" id="dataDevolucao"/></div>' +
  '<div class="campo"><label>Horário de Devolução</label><input type="time" id="horarioDevolucao"/></div>' +
  '<div class="campo"><label>Qtd. Diárias</label><input type="number" id="qtdDiariasVeiculo" placeholder="0" min="0" oninput="calcVeiculo()"/></div>' +
  '<div class="campo"><label>Valor da Diária (R$)</label><input type="number" id="valorDiariaVeiculo" placeholder="0,00" step="0.01" min="0" oninput="calcVeiculo()"/></div>' +
  '</div>' +
  '<div class="total-preview" id="totalVeiculo" style="margin-top:8px;">Total Locação de Veículos: R$ 0,00</div>' +
  '</div></div>' +

  // OUTROS GASTOS
  '<div class="secao"><div class="secao-header">💰 Outros Gastos</div><div class="secao-body">' +
  '<div class="grid">' +
  '<div class="campo"><label>Diárias Alimentação</label><input type="number" id="diariasAlimentacao" placeholder="0" min="0" oninput="calcAlimentacao()"/></div>' +
  '<div class="campo"><label>Valor Diária Alimentação (R$)</label><input type="number" id="valorDiariaAlimentacao" placeholder="0,00" step="0.01" min="0" oninput="calcAlimentacao()"/></div>' +
  '<div class="campo"><label>Aplicativos de Transporte (R$)</label><input type="number" id="aplicativosTransporte" placeholder="0,00" step="0.01" min="0" oninput="calcTotal()"/></div>' +
  '<div class="campo"><label>Combustível (R$)</label><input type="number" id="combustivel" placeholder="0,00" step="0.01" min="0" oninput="calcTotal()"/></div>' +
  '<div class="campo"><label>Pedágio (R$)</label><input type="number" id="pedagio" placeholder="0,00" step="0.01" min="0" oninput="calcTotal()"/></div>' +
  '</div>' +
  '<div class="total-preview" id="totalAlimentacao" style="margin-top:8px;">Total Alimentação: R$ 0,00</div>' +
  '</div></div>' +

  // TRANSPORTE AÉREO
  '<div class="secao"><div class="secao-header">✈️ Transporte Aéreo</div><div class="secao-body">' +
  '<div class="checkbox-row"><input type="checkbox" id="chkAereo" onchange="toggleAereo()"/>' +
  '<label for="chkAereo">Inclui transporte aéreo nesta viagem</label></div>' +
  '<div class="secao-oculta" id="aereoSection"><div class="grid">' +
  '<div class="campo"><label>Companhia Aérea</label><input type="text" id="companhiaAerea" placeholder="Ex: LATAM, GOL, Azul"/></div>' +
  '<div class="campo"><label>Origem (Aeroporto)</label><input type="text" id="origemAereo" placeholder="Cidade / Aeroporto"/></div>' +
  '<div class="campo"><label>Destino (Aeroporto)</label><input type="text" id="destinoAereo" placeholder="Cidade / Aeroporto"/></div>' +
  '<div class="campo"><label>Despachar Mala</label><select id="despacharMala"><option value="">Selecione</option><option value="Não">Não</option><option value="Sim">Sim</option></select></div>' +
  '<div class="campo"><label>Data do Embarque</label><input type="date" id="dataEmbarque"/></div>' +
  '<div class="campo"><label>Horário Saída</label><input type="time" id="horarioSaida"/></div>' +
  '<div class="campo"><label>Horário Chegada (Ida)</label><input type="time" id="horarioChegadaIda"/></div>' +
  '<div class="campo"><label>Data de Retorno</label><input type="date" id="dataRetorno"/></div>' +
  '<div class="campo"><label>Horário Retorno</label><input type="time" id="horarioRetorno"/></div>' +
  '<div class="campo"><label>Horário Chegada (Volta)</label><input type="time" id="horarioChegadaVolta"/></div>' +
  '<div class="campo"><label>Valor Passagem Ida (R$)</label><input type="number" id="valorPassagemIda" placeholder="0,00" step="0.01" min="0" oninput="calcPassagem()"/></div>' +
  '<div class="campo"><label>Valor Passagem Volta (R$)</label><input type="number" id="valorPassagemVolta" placeholder="0,00" step="0.01" min="0" oninput="calcPassagem()"/></div>' +
  '</div><div class="total-preview" id="totalPassagem" style="margin-top:8px;">Total Passagens (Ida + Volta): R$ 0,00</div>' +
  '</div></div></div>' +

  // TOTAL PREVIEW
  '<div style="background:linear-gradient(90deg,#0D47A1,#1565C0);color:#fff;border-radius:10px;padding:13px 18px;display:flex;justify-content:space-between;align-items:center;margin-bottom:75px;">' +
  '<span style="font-size:11pt;font-weight:700;text-transform:uppercase;">💼 Total Estimado da Viagem</span>' +
  '<span style="font-size:18pt;font-weight:700;" id="totalGeralPreview">R$ 0,00</span>' +
  '</div>' +
  '</div>' + // fim conteudo

  // RODAPÉ FIXO
  '<div class="rodape-fixo">' +
  '<button class="btn-cancelar" onclick="google.script.host.close()">Cancelar</button>' +
  '<button class="btn-salvar" onclick="abrirConferencia()">📄 Pré-visualizar e Salvar</button>' +
  '</div>' +

  // OVERLAY MODAL CONFERÊNCIA
  '<div class="overlay" id="overlayConferencia">' +
  '<div class="modal">' +
  '<div class="modal-header">📋 Conferência dos Dados — Tudo certo?</div>' +
  '<div class="modal-body" id="modalConteudo"></div>' +
  '<div id="loadingSection" class="loading"><div style="font-size:28pt;">⏳</div><p>Gerando PDF e salvando no Google Drive...</p></div>' +
  '<div id="sucessoSection" class="sucesso"><div class="sucesso-icon">✅</div><p>PDF gerado e salvo com sucesso!</p><a id="linkPDF" href="#" target="_blank">📄 Abrir PDF no Drive</a></div>' +
  '<div class="erro-msg" id="erroMsg"></div>' +
  '<div class="modal-rodape" id="modalBotoes">' +
  '<button class="btn-editar" onclick="fecharConferencia()">✏️ Voltar e Editar</button>' +
  '<button class="btn-confirmar" onclick="confirmarSalvar()">✅ Confirmar e Gerar PDF</button>' +
  '</div></div></div>' +

  // JAVASCRIPT
  '<script>\n' +
  '// ── HOTÉIS DINÂMICOS ─────────────────────────\n' +
  'var hoteis = [];\n' +
  'var hotelCount = 0;\n' +
  '\n' +
  'function addHotel() {\n' +
  '  hotelCount++;\n' +
  '  var idx = hotelCount;\n' +
  '  hoteis.push({ idx: idx });\n' +
  '  var cont = document.getElementById("hoteisContainer");\n' +
  '  var div = document.createElement("div");\n' +
  '  div.id = "hotelBlock_" + idx;\n' +
  '  div.style.cssText = "border:1px solid #BBDEFB;border-radius:8px;padding:10px 12px;margin-bottom:10px;position:relative;";\n' +
  '  div.innerHTML =\n' +
  '    \'<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">\' +\n' +
  '    \'<span style="font-weight:700;color:#1565C0;font-size:10pt;">🏨 Hotel \' + idx + \'</span>\' +\n' +
  '    \'<button class="btn-rem" onclick="remHotel(\' + idx + \')">✕ Remover</button>\' +\n' +
  '    \'</div>\' +\n' +
  '    \'<div class="grid">\' +\n' +
  '    \'<div class="campo"><label>Nome do Hotel</label><input type="text" id="hNome_\' + idx + \'" placeholder="Nome do hotel" oninput="calcHotel(\' + idx + \')"/></div>\' +\n' +
  '    \'<div class="campo"><label>Endereço do Hotel</label><input type="text" id="hEnd_\' + idx + \'" placeholder="Endereço completo"/></div>\' +\n' +
  '    \'<div class="campo"><label>Telefone do Hotel</label><input type="text" id="hTel_\' + idx + \'" placeholder="(00) 0000-0000"/></div>\' +\n' +
  '    \'<div class="campo"><label>Data Check-in</label><input type="date" id="hCI_\' + idx + \'"/></div>\' +\n' +
  '    \'<div class="campo"><label>Data Check-out</label><input type="date" id="hCO_\' + idx + \'"/></div>\' +\n' +
  '    \'<div class="campo"><label>Nº de Diárias</label><input type="number" id="hND_\' + idx + \'" placeholder="0" min="0" oninput="calcHotel(\' + idx + \')"/></div>\' +\n' +
  '    \'<div class="campo"><label>Valor da Diária (R$)</label><input type="number" id="hVD_\' + idx + \'" placeholder="0,00" step="0.01" min="0" oninput="calcHotel(\' + idx + \')"/></div>\' +\n' +
  '    \'<div class="campo" style="justify-content:flex-end;">\' +\n' +
  '    \'  <label style="visibility:hidden">x</label>\' +\n' +
  '    \'  <div class="total-preview" id="hTotal_\' + idx + \'">Total Hotel \' + idx + \': R$ 0,00</div>\' +\n' +
  '    \'</div></div>\';\n' +
  '  cont.appendChild(div);\n' +
  '}\n' +
  '\n' +
  'function remHotel(idx) {\n' +
  '  var el = document.getElementById("hotelBlock_" + idx);\n' +
  '  if (el) el.remove();\n' +
  '  hoteis = hoteis.filter(function(h){ return h.idx !== idx; });\n' +
  '  calcHospedagemTotal();\n' +
  '}\n' +
  '\n' +
  'function calcHotel(idx) {\n' +
  '  var nd = parseFloat(document.getElementById("hND_" + idx).value) || 0;\n' +
  '  var vd = parseFloat(document.getElementById("hVD_" + idx).value) || 0;\n' +
  '  document.getElementById("hTotal_" + idx).textContent = "Total Hotel " + idx + ": " + fmtMoeda(nd * vd);\n' +
  '  calcHospedagemTotal();\n' +
  '}\n' +
  '\n' +
  'function calcHospedagemTotal() {\n' +
  '  var total = 0;\n' +
  '  var blocos = document.querySelectorAll("[id^=hotelBlock_]");\n' +
  '  blocos.forEach(function(b) {\n' +
  '    var idx = b.id.replace("hotelBlock_","");\n' +
  '    var nd = parseFloat(document.getElementById("hND_" + idx)?.value) || 0;\n' +
  '    var vd = parseFloat(document.getElementById("hVD_" + idx)?.value) || 0;\n' +
  '    total += nd * vd;\n' +
  '  });\n' +
  '  document.getElementById("totalHospGeral").textContent = "Total Geral Hospedagem: " + fmtMoeda(total);\n' +
  '  calcTotal();\n' +
  '}\n' +
  '\n' +
  '// Inicializa com 1 hotel\n' +
  'addHotel();\n' +
  '\n' +
  '// ── DESTINOS DINÂMICOS ───────────────────────\n' +
  'var destCount = 0;\n' +
  'function addDestino() {\n' +
  '  destCount++;\n' +
  '  var idx = destCount;\n' +
  '  var cont = document.getElementById("destinosContainer");\n' +
  '  var row = document.createElement("div");\n' +
  '  row.className = "item-row";\n' +
  '  row.id = "destinoRow_" + idx;\n' +
  '  row.innerHTML = \'<input type="text" id="destinoExtra_\' + idx + \'" placeholder="Destino \' + (idx + 1) + \'"/>\' +\n' +
  '    \'<button class="btn-rem" onclick="remDestino(\' + idx + \')">✕</button>\';\n' +
  '  cont.appendChild(row);\n' +
  '}\n' +
  'function remDestino(idx) {\n' +
  '  var el = document.getElementById("destinoRow_" + idx);\n' +
  '  if (el) el.remove();\n' +
  '}\n' +
  '\n' +
  '// ── MÁSCARAS ─────────────────────────────────\n' +
  'function mascaraCPF(el) {\n' +
  '  var v = el.value.replace(/\\D/g,"").substring(0,11);\n' +
  '  if(v.length>9) v=v.replace(/(\\d{3})(\\d{3})(\\d{3})(\\d)/,"$1.$2.$3-$4");\n' +
  '  else if(v.length>6) v=v.replace(/(\\d{3})(\\d{3})(\\d)/,"$1.$2.$3");\n' +
  '  else if(v.length>3) v=v.replace(/(\\d{3})(\\d)/,"$1.$2");\n' +
  '  el.value=v;\n' +
  '}\n' +
  'function mascaraTel(el) {\n' +
  '  var v = el.value.replace(/\\D/g,"").substring(0,11);\n' +
  '  if(v.length>10) v=v.replace(/(\\d{2})(\\d{5})(\\d{4})/,"($1) $2-$3");\n' +
  '  else if(v.length>6) v=v.replace(/(\\d{2})(\\d{4})(\\d)/,"($1) $2-$3");\n' +
  '  else if(v.length>2) v=v.replace(/(\\d{2})(\\d)/,"($1) $2");\n' +
  '  el.value=v;\n' +
  '}\n' +
  '\n' +
  '// ── ESPELHAR AGÊNCIA ─────────────────────────\n' +
  'var devEditado = false;\n' +
  'function espelharAgencia() {\n' +
  '  if (!devEditado) document.getElementById("agenciaDevolucao").value = document.getElementById("agenciaRetirada").value;\n' +
  '}\n' +
  'document.getElementById("agenciaDevolucao").addEventListener("input", function(){ devEditado = true; });\n' +
  '\n' +
  '// ── TOGGLES ──────────────────────────────────\n' +
  'function toggleAereo() {\n' +
  '  document.getElementById("aereoSection").style.display = document.getElementById("chkAereo").checked ? "block" : "none";\n' +
  '  calcTotal();\n' +
  '}\n' +
  '\n' +
  '// ── CÁLCULOS ─────────────────────────────────\n' +
  'function gV(id) { var el=document.getElementById(id); return el ? (parseFloat(el.value)||0) : 0; }\n' +
  'function fmtMoeda(n) { return "R$ " + n.toFixed(2).replace(".",",").replace(/\\B(?=(\\d{3})+(?!\\d))/g,"."); }\n' +
  '\n' +
  'function calcVeiculo() {\n' +
  '  document.getElementById("totalVeiculo").textContent = "Total Locação de Veículos: " + fmtMoeda(gV("qtdDiariasVeiculo") * gV("valorDiariaVeiculo"));\n' +
  '  calcTotal();\n' +
  '}\n' +
  'function calcAlimentacao() {\n' +
  '  document.getElementById("totalAlimentacao").textContent = "Total Alimentação: " + fmtMoeda(gV("diariasAlimentacao") * gV("valorDiariaAlimentacao"));\n' +
  '  calcTotal();\n' +
  '}\n' +
  'function calcPassagem() {\n' +
  '  document.getElementById("totalPassagem").textContent = "Total Passagens (Ida + Volta): " + fmtMoeda(gV("valorPassagemIda") + gV("valorPassagemVolta"));\n' +
  '  calcTotal();\n' +
  '}\n' +
  'function calcTotal() {\n' +
  '  var tH = 0;\n' +
  '  document.querySelectorAll("[id^=hotelBlock_]").forEach(function(b) {\n' +
  '    var i = b.id.replace("hotelBlock_","");\n' +
  '    tH += (parseFloat(document.getElementById("hND_"+i)?.value)||0) * (parseFloat(document.getElementById("hVD_"+i)?.value)||0);\n' +
  '  });\n' +
  '  var tV = gV("qtdDiariasVeiculo") * gV("valorDiariaVeiculo");\n' +
  '  var tA = gV("diariasAlimentacao") * gV("valorDiariaAlimentacao");\n' +
  '  var tP = document.getElementById("chkAereo").checked ? (gV("valorPassagemIda") + gV("valorPassagemVolta")) : 0;\n' +
  '  var total = tH + tV + tA + gV("aplicativosTransporte") + gV("combustivel") + gV("pedagio") + tP;\n' +
  '  document.getElementById("totalGeralPreview").textContent = fmtMoeda(total);\n' +
  '}\n' +
  '\n' +
  '// ── COLETA DADOS ─────────────────────────────\n' +
  'function coletarDados() {\n' +
  '  var destinosAdicionais = [];\n' +
  '  document.querySelectorAll("[id^=destinoExtra_]").forEach(function(el) { if(el.value) destinosAdicionais.push(el.value); });\n' +
  '\n' +
  '  var hoteisData = [];\n' +
  '  document.querySelectorAll("[id^=hotelBlock_]").forEach(function(b) {\n' +
  '    var i = b.id.replace("hotelBlock_","");\n' +
  '    hoteisData.push({\n' +
  '      nome: (document.getElementById("hNome_"+i)||{}).value || "",\n' +
  '      endereco: (document.getElementById("hEnd_"+i)||{}).value || "",\n' +
  '      telefone: (document.getElementById("hTel_"+i)||{}).value || "",\n' +
  '      checkIn: (document.getElementById("hCI_"+i)||{}).value || "",\n' +
  '      checkOut: (document.getElementById("hCO_"+i)||{}).value || "",\n' +
  '      nDiarias: (document.getElementById("hND_"+i)||{}).value || "",\n' +
  '      valorDiaria: (document.getElementById("hVD_"+i)||{}).value || ""\n' +
  '    });\n' +
  '  });\n' +
  '\n' +
  '  return {\n' +
  '    rota: document.getElementById("rota").value,\n' +
  '    revisao: document.getElementById("revisao").value,\n' +
  '    solicitante: document.getElementById("solicitante").value,\n' +
  '    colaborador: document.getElementById("colaborador").value,\n' +
  '    cpf: document.getElementById("cpf").value,\n' +
  '    cnh: document.getElementById("cnh").value,\n' +
  '    email: document.getElementById("email").value,\n' +
  '    dataNascimento: document.getElementById("dataNascimento").value,\n' +
  '    telefone: document.getElementById("telefone").value,\n' +
  '    setor: document.getElementById("setor").value,\n' +
  '    origem: document.getElementById("origem").value,\n' +
  '    destino: document.getElementById("destino").value,\n' +
  '    destinosAdicionais: destinosAdicionais,\n' +
  '    finalidade: document.getElementById("finalidade").value,\n' +
  '    local: document.getElementById("local").value,\n' +
  '    hoteis: hoteisData,\n' +
  '    agenciaRetirada: document.getElementById("agenciaRetirada").value,\n' +
  '    dataRetirada: document.getElementById("dataRetirada").value,\n' +
  '    horarioRetirada: document.getElementById("horarioRetirada").value,\n' +
  '    agenciaDevolucao: document.getElementById("agenciaDevolucao").value,\n' +
  '    dataDevolucao: document.getElementById("dataDevolucao").value,\n' +
  '    horarioDevolucao: document.getElementById("horarioDevolucao").value,\n' +
  '    qtdDiariasVeiculo: document.getElementById("qtdDiariasVeiculo").value,\n' +
  '    valorDiariaVeiculo: document.getElementById("valorDiariaVeiculo").value,\n' +
  '    diariasAlimentacao: document.getElementById("diariasAlimentacao").value,\n' +
  '    valorDiariaAlimentacao: document.getElementById("valorDiariaAlimentacao").value,\n' +
  '    aplicativosTransporte: document.getElementById("aplicativosTransporte").value,\n' +
  '    combustivel: document.getElementById("combustivel").value,\n' +
  '    pedagio: document.getElementById("pedagio").value,\n' +
  '    transporteAereo: document.getElementById("chkAereo").checked,\n' +
  '    companhiaAerea: document.getElementById("companhiaAerea").value,\n' +
  '    origemAereo: document.getElementById("origemAereo").value,\n' +
  '    destinoAereo: document.getElementById("destinoAereo").value,\n' +
  '    despacharMala: document.getElementById("despacharMala").value,\n' +
  '    dataEmbarque: document.getElementById("dataEmbarque").value,\n' +
  '    horarioSaida: document.getElementById("horarioSaida").value,\n' +
  '    horarioChegadaIda: document.getElementById("horarioChegadaIda").value,\n' +
  '    dataRetorno: document.getElementById("dataRetorno").value,\n' +
  '    horarioRetorno: document.getElementById("horarioRetorno").value,\n' +
  '    horarioChegadaVolta: document.getElementById("horarioChegadaVolta").value,\n' +
  '    valorPassagemIda: document.getElementById("valorPassagemIda").value,\n' +
  '    valorPassagemVolta: document.getElementById("valorPassagemVolta").value\n' +
  '  };\n' +
  '}\n' +
  '\n' +
  '// ── MODAL CONFERÊNCIA ────────────────────────\n' +
  'var dadosGlobais = null;\n' +
  '\n' +
  'function abrirConferencia() {\n' +
  '  dadosGlobais = coletarDados();\n' +
  '  var d = dadosGlobais;\n' +
  '  var f = function(v){ return v||"—"; };\n' +
  '  var m = function(v){ var n=parseFloat(v); return isNaN(n)?"R$ 0,00":"R$ "+n.toFixed(2).replace(".",",").replace(/\\B(?=(\\d{3})+(?!\\d))/g,"."); };\n' +
  '\n' +
  '  var tH = 0;\n' +
  '  var hoteisHTML = "";\n' +
  '  (d.hoteis||[]).forEach(function(h,i){\n' +
  '    var t = (parseFloat(h.nDiarias)||0)*(parseFloat(h.valorDiaria)||0);\n' +
  '    tH += t;\n' +
  '    hoteisHTML += \'<div class="modal-item"><label>Hotel \'+(i+1)+"</label><span>"+f(h.nome)+"</span></div>" +\n' +
  '      \'<div class="modal-item"><label>Total Hotel \'+(i+1)+"</label><span>"+m(t)+"</span></div>";\n' +
  '  });\n' +
  '  var tV = (parseFloat(d.qtdDiariasVeiculo)||0)*(parseFloat(d.valorDiariaVeiculo)||0);\n' +
  '  var tA = (parseFloat(d.diariasAlimentacao)||0)*(parseFloat(d.valorDiariaAlimentacao)||0);\n' +
  '  var tP = d.transporteAereo ? ((parseFloat(d.valorPassagemIda)||0)+(parseFloat(d.valorPassagemVolta)||0)) : 0;\n' +
  '  var total = tH+tV+tA+(parseFloat(d.aplicativosTransporte)||0)+(parseFloat(d.combustivel)||0)+(parseFloat(d.pedagio)||0)+tP;\n' +
  '\n' +
  '  var html = \'<div class="modal-secao"><div class="modal-secao-titulo">📋 Identificação</div>\' +\n' +
  '    \'<div class="modal-grid">\' +\n' +
  '    \'<div class="modal-item"><label>Rota</label><span>\'+f(d.rota)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Revisão</label><span>\'+f(d.revisao)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Solicitante</label><span>\'+f(d.solicitante)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Colaborador</label><span>\'+f(d.colaborador)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Origem</label><span>\'+f(d.origem)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Destino</label><span>\'+f(d.destino)+\'</span></div>\' +\n' +
  '    \'</div></div>\' +\n' +
  '    \'<div class="modal-secao"><div class="modal-secao-titulo">🏨 Hospedagem</div>\' +\n' +
  '    \'<div class="modal-grid">\' + hoteisHTML + \'</div>\' +\n' +
  '    \'<div style="font-weight:700;color:#0D47A1;margin-top:6px;font-size:10pt;">Total Hospedagem: \'+m(tH)+\'</div></div>\' +\n' +
  '    \'<div class="modal-secao"><div class="modal-secao-titulo">🚗 Veículos & 💰 Outros Gastos</div>\' +\n' +
  '    \'<div class="modal-grid">\' +\n' +
  '    \'<div class="modal-item"><label>Total Veículos</label><span>\'+m(tV)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Total Alimentação</label><span>\'+m(tA)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Aplicativos</label><span>\'+m(d.aplicativosTransporte)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Combustível</label><span>\'+m(d.combustivel)+\'</span></div>\' +\n' +
  '    \'<div class="modal-item"><label>Pedágio</label><span>\'+m(d.pedagio)+\'</span></div>\' +\n' +
  '    (d.transporteAereo ? \'<div class="modal-item"><label>Total Passagens</label><span>\'+m(tP)+\'</span></div>\' : "") +\n' +
  '    \'</div></div>\' +\n' +
  '    \'<div class="modal-total"><span class="modal-total-label">💼 Valor Total da Viagem</span>\' +\n' +
  '    \'<span class="modal-total-val">\'+m(total)+\'</span></div>\';\n' +
  '\n' +
  '  document.getElementById("modalConteudo").innerHTML = html;\n' +
  '  document.getElementById("loadingSection").style.display = "none";\n' +
  '  document.getElementById("sucessoSection").style.display = "none";\n' +
  '  document.getElementById("erroMsg").style.display = "none";\n' +
  '  document.getElementById("modalBotoes").style.display = "flex";\n' +
  '  document.getElementById("modalBotoes").innerHTML =\n' +
  '    \'<button class="btn-editar" onclick="fecharConferencia()">✏️ Voltar e Editar</button>\' +\n' +
  '    \'<button class="btn-confirmar" onclick="confirmarSalvar()">✅ Confirmar e Gerar PDF</button>\';\n' +
  '  document.getElementById("overlayConferencia").classList.add("ativo");\n' +
  '}\n' +
  '\n' +
  'function fecharConferencia() {\n' +
  '  document.getElementById("overlayConferencia").classList.remove("ativo");\n' +
  '}\n' +
  '\n' +
  'function confirmarSalvar() {\n' +
  '  document.getElementById("modalBotoes").style.display = "none";\n' +
  '  document.getElementById("loadingSection").style.display = "block";\n' +
  '  document.getElementById("erroMsg").style.display = "none";\n' +
  '  google.script.run\n' +
  '    .withSuccessHandler(function(res) {\n' +
  '      document.getElementById("loadingSection").style.display = "none";\n' +
  '      if (res.sucesso) {\n' +
  '        document.getElementById("linkPDF").href = res.url;\n' +
  '        document.getElementById("linkPDF").textContent = "📄 Abrir: " + res.nome;\n' +
  '        document.getElementById("sucessoSection").style.display = "block";\n' +
  '        document.getElementById("modalBotoes").style.display = "flex";\n' +
  '        document.getElementById("modalBotoes").innerHTML = \'<button class="btn-salvar" onclick="google.script.host.close()">✅ Concluído — Fechar</button>\';\n' +
  '      } else {\n' +
  '        var e = document.getElementById("erroMsg");\n' +
  '        e.textContent = "❌ Erro: " + res.erro;\n' +
  '        e.style.display = "block";\n' +
  '        document.getElementById("modalBotoes").style.display = "flex";\n' +
  '        document.getElementById("modalBotoes").innerHTML =\n' +
  '          \'<button class="btn-editar" onclick="fecharConferencia()">✏️ Voltar e Editar</button>\' +\n' +
  '          \'<button class="btn-confirmar" onclick="confirmarSalvar()">🔁 Tentar Novamente</button>\';\n' +
  '      }\n' +
  '    })\n' +
  '    .withFailureHandler(function(err) {\n' +
  '      document.getElementById("loadingSection").style.display = "none";\n' +
  '      var e = document.getElementById("erroMsg");\n' +
  '      e.textContent = "❌ Falha: " + err.message;\n' +
  '      e.style.display = "block";\n' +
  '      document.getElementById("modalBotoes").style.display = "flex";\n' +
  '      document.getElementById("modalBotoes").innerHTML =\n' +
  '        \'<button class="btn-editar" onclick="fecharConferencia()">✏️ Voltar e Editar</button>\' +\n' +
  '        \'<button class="btn-confirmar" onclick="confirmarSalvar()">🔁 Tentar Novamente</button>\';\n' +
  '    })\n' +
  '    .processarFormulario(dadosGlobais);\n' +
  '}\n' +
  '</script>\n</body>\n</html>';
}