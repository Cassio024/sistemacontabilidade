/**
 * Integra Tax - Versão Final Full Data com PDF Customizado
 * Desenvolvedor: Jairo de Cassio Teixeira Filho
 */

const CONFIG = {
  ID_PLANILHA: '1gH3l-lxc2DNQBz16HTxsHkzkZyZtp6KJcoWXtK1v5iE',
  ABA_HISTORICO: 'Historico',
  ABA_CONFIG: 'Configuracoes',
  ID_PASTA_PROSPECTORES: '1I_umPQnQAeW8DMm1e8LWrJaogUr6zuxi'
};

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Integra Tax - Auditoria Completa')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// --- GESTÃO DE PROSPECTORES ---
function listarProspectores() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.ID_PLANILHA);
    let sheet = ss.getSheetByName(CONFIG.ABA_CONFIG);
    if (!sheet || sheet.getLastRow() === 0) return [];
    return sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues().flat().filter(n => n !== "");
  } catch (e) { return []; }
}

function cadastrarNovoProspector(nome) {
  const ss = SpreadsheetApp.openById(CONFIG.ID_PLANILHA);
  let sheet = ss.getSheetByName(CONFIG.ABA_CONFIG) || ss.insertSheet(CONFIG.ABA_CONFIG);
  const lista = listarProspectores().map(n => n.toLowerCase().trim());
  if (lista.includes(nome.toLowerCase().trim())) throw new Error("Nome já cadastrado!");
  sheet.appendRow([nome.trim()]);
  return listarProspectores();
}

function removerProspector(nome) {
  const ss = SpreadsheetApp.openById(CONFIG.ID_PLANILHA);
  const sheet = ss.getSheetByName(CONFIG.ABA_CONFIG);
  if (!sheet) return [];
  const dados = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 0; i < dados.length; i++) {
    if (dados[i][0] === nome) { sheet.deleteRow(i + 1); break; }
  }
  return listarProspectores();
}

// --- PROCESSAMENTO ---
function obterLinkPasta(nome) {
  try {
    const pastaMestre = DriveApp.getFolderById(CONFIG.ID_PASTA_PROSPECTORES);
    const pastas = pastaMestre.getFoldersByName(nome);
    let pasta = pastas.hasNext() ? pastas.next() : pastaMestre.createFolder(nome);
    return pasta.getUrl();
  } catch (e) { return "#"; }
}

function processarArquivoCSV(conteudoCSV, prospector) {
  const linhas = Utilities.parseCsv(conteudoCSV.replace(/"/g, ''), ';');
  const dados = [];
  for (let i = 0; i < linhas.length; i++) {
    if (linhas[i][0] && linhas[i][0].includes('/')) {
      dados.push({ cnpj: linhas[i][0].replace(/\D/g, ''), valor: linhas[i][3] || "R$ 0,00" });
    }
  }
  return executarProcessamento(dados, prospector);
}

function processarListaManual(lista, prospector) {
  const dados = lista.map(c => ({ cnpj: c.replace(/\D/g, ''), valor: "R$ 0,00" }));
  return executarProcessamento(dados, prospector);
}

function executarProcessamento(objetosCnpj, prospector) {
  const urlPasta = obterLinkPasta(prospector);
  const ss = SpreadsheetApp.openById(CONFIG.ID_PLANILHA);
  const sheet = ss.getSheetByName(CONFIG.ABA_HISTORICO) || ss.insertSheet(CONFIG.ABA_HISTORICO);
  const resultados = [];

  objetosCnpj.forEach(obj => {
    try {
      const info = buscarDadosEmpresa(obj.cnpj);
      if (info && (info.telefoneValido || info.emailValido)) {
        info.divida = obj.valor;
        info.prospector = prospector;
        info.urlPasta = urlPasta;
        resultados.push(info);
        sheet.appendRow([new Date(), info.cnpj, info.razao, info.situacao, info.capital, info.endereco, info.telefone, info.email, info.status, info.divida, info.prospector, info.urlPasta]);
      }
    } catch (e) {}
  });
  return { resultados: resultados, urlPlanilha: ss.getUrl() };
}

function buscarDadosEmpresa(cnpj) {
  const res = UrlFetchApp.fetch(`https://brasilapi.com.br/api/cnpj/v1/${cnpj}`, {muteHttpExceptions: true});
  if (res.getResponseCode() !== 200) return null;
  const data = JSON.parse(res.getContentText());
  const resC = UrlFetchApp.fetch(`https://brasilapi.com.br/api/cvm/v1/${cnpj}`, {muteHttpExceptions: true});
  
  return {
    cnpj: cnpj,
    razao: data.razao_social || "N/A",
    situacao: data.descricao_situacao_cadastral || "N/A",
    capital: Number(data.capital_social || 0).toLocaleString('pt-BR', {style: 'currency', currency: 'BRL'}),
    telefone: data.ddd_telefone_1 || "N/A",
    email: (data.email || "N/A").toLowerCase(),
    telefoneValido: !!data.ddd_telefone_1,
    emailValido: !!data.email,
    endereco: `${data.logradouro || ''}, ${data.numero || ''} - ${data.municipio || ''}/${data.uf || ''}`,
    socios: data.qsa ? data.qsa.map(s => s.nome_socio).join(' | ') : "N/A",
    status: resC.getResponseCode() !== 200 ? "Possível Débito" : "Regular"
  };
}