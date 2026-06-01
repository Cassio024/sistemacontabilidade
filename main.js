/**
 * Integra Tax - Tratamento de CSV Simplificado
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
    .setTitle('Integra Tax - Auditoria Inteligente')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// --- GESTÃO DE EQUIPE ---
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

// --- PROCESSAMENTO COM TRATAMENTO DE ERROS DE COLUNA ---
function obterLinkPasta(nome) {
  try {
    const pastaMestre = DriveApp.getFolderById(CONFIG.ID_PASTA_PROSPECTORES);
    const pastas = pastaMestre.getFoldersByName(nome);
    let pasta = pastas.hasNext() ? pastas.next() : pastaMestre.createFolder(nome);
    return pasta.getUrl();
  } catch (e) { return "#"; }
}

function processarArquivoCSV(conteudoCSV, prospector, cnpjsJaExistentes) {
  const linhas = Utilities.parseCsv(conteudoCSV.replace(/"/g, ''), ';');
  const dados = [];
  
  for (let i = 0; i < linhas.length; i++) {
    let cnpjLimpo = (linhas[i][0] || "").replace(/\D/g, '');
    
    if (cnpjLimpo.length === 14 && !cnpjsJaExistentes.includes(cnpjLimpo)) {
      let col1 = linhas[i][1] ? linhas[i][1].trim() : "";
      let col2 = linhas[i][2] ? linhas[i][2].trim() : "";
      let valorDebito = linhas[i][3] ? linhas[i][3].trim() : "R$ 0,00";
      
      // BLINDAGEM: Se o arquivo não tiver dados suficientes ou repetir o nome da empresa nas colunas 1 e 2
      let origemDebito = "Dívida Ativa União";
      let tipoDebito = "Fisconet / Regularize";

      // Se a coluna 1 e 2 não forem parecidas com o nome da empresa e não estiverem vazias, usa o dado do CSV
      if (col1 && col1.length < 40 && !col1.includes("LTDA") && !col1.includes("S/A")) {
        origemDebito = col1;
      }
      if (col2 && col2.length < 40 && !col2.includes("LTDA") && !col2.includes("S/A") && !col2.includes("Não Especificado")) {
        tipoDebito = col2;
      }
      
      dados.push({ 
        cnpj: cnpjLimpo, 
        valor: valorDebito,
        origem: origemDebito,
        tipo: tipoDebito
      });
    }
  }
  return Array.isArray(dados) && dados.length > 0 ? executarProcessamento(dados, prospector) : { resultados: [] };
}

function processarListaManual(lista, prospector, cnpjsJaExistentes) {
  const dados = lista
    .map(c => c.replace(/\D/g, ''))
    .filter(cnpj => cnpj.length === 14 && !cnpjsJaExistentes.includes(cnpj))
    .map(cnpj => ({ cnpj: cnpj, valor: "R$ 0,00", origem: "Consulta Manual", tipo: "Geral / Extraído" }));
    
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
        info.origemDivida = obj.origem;
        info.tipoDivida = obj.tipo;
        info.prospector = prospector;
        info.urlPasta = urlPasta;
        resultados.push(info);
        
        sheet.appendRow([
          new Date(), info.cnpj, info.razao, info.situacao, 
          info.capital, info.endereco, info.telefone, info.email, 
          info.status, info.divida, info.origemDivida, info.tipoDivida, info.prospector, info.urlPasta, info.cidade
        ]);
      }
    } catch (e) {}
  });
  return { resultados: resultados };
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
    cidade: data.municipio || "N/A",
    socios: data.qsa ? data.qsa.map(s => s.nome_socio).join(' | ') : "N/A",
    status: resC.getResponseCode() !== 200 ? "Possível Débito" : "Regular"
  };
}