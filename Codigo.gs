/**
 * ============================================================================
 * DASHBOARD INTERATIVO — QUALIDADE DA ÁGUA DOS SACs (REDE MUNICIPAL DE PALMAS/TO)
 * Secretaria Municipal da Educação de Palmas (SEMED)
 * Base legal: Anexo XX da PRC GM/MS nº 5/2017 (alt. Portaria GM/MS nº 888/2021)
 * ============================================================================
 */

const CONFIG_SAC = {
  /**
   * ID da planilha vinculada ("Controle de Qualidade SACs.xlsx" convertida para Planilha Google
   * ou o ID da própria Planilha Google onde este script está vinculado).
   */
  SPREADSHEET_ID: '1YjvXnfAauWdV-icBF9WKfA4se3PS4sJf',
  CACHE_KEY: 'SAC_PALMAS_DASHBOARD_V1',
  CACHE_TTL_SECONDS: 300,
  TIMEZONE: 'America/Sao_Paulo',

  MESES: [
    'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
    'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
  ],
  MESES_CURTOS: ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'],

  METAS_POR_POCO: {
    SEMANAL_ANO: 48,
    SEMANAL_MES: 4,
    MENSAL_ANO_BLOCOS: 24, // 12 captação + 12 saída do tratamento
    SEMESTRAL_ANO: 2       // 1º e 2º semestres
  },

  UNIDADES_PADRAO: [
    {
      sigla: 'AT',
      nome: 'ETI Aprígio Thomaz de Matos',
      sisagua: 'C172100000085',
      populacao: 339,
      pocosTotal: 1,
      poco2Ativo: false,
      pontosTexto: 'Poço 1',
      abaSemanal: 'Semanal AT',
      abaMensal: 'Mensal AT'
    },
    {
      sigla: 'JB',
      nome: 'ETI João Beltrão',
      sisagua: 'C172100000083',
      populacao: 245,
      pocosTotal: 1,
      poco2Ativo: false,
      pontosTexto: 'Poço 1',
      abaSemanal: 'Semanal JB',
      abaMensal: 'Mensal JB'
    },
    {
      sigla: 'MF',
      nome: 'ETI Marcos Freire',
      sisagua: 'C172100000084',
      populacao: 290,
      pocosTotal: 1,
      poco2Ativo: false,
      pontosTexto: 'Poço 1',
      abaSemanal: 'Semanal MF',
      abaMensal: 'Mensal MF'
    },
    {
      sigla: 'FB',
      nome: 'ETI Professor Fidêncio Bogo',
      sisagua: 'C172100000076',
      populacao: 433,
      pocosTotal: 2,
      poco2Ativo: true,
      pontosTexto: 'Poço 1; Poço 2 (piscina)',
      abaSemanal: 'Semanal FB',
      abaMensal: 'Mensal FB'
    },
    {
      sigla: 'SR',
      nome: 'ETI Professora Sueli Pereira Reche',
      sisagua: 'C172100000077',
      populacao: 240,
      pocosTotal: 2,
      poco2Ativo: false,
      pontosTexto: 'Poço 1; Poço 2 (desativado)',
      abaSemanal: 'Semanal SR',
      abaMensal: 'Mensal SR'
    },
    {
      sigla: 'ML',
      nome: 'ETI Professora Margarida Lemos Gonçalves',
      sisagua: 'C172100000082',
      populacao: 1156,
      pocosTotal: 1,
      poco2Ativo: false,
      pontosTexto: 'Poço 1',
      abaSemanal: 'Semanal ML',
      abaMensal: 'Mensal ML'
    }
  ]
};

/**
 * Cria menu personalizado quando o script está vinculado à planilha.
 */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('💧 Dashboard SAC Palmas')
      .addItem('📊 Abrir Dashboard Interativo', 'abrirDashboardModal')
      .addItem('🔄 Limpar Cache do Dashboard', 'limparCacheDashboard')
      .addToUi();
  } catch (e) {
    // Execução fora do contexto de UI da planilha
  }
}

/**
 * Abre o dashboard como janela modal dentro do Google Sheets.
 */
function abrirDashboardModal() {
  const html = renderizarTemplateDashboard_()
    .setWidth(1340)
    .setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, '💧 Controle de Qualidade da Água — SACs Palmas/TO');
}

/**
 * Ponto de entrada do Web App (Implantar > Nova implantação > App da Web).
 */
function doGet() {
  return renderizarTemplateDashboard_()
    .setTitle('Qualidade da Água — SACs Palmas/TO (SEMED)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Mantida para compatibilidade caso o HTML use parciais via <?!= include('...') ?>.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function renderizarTemplateDashboard_() {
  return HtmlService.createHtmlOutputFromFile('Dashboard');
}

/**
 * Limpa manualmente o cache do Web App.
 */
function limparCacheDashboard() {
  try {
    CacheService.getScriptCache().remove(CONFIG_SAC.CACHE_KEY);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) ss.toast('Cache limpo com sucesso. A próxima carga lerá os dados atuais.', 'Dashboard SAC');
  } catch (e) {}
}

/**
 * Resolve a planilha de origem:
 * 1) Se vinculado à planilha (container-bound), usa getActiveSpreadsheet().
 * 2) Caso contrário, abre pelo SPREADSHEET_ID (ou propriedade salva).
 */
function abrirPlanilhaBase_() {
  const ssAtiva = SpreadsheetApp.getActiveSpreadsheet();
  if (ssAtiva && ssAtiva.getSheetByName('Parâmetros VMP')) {
    return ssAtiva;
  }

  const props = PropertiesService.getScriptProperties();
  const idConfigurado = props.getProperty('SAC_SPREADSHEET_ID') || CONFIG_SAC.SPREADSHEET_ID;

  try {
    return SpreadsheetApp.openById(idConfigurado);
  } catch (err) {
    const msg = err && err.message ? err.message : String(err);
    let detalhe = '';
    try {
      const arquivo = DriveApp.getFileById(idConfigurado);
      const mime = arquivo.getMimeType();
      if (mime && mime !== MimeType.GOOGLE_SHEETS) {
        detalhe = ' O arquivo encontrado no Drive ("' + arquivo.getName() + '") está no formato "' + mime +
          '" (Excel .xlsx) e ainda não foi salvo como Planilha Google nativa. ' +
          'Abra o arquivo no Google Sheets e clique em "Arquivo > Salvar como Planilha Google", ' +
          'ou vincule este script diretamente via "Extensões > Apps Script" na planilha convertida.';
      }
    } catch (driveErr) {
      // Sem permissão ou arquivo inacessível
    }
    throw new Error('Não foi possível abrir a planilha base (ID: ' + idConfigurado + ').' + detalhe + ' Detalhe técnico: ' + msg);
  }
}

/**
 * API principal chamada pelo front-end via google.script.run.
 * @param {boolean} forcarRecarga Ignora cache quando true.
 */
function obterDadosDashboard(forcarRecarga) {
  const cache = CacheService.getScriptCache();
  if (!forcarRecarga) {
    const cached = cache.get(CONFIG_SAC.CACHE_KEY);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (e) {}
    }
  }

  const ss = abrirPlanilhaBase_();
  const meta = lerMetadadosLeiaMe_(ss);
  const vmp = lerParametrosVmp_(ss);
  const unidades = lerUnidades_(ss, meta);
  const semanal = lerAnalisesSemanais_(ss, unidades, vmp);
  const mensal = lerAnalisesMensais_(ss, unidades, vmp);
  const semestral = lerAnalisesSemestrais_(ss, unidades, vmp);

  const payload = {
    ok: true,
    planilhaNome: ss.getName(),
    planilhaUrl: ss.getUrl(),
    geradoEm: Utilities.formatDate(new Date(), CONFIG_SAC.TIMEZONE, 'dd/MM/yyyy HH:mm:ss'),
    meta: meta,
    vmp: vmp,
    unidades: unidades,
    semanal: semanal,
    mensal: mensal,
    semestral: semestral
  };

  try {
    const json = JSON.stringify(payload);
    if (json.length < 95000) {
      cache.put(CONFIG_SAC.CACHE_KEY, json, CONFIG_SAC.CACHE_TTL_SECONDS);
    }
  } catch (e) {
    // Payload grande pode exceder limite de 100 KB do CacheService; retorna normalmente sem cachear
  }

  return payload;
}
