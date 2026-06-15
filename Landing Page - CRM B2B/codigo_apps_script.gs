function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    // Parse manual dos parâmetros para evitar problemas de encoding
    const params = {};
    if (e.queryString) {
      e.queryString.split('&').forEach(pair => {
        const parts = pair.split('=');
        const key = decodeURIComponent(parts[0] || '');
        const val = decodeURIComponent((parts[1] || '').replace(/\+/g, ' '));
        params[key] = val;
      });
    }

    Logger.log('Parâmetros recebidos: ' + JSON.stringify(params));

    sheet.appendRow([
      params.nome            || '',
      params.sobrenome       || '',
      params.apelido         || '',
      params.estabelecimento || '',
      params.cargo           || '',
      params.telefone        || '',
      params.email           || '',
      params.nascimento      || '',
      params.vendedor        || '',
      params.aceite === 'Sim' ? 'Sim' : 'Não',
      new Date().toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' })
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    Logger.log('Erro: ' + error.toString());
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'erro', mensagem: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  return doGet(e);
}
