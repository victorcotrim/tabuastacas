/**
 * Função principal que lida com todos os pedidos.
 * Determina a ação a ser executada com base no parâmetro 'action'.
 */
function doGet(e) {
  try {
    const action = e.parameter.action;

    if (action === 'getProductsList') {
      return getProductsList();
    }
    if (action === 'getOpenOrders') {
      return getOpenOrders();
    }
    if (action === 'markMultipleAsPaid') {
      const data = JSON.parse(e.parameter.data);
      return markMultipleOrdersAsPaid(data.orderIds);
    }
    if (action === 'recordSale') {
      const data = JSON.parse(e.parameter.data);
      return recordSale(data);
    }

    // Ação padrão: buscar um produto por código de barras.
    return lookupBarcode(e.parameter.barcode);

  } catch (error) {
    return createJsonResponse({ status: 'error', message: 'Erro no script: ' + error.toString() });
  }
}

/**
 * Busca os dados de um produto na planilha "Preços".
 */
function lookupBarcode(fullBarcode) {
  if (!fullBarcode || fullBarcode.length !== 13) {
    return createJsonResponse({ 'status': 'error', 'message': 'Código de barras inválido.' });
  }
  const productCodeString = fullBarcode.substring(1, 5);
  const productCodeNumber = parseInt(productCodeString, 10);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Preços");
  if (!sheet) {
    return createJsonResponse({ 'status': 'error', 'message': 'A planilha "Preços" não foi encontrada.' });
  }
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (Number(data[i][0]) === productCodeNumber) {
      return createJsonResponse({
        status: 'found',
        product: data[i][1],
        unidade: data[i][2],
        custo: data[i][7],
        value: data[i][9],
        category: data[i][11],
        pais: data[i][21]
      });
    }
  }
  return createJsonResponse({ 'status': 'not_found', 'message': 'Produto não cadastrado.' });
}

/**
 * Busca e retorna a lista de produtos da planilha "Preços".
 */
function getProductsList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Preços");
  if (!sheet) {
    return createJsonResponse({ 'status': 'error', 'message': 'A planilha "Preços" não foi encontrada.' });
  }
  const data = sheet.getDataRange().getValues();
  const products = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[0] && row[1]) {
      products.push({
        code: row[0],
        name: row[1],
        unidade: row[2],
        price: row[9],
        pais: row[21]
      });
    }
  }
  return createJsonResponse({ status: 'success', products: products });
}

/**
 * Busca e retorna todos os pedidos da planilha "Pedidos" onde a coluna E está vazia.
 */
function getOpenOrders() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pedidos");
  if (!sheet) {
    return createJsonResponse({ 'status': 'error', 'message': 'A planilha "Pedidos" não foi encontrada.' });
  }
  const data = sheet.getDataRange().getValues();
  const openOrders = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[4] === '') {
      openOrders.push({
        id: row[0], cliente: row[2], produto: row[3],
        valor: row[5], unidade: row[6], metrica: row[10]
      });
    }
  }
  return createJsonResponse({ status: 'success', orders: openOrders });
}

/**
 * Regista uma nova venda (com múltiplos itens) na planilha "Pedidos".
 */
function recordSale(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pedidos");
  if (!sheet) {
    return createJsonResponse({ status: 'error', 'message': 'A planilha "Pedidos" não foi encontrada.' });
  }
  const lastRow = sheet.getLastRow();
  let lastId = lastRow > 0 ? Number(sheet.getRange(lastRow, 1).getValue()) || 0 : 0;
  
  const now = new Date();
  const monthYear = `${('0' + (now.getMonth() + 1)).slice(-2)}/${now.getFullYear()}`;
  const newRows = [];

  data.items.forEach(item => {
    lastId++;
    const valorVenda = parseFloat(item.valor);
    const custoPorUnidade = parseFloat(item.custo);
    let custoTotal, metrica;
    if (item.unidade.toUpperCase() === 'KG') {
      metrica = parseFloat(item.peso);
      custoTotal = metrica * custoPorUnidade;
    } else {
      metrica = parseInt(item.quantidade);
      custoTotal = metrica * custoPorUnidade;
    }
    const lucro = valorVenda - custoTotal;
    newRows.push([
      lastId, monthYear, data.cliente, item.product, '', valorVenda, item.unidade,
      custoTotal, lucro, item.valor_produto, metrica, item.categoria, "APP"
    ]);
  });

  if (newRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
  }
  return createJsonResponse({ status: 'success', message: 'Venda registada com sucesso!' });
}

/**
 * Marca múltiplos pedidos como pagos na planilha "Pedidos".
 */
function markMultipleOrdersAsPaid(orderIds) {
  if (!orderIds || !Array.isArray(orderIds) || orderIds.length === 0) {
    return createJsonResponse({ status: 'error', message: 'Nenhum ID de pedido fornecido.' });
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pedidos");
  if (!sheet) {
    return createJsonResponse({ 'status': 'error', 'message': 'A planilha "Pedidos" não foi encontrada.' });
  }
  const dataRange = sheet.getDataRange();
  const values = dataRange.getValues();
  let updatedCount = 0;
  const idsToUpdate = new Set(orderIds.map(String));

  for (let i = 1; i < values.length; i++) {
    if (idsToUpdate.has(String(values[i][0]))) {
      values[i][4] = 'PG';
      updatedCount++;
    }
  }

  if (updatedCount > 0) {
    dataRange.setValues(values);
  } else {
    return createJsonResponse({ status: 'error', message: 'Nenhum pedido correspondente foi encontrado para atualizar.' });
  }
  
  SpreadsheetApp.flush();
  return createJsonResponse({ status: 'success', message: `${updatedCount} pedido(s) marcado(s) como pago(s).` });
}

/**
 * Função auxiliar para criar a resposta JSON.
 */
function createJsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// A função doPost já não é necessária e pode ser removida.
function doPost(e) {
    return createJsonResponse({ status: 'error', message: 'Método não suportado. Utilize GET.' });
}
