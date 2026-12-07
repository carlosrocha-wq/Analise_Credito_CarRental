/**
 * Sincronização People (Infobip) <-> planilha "Base_credito".
 *
 * Configuração necessária em Project Settings > Script Properties:
 *   INFOBIP_BASE_URL      ex: https://x1e4r4.api.infobip.com
 *   INFOBIP_API_KEY       chave da Infobip com escopo People Management (read+write)
 *
 * A busca de contatos pendentes usa o parâmetro "filter" da Infobip filtrando
 * pelas tags Analise_credito_Nexovia/Seteloc/BR22 (aplicadas pelo flow do
 * Moments no momento do envio para análise, e nunca removidas). Isso evita
 * paginar toda a base de contatos (~300k) a cada execução — só os poucos
 * contatos com essas tags são buscados. Dentro desse subconjunto, o atributo
 * Enviar_Analise_X (resetado para false após o processamento) decide se há
 * algo pendente a fazer; a tag em si não é mais usada após a busca.
 *
 * Trigger recomendado: time-driven, a cada 5 minutos, executando runSync().
 */

var SHEET_NAME = 'Base_credito';
var RETIRADAS_SHEET_NAME = 'Retiradas';
var USERS_SHEET_NAME = 'Usuarios';
var FORNECEDORES = ['Nexovia', 'Seteloc', 'BR22'];
var TAG_PENDENTE = { Nexovia: 'Analise_credito_Nexovia', Seteloc: 'Analise_credito_Seteloc', BR22: 'Analise_credito_BR22' };
var TAG_APROVADO = { Nexovia: 'credito_aprovado_nexovia', Seteloc: 'credito_aprovado_seteloc', BR22: 'credito_aprovado_br22' };
var PERFIS = { ADMIN: 'administrador', LOCADORA: 'locadora', CONSULTOR: 'consultor99' };

// Colunas da aba Retiradas (1-based)
var RETIRADA_COL = {
  DRIVER_ID: 1,
  NOME: 2,
  TELEFONE: 3,
  CPF: 4,
  LOCADORA: 5,
  DATA_RETIRADA: 6,
  CONFIRMADA_EM: 7,
  CONFIRMADO_POR: 8,
  SYNC: 9
};

// Colunas da aba Base_credito (1-based)
var COL = {
  DRIVER_ID: 1,
  NOME: 2,
  TELEFONE: 3,
  CPF: 4,
  NEXOVIA_DATA_ENVIO: 5,
  NEXOVIA_CREDITO: 6,
  NEXOVIA_DATA_ANALISE: 7,
  SETELOC_DATA_ENVIO: 8,
  SETELOC_CREDITO: 9,
  SETELOC_DATA_ANALISE: 10,
  BR22_DATA_ENVIO: 11,
  BR22_CREDITO: 12,
  BR22_DATA_ANALISE: 13,
  NEXOVIA_SYNC: 14,
  SETELOC_SYNC: 15,
  BR22_SYNC: 16,
  NEXOVIA_APROVADOR: 17,
  SETELOC_APROVADOR: 18,
  BR22_APROVADOR: 19
};

var LAST_COL = COL.BR22_APROVADOR;

var FORNECEDOR_COLS = {
  Nexovia: { dataEnvio: COL.NEXOVIA_DATA_ENVIO, credito: COL.NEXOVIA_CREDITO, dataAnalise: COL.NEXOVIA_DATA_ANALISE, sync: COL.NEXOVIA_SYNC, aprovador: COL.NEXOVIA_APROVADOR },
  Seteloc: { dataEnvio: COL.SETELOC_DATA_ENVIO, credito: COL.SETELOC_CREDITO, dataAnalise: COL.SETELOC_DATA_ANALISE, sync: COL.SETELOC_SYNC, aprovador: COL.SETELOC_APROVADOR },
  BR22: { dataEnvio: COL.BR22_DATA_ENVIO, credito: COL.BR22_CREDITO, dataAnalise: COL.BR22_DATA_ANALISE, sync: COL.BR22_SYNC, aprovador: COL.BR22_APROVADOR }
};

function runSync() {
  var props = PropertiesService.getScriptProperties();
  var baseUrl = props.getProperty('INFOBIP_BASE_URL');
  var apiKey = props.getProperty('INFOBIP_API_KEY');
  if (!baseUrl || !apiKey) {
    Logger.log('ERRO: configure INFOBIP_BASE_URL e INFOBIP_API_KEY em Script Properties.');
    return;
  }

  var sheet = getSheet();
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('Não foi possível obter lock; outra execução em andamento.');
    return;
  }
  try {
    var persons = fetchPendingPersons(baseUrl, apiKey);
    var driverIdToPerson = {};
    for (var i = 0; i < persons.length; i++) {
      var attrs = persons[i].customAttributes || {};
      var id = String(attrs.driver_id || '').trim();
      if (id) driverIdToPerson[id] = persons[i];
    }
    syncPeopleToSheet(sheet, baseUrl, apiKey, persons);
    syncSheetToPeople(sheet, baseUrl, apiKey, driverIdToPerson);

    var aprovadosComRetirada = fetchAprovadosComRetirada(baseUrl, apiKey);
    var driverIdToPersonRetirada = {};
    for (var j = 0; j < aprovadosComRetirada.length; j++) {
      var attrsR = aprovadosComRetirada[j].customAttributes || {};
      var idR = String(attrsR.driver_id || '').trim();
      if (idR) driverIdToPersonRetirada[idR] = aprovadosComRetirada[j];
    }
    syncRetiradas(baseUrl, apiKey, aprovadosComRetirada);
    syncRetiradasToPeople(baseUrl, apiKey, driverIdToPersonRetirada);
  } finally {
    lock.releaseLock();
  }
}

function getRetiradasSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RETIRADAS_SHEET_NAME);
  if (!sheet) throw new Error('Aba "' + RETIRADAS_SHEET_NAME + '" não encontrada.');
  return sheet;
}

function getSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Aba "' + SHEET_NAME + '" não encontrada.');
  return sheet;
}

// ---------- Infobip HTTP ----------

function infobipRequest(baseUrl, apiKey, method, path, body) {
  var options = {
    method: method,
    headers: { Authorization: 'App ' + apiKey, Accept: 'application/json' },
    muteHttpExceptions: true
  };
  if (body !== undefined) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(body);
  }
  var resp = UrlFetchApp.fetch(baseUrl + path, options);
  var code = resp.getResponseCode();
  var text = resp.getContentText();
  var json = null;
  try { json = text ? JSON.parse(text) : {}; } catch (e) { json = {}; }
  return { code: code, body: json };
}

/**
 * Busca só os contatos com análise pendente, filtrando por tag na própria
 * Infobip (evita paginar a base inteira, que tem ~300k contatos).
 */
function fetchPendingPersons(baseUrl, apiKey) {
  var filter = {
    '#or': [
      { '#contains': { tags: TAG_PENDENTE.Nexovia } },
      { '#contains': { tags: TAG_PENDENTE.Seteloc } },
      { '#contains': { tags: TAG_PENDENTE.BR22 } }
    ]
  };
  var all = [];
  var page = 1;
  while (true) {
    var query = '?limit=1000&page=' + page + '&filter=' + encodeURIComponent(JSON.stringify(filter));
    var res = infobipRequest(baseUrl, apiKey, 'GET', '/people/2/persons' + query);
    if (res.code !== 200) {
      Logger.log('ERRO leitura People filtrada (page ' + page + '): HTTP ' + res.code + ' ' + JSON.stringify(res.body));
      break;
    }
    var persons = res.body.persons || [];
    all = all.concat(persons);
    if (persons.length < 1000) break;
    page++;
  }
  return all;
}

/**
 * Busca contatos com credito aprovado, filtrando por tag na própria Infobip.
 * Motoristas aprovados nem sempre mantêm a tag Analise_credito_X (outro
 * processo parece trocá-la por credito_aprovado_X após a decisão), então
 * essa busca usa um filtro de tag separado da análise pendente.
 */
function fetchAprovadosComRetirada(baseUrl, apiKey) {
  var filter = {
    '#or': [
      { '#contains': { tags: TAG_APROVADO.Nexovia } },
      { '#contains': { tags: TAG_APROVADO.Seteloc } },
      { '#contains': { tags: TAG_APROVADO.BR22 } }
    ]
  };
  var all = [];
  var page = 1;
  while (true) {
    var query = '?limit=1000&page=' + page + '&filter=' + encodeURIComponent(JSON.stringify(filter));
    var res = infobipRequest(baseUrl, apiKey, 'GET', '/people/2/persons' + query);
    if (res.code !== 200) {
      Logger.log('ERRO leitura People aprovados (page ' + page + '): HTTP ' + res.code + ' ' + JSON.stringify(res.body));
      break;
    }
    var persons = res.body.persons || [];
    all = all.concat(persons);
    if (persons.length < 1000) break;
    page++;
  }
  return all;
}

function getPrimaryPhone(person) {
  var phones = (person.contactInformation && person.contactInformation.phone) || [];
  if (!phones.length) return '';
  for (var i = 0; i < phones.length; i++) {
    if (phones[i].isPrimary) return phones[i].number || '';
  }
  return phones[0].number || '';
}

function getFullName(person) {
  var first = person.firstName || '';
  var last = person.lastName || '';
  return (first + ' ' + last).trim();
}

function patchPersonById(baseUrl, apiKey, personId, customAttributes) {
  return infobipRequest(baseUrl, apiKey, 'PATCH',
    '/people/2/persons?identifier=' + encodeURIComponent(personId) + '&type=ID',
    { customAttributes: customAttributes });
}

/** A Infobip rejeita ISO 8601 com milissegundos; normaliza para "...T00:00:00Z". */
function normalizeIsoDate(value) {
  if (value instanceof Date) value = value.toISOString();
  return String(value || '').replace(/\.\d{1,3}Z$/, 'Z');
}

// ---------- Infobip -> Planilha ----------

function syncPeopleToSheet(sheet, baseUrl, apiKey, persons) {
  if (!persons.length) return;

  var lastRow = Math.max(sheet.getLastRow(), 1);
  var numRows = Math.max(lastRow - 1, 0);
  var idNomeTelCpf = numRows > 0 ? sheet.getRange(2, COL.DRIVER_ID, numRows, COL.CPF).getValues() : [];
  var driverIdToRow = {};
  var firstEmptyRow = lastRow + 1;
  for (var r = 0; r < idNomeTelCpf.length; r++) {
    var row = idNomeTelCpf[r];
    var driverIdVal = String(row[COL.DRIVER_ID - 1] || '').trim();
    var isRowEmpty = row.every(function (c) { return String(c || '').trim() === ''; });
    if (driverIdVal) {
      driverIdToRow[driverIdVal] = r + 2;
    } else if (isRowEmpty && firstEmptyRow > lastRow) {
      firstEmptyRow = r + 2;
    }
  }

  for (var i = 0; i < persons.length; i++) {
    var person = persons[i];
    var attrs = person.customAttributes || {};
    var driverId = String(attrs.driver_id || '').trim();
    if (!driverId) continue;

    var pendentes = [];
    for (var f = 0; f < FORNECEDORES.length; f++) {
      var nome = FORNECEDORES[f];
      if (attrs['Enviar_Analise_' + nome] === true) pendentes.push(nome);
    }
    if (!pendentes.length) continue;

    var targetRow = driverIdToRow[driverId];
    if (!targetRow) {
      targetRow = firstEmptyRow;
      driverIdToRow[driverId] = targetRow;
      firstEmptyRow++;
      sheet.getRange(targetRow, COL.DRIVER_ID).setValue(driverId);
    } else {
      // Trava de segurança: a linha já existe para este driver_id. Confere
      // que o Nome na planilha não pertence a outra pessoa antes de escrever.
      var nomeAtual = String(sheet.getRange(targetRow, COL.NOME).getValue() || '').trim();
      var nomeNovo = getFullName(person);
      if (nomeAtual && nomeNovo && nomeAtual !== nomeNovo) {
        Logger.log('ERRO: linha ' + targetRow + ' tem Nome "' + nomeAtual + '" mas driver_id=' + driverId +
          ' corresponde a "' + nomeNovo + '". Pulando para não sobrescrever dados de outra pessoa.');
        continue;
      }
    }

    sheet.getRange(targetRow, COL.NOME).setValue(getFullName(person));
    sheet.getRange(targetRow, COL.TELEFONE).setValue(getPrimaryPhone(person));
    sheet.getRange(targetRow, COL.CPF).setValue(attrs.cpf || '');

    var attrUpdates = {};
    for (var p = 0; p < pendentes.length; p++) {
      var fornecedor = pendentes[p];
      var cols = FORNECEDOR_COLS[fornecedor];
      var dataEnvio = attrs['credito_' + fornecedor + '_Data_Envio'] || '';
      sheet.getRange(targetRow, cols.dataEnvio).setValue(dataEnvio);
      attrUpdates['Enviar_Analise_' + fornecedor] = false;
    }

    var patch = patchPersonById(baseUrl, apiKey, person.id, attrUpdates);
    if (patch.code < 200 || patch.code >= 300) {
      Logger.log('ERRO ao resetar Enviar_Analise para driver_id=' + driverId + ': HTTP ' + patch.code + ' ' + JSON.stringify(patch.body));
    } else {
      Logger.log('driver_id=' + driverId + ' processado para: ' + pendentes.join(', '));
    }
  }
}

// ---------- Planilha -> Infobip ----------

function syncSheetToPeople(sheet, baseUrl, apiKey, driverIdToPerson) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var numRows = lastRow - 1;
  var data = sheet.getRange(2, 1, numRows, LAST_COL).getValues();

  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    var driverId = String(row[COL.DRIVER_ID - 1] || '').trim();
    if (!driverId) continue;

    var attrUpdates = {};
    var syncColsToUpdate = []; // [{col, value}]

    for (var f = 0; f < FORNECEDORES.length; f++) {
      var fornecedor = FORNECEDORES[f];
      var cols = FORNECEDOR_COLS[fornecedor];
      var credito = String(row[cols.credito - 1] || '').trim();
      var dataAnalise = row[cols.dataAnalise - 1];
      var aprovador = String(row[cols.aprovador - 1] || '').trim();
      var ultimoSincronizado = String(row[cols.sync - 1] || '').trim();

      if (credito && credito !== ultimoSincronizado) {
        attrUpdates['Credito_' + fornecedor] = credito;
        if (dataAnalise) attrUpdates['Credito_' + fornecedor + '_data_analise'] = normalizeIsoDate(dataAnalise);
        if (aprovador) attrUpdates['Credito_' + fornecedor + '_aprovador'] = aprovador;
        syncColsToUpdate.push({ col: cols.sync, value: credito });
      }
    }

    if (!syncColsToUpdate.length) continue;

    var person = driverIdToPerson[driverId];
    if (!person) {
      Logger.log('ERRO: driver_id=' + driverId + ' não encontrado na Infobip para sincronizar decisão.');
      continue;
    }

    var patch = patchPersonById(baseUrl, apiKey, person.id, attrUpdates);
    if (patch.code < 200 || patch.code >= 300) {
      Logger.log('ERRO ao gravar decisão para driver_id=' + driverId + ': HTTP ' + patch.code + ' ' + JSON.stringify(patch.body));
      continue;
    }

    var sheetRow = r + 2;
    for (var s = 0; s < syncColsToUpdate.length; s++) {
      sheet.getRange(sheetRow, syncColsToUpdate[s].col).setValue(syncColsToUpdate[s].value);
    }
    Logger.log('driver_id=' + driverId + ' decisão sincronizada para Infobip: ' + JSON.stringify(attrUpdates));
  }
}

// ---------- Infobip -> Retiradas ----------

/**
 * Popula a aba Retiradas com motoristas que têm Credito_X=Aprovado e
 * data_retirada_X preenchido na Infobip. Reaproveita o mesmo subconjunto
 * de "persons" já buscado por fetchPendingPersons (mesmas tags), já que
 * motoristas aprovados sempre passaram por esse fluxo de análise.
 */
function syncRetiradas(baseUrl, apiKey, persons) {
  var sheet = getRetiradasSheet();
  var lastRow = Math.max(sheet.getLastRow(), 1);
  var numRows = Math.max(lastRow - 1, 0);
  var existentes = numRows > 0 ? sheet.getRange(2, RETIRADA_COL.DRIVER_ID, numRows, RETIRADA_COL.LOCADORA).getValues() : [];
  var driverLocadoraToRow = {};
  var firstEmptyRow = lastRow + 1;
  for (var r = 0; r < existentes.length; r++) {
    var row = existentes[r];
    var driverIdVal = String(row[RETIRADA_COL.DRIVER_ID - 1] || '').trim();
    var locadoraVal = String(row[RETIRADA_COL.LOCADORA - 1] || '').trim();
    var isRowEmpty = row.every(function (c) { return String(c || '').trim() === ''; });
    if (driverIdVal && locadoraVal) {
      driverLocadoraToRow[driverIdVal + '|' + locadoraVal] = r + 2;
    } else if (isRowEmpty && firstEmptyRow > lastRow) {
      firstEmptyRow = r + 2;
    }
  }

  for (var i = 0; i < persons.length; i++) {
    var person = persons[i];
    var attrs = person.customAttributes || {};
    var driverId = String(attrs.driver_id || '').trim();
    if (!driverId) continue;

    for (var f = 0; f < FORNECEDORES.length; f++) {
      var fornecedor = FORNECEDORES[f];
      var credito = attrs['Credito_' + fornecedor];
      var dataRetirada = attrs['data_retirada_' + fornecedor];
      if (credito !== 'Aprovado' || !dataRetirada) continue;

      var key = driverId + '|' + fornecedor;
      var targetRow = driverLocadoraToRow[key];
      if (!targetRow) {
        targetRow = firstEmptyRow;
        driverLocadoraToRow[key] = targetRow;
        firstEmptyRow++;
      } else {
        var nomeAtual = String(sheet.getRange(targetRow, RETIRADA_COL.NOME).getValue() || '').trim();
        var nomeNovo = getFullName(person);
        if (nomeAtual && nomeNovo && nomeAtual !== nomeNovo) {
          Logger.log('ERRO: linha ' + targetRow + ' de Retiradas tem Nome "' + nomeAtual + '" mas driver_id=' + driverId +
            ' corresponde a "' + nomeNovo + '". Pulando.');
          continue;
        }
      }

      sheet.getRange(targetRow, RETIRADA_COL.DRIVER_ID, 1, 6).setValues([[
        driverId, getFullName(person), getPrimaryPhone(person), attrs.cpf || '', fornecedor, formatarDataHoraBr(dataRetirada)
      ]]);
    }
  }
}

/** Converte um timestamp ISO (ex: "2026-12-09T13:00:00Z") para "dd/mm/aaaa às HH:mm" no fuso de Brasília. */
function formatarDataHoraBr(valorIso) {
  var d = new Date(valorIso);
  if (isNaN(d.getTime())) return String(valorIso || '');
  return Utilities.formatDate(d, 'America/Sao_Paulo', "dd/MM/yyyy 'às' HH:mm");
}

/**
 * Repassa para a Infobip a confirmação de retirada feita no HTML
 * (Retirada_Confirmada_em_X), uma vez por linha, usando a coluna
 * Retirada_sync para não reenviar o mesmo PATCH a cada ciclo.
 */
function syncRetiradasToPeople(baseUrl, apiKey, driverIdToPerson) {
  var sheet = getRetiradasSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var numRows = lastRow - 1;
  var data = sheet.getRange(2, 1, numRows, RETIRADA_COL.SYNC).getValues();

  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    var driverId = String(row[RETIRADA_COL.DRIVER_ID - 1] || '').trim();
    var locadora = String(row[RETIRADA_COL.LOCADORA - 1] || '').trim();
    if (!driverId || !locadora) continue;

    var confirmadaEm = String(row[RETIRADA_COL.CONFIRMADA_EM - 1] || '').trim();
    var ultimoSincronizado = String(row[RETIRADA_COL.SYNC - 1] || '').trim();
    if (!confirmadaEm || confirmadaEm === ultimoSincronizado) continue;

    var person = driverIdToPerson[driverId];
    if (!person) {
      Logger.log('ERRO: driver_id=' + driverId + ' não encontrado na Infobip para sincronizar retirada.');
      continue;
    }

    var attrUpdates = {};
    attrUpdates['Retirada_Confirmada_em_' + locadora] = normalizeIsoDate(confirmadaEm);
    var patch = patchPersonById(baseUrl, apiKey, person.id, attrUpdates);
    if (patch.code < 200 || patch.code >= 300) {
      Logger.log('ERRO ao gravar retirada para driver_id=' + driverId + ': HTTP ' + patch.code + ' ' + JSON.stringify(patch.body));
      continue;
    }

    sheet.getRange(r + 2, RETIRADA_COL.SYNC).setValue(confirmadaEm);
    Logger.log('driver_id=' + driverId + ' retirada (' + locadora + ') sincronizada para Infobip.');
  }
}

// ---------- Setup helpers ----------

/** Rode manualmente uma vez para criar o trigger de 5 em 5 minutos. */
function installTrigger() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'runSync') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('runSync').timeBased().everyMinutes(5).create();
  Logger.log('Trigger de 5 minutos instalado para runSync().');
}

// ======================================================================
// Web App: serve o HTML (via HtmlService) e expõe funções de servidor
// chamadas pelo navegador via google.script.run (sem HTTP/fetch, sem
// CORS — HtmlService e a API google.script.run só funcionam juntos).
// ======================================================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Análise de Crédito — Locadoras')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Toda função chamada pelo google.script.run roda com a identidade do
 * usuário que abriu o Web App (Session.getActiveUser()), já autenticada
 * pelo próprio Google — não precisa validar token manualmente.
 */
function getUsuarioAtual_() {
  var email = String(Session.getActiveUser().getEmail() || '').toLowerCase().trim();
  if (!email) throw new Error('Não foi possível identificar seu email. Faça login com uma conta Google.');
  var usuario = findUsuarioByEmail(email);
  if (!usuario) throw new Error('Seu email (' + email + ') não está cadastrado. Peça acesso a um administrador.');
  return usuario;
}

/**
 * Diagnóstico temporário: chame pelo navegador (google.script.run) ou pelo
 * editor para confirmar se Session.getActiveUser() identifica o usuário
 * externo corretamente nesta implantação. Remover depois de validado.
 */
function apiDiagnosticoSessao() {
  var activeEmail = '';
  var effectiveEmail = '';
  try { activeEmail = Session.getActiveUser().getEmail(); } catch (e) { activeEmail = 'ERRO: ' + e.message; }
  try { effectiveEmail = Session.getEffectiveUser().getEmail(); } catch (e) { effectiveEmail = 'ERRO: ' + e.message; }
  return { activeUserEmail: activeEmail, effectiveUserEmail: effectiveEmail };
}

function apiListarAnalises() {
  var usuario = getUsuarioAtual_();
  return { usuario: publicUsuario(usuario), items: listarAnalises(usuario) };
}

function apiListarRetiradas() {
  var usuario = getUsuarioAtual_();
  return { usuario: publicUsuario(usuario), items: listarRetiradas(usuario) };
}

function apiConfirmarRetirada(req) {
  var usuario = getUsuarioAtual_();
  return confirmarRetirada(req, usuario);
}

function apiDefinirCredito(req) {
  var usuario = getUsuarioAtual_();
  return definirCredito(req, usuario);
}

function apiListarUsuarios() {
  var usuario = getUsuarioAtual_();
  return listarUsuariosAction(usuario);
}

function apiSalvarUsuario(req) {
  var usuario = getUsuarioAtual_();
  return salvarUsuarioAction(req, usuario);
}

function apiRemoverUsuario(req) {
  var usuario = getUsuarioAtual_();
  return removerUsuarioAction(req, usuario);
}

function apiListarGerencial(req) {
  var usuario = getUsuarioAtual_();
  return listarGerencial(req, usuario);
}

function publicUsuario(usuario) {
  return { email: usuario.email, perfil: usuario.perfil, locadora: usuario.locadora };
}

// ---------- Aba Usuarios ----------

var USERS_COL = { EMAIL: 1, PERFIL: 2, LOCADORA: 3 };

function getUsersSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(USERS_SHEET_NAME);
  if (!sheet) throw new Error('Aba "' + USERS_SHEET_NAME + '" não encontrada.');
  return sheet;
}

function listUsuarios() {
  var sheet = getUsersSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  var usuarios = [];
  for (var i = 0; i < data.length; i++) {
    var email = String(data[i][USERS_COL.EMAIL - 1] || '').trim();
    if (!email) continue;
    usuarios.push({
      rowNumber: i + 2,
      email: email.toLowerCase(),
      perfil: String(data[i][USERS_COL.PERFIL - 1] || '').trim(),
      locadora: String(data[i][USERS_COL.LOCADORA - 1] || '').trim()
    });
  }
  return usuarios;
}

function findUsuarioByEmail(email) {
  var usuarios = listUsuarios();
  for (var i = 0; i < usuarios.length; i++) {
    if (usuarios[i].email === email) return usuarios[i];
  }
  return null;
}

function isAdmin(usuario) {
  return usuario.perfil === PERFIS.ADMIN;
}

// ---------- Endpoints de leitura/escrita de análises ----------

/** Devolve as linhas da planilha visíveis para o perfil do usuário. */
function listarAnalises(usuario) {
  var sheet = getSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, LAST_COL).getValues();

  var fornecedoresVisiveis = fornecedoresVisiveisPara(usuario);
  var items = [];
  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    var driverId = String(row[COL.DRIVER_ID - 1] || '').trim();
    var nome = String(row[COL.NOME - 1] || '').trim();
    if (!driverId && !nome) continue;
    var rowNumber = r + 2;

    for (var f = 0; f < FORNECEDORES.length; f++) {
      var fornecedor = FORNECEDORES[f];
      if (fornecedoresVisiveis.indexOf(fornecedor) === -1) continue;
      var cols = FORNECEDOR_COLS[fornecedor];
      var dataEnvio = row[cols.dataEnvio - 1] || '';
      if (!dataEnvio) continue;
      items.push({
        rowNumber: rowNumber,
        driverId: driverId,
        nome: nome,
        telefone: row[COL.TELEFONE - 1] || '',
        cpf: row[COL.CPF - 1] || '',
        fornecedor: fornecedor,
        dataEnvio: dataEnvio,
        credito: row[cols.credito - 1] || '',
        dataAnalise: row[cols.dataAnalise - 1] || '',
        aprovador: row[cols.aprovador - 1] || ''
      });
    }
  }
  return items;
}

function fornecedoresVisiveisPara(usuario) {
  if (usuario.perfil === PERFIS.ADMIN || usuario.perfil === PERFIS.CONSULTOR) return FORNECEDORES;
  if (usuario.perfil === PERFIS.LOCADORA) return FORNECEDORES.indexOf(usuario.locadora) !== -1 ? [usuario.locadora] : [];
  return [];
}

/** Devolve as linhas da aba Retiradas visíveis para o perfil do usuário. */
function listarRetiradas(usuario) {
  var sheet = getRetiradasSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, RETIRADA_COL.CONFIRMADO_POR).getValues();

  var fornecedoresVisiveis = fornecedoresVisiveisPara(usuario);
  var items = [];
  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    var driverId = String(row[RETIRADA_COL.DRIVER_ID - 1] || '').trim();
    var locadora = String(row[RETIRADA_COL.LOCADORA - 1] || '').trim();
    if (!driverId || !locadora) continue;
    if (fornecedoresVisiveis.indexOf(locadora) === -1) continue;

    items.push({
      rowNumber: r + 2,
      driverId: driverId,
      nome: row[RETIRADA_COL.NOME - 1] || '',
      telefone: row[RETIRADA_COL.TELEFONE - 1] || '',
      cpf: row[RETIRADA_COL.CPF - 1] || '',
      locadora: locadora,
      dataRetirada: row[RETIRADA_COL.DATA_RETIRADA - 1] || '',
      confirmadaEm: row[RETIRADA_COL.CONFIRMADA_EM - 1] || '',
      confirmadoPor: row[RETIRADA_COL.CONFIRMADO_POR - 1] || ''
    });
  }
  return items;
}

/** Confirma a retirada de uma linha, só se o usuário puder decidir sobre aquela locadora. */
function confirmarRetirada(req, usuario) {
  var sheet = getRetiradasSheet();
  var rowNumber = parseInt(req.rowNumber, 10);
  if (!rowNumber || rowNumber < 2 || rowNumber > sheet.getLastRow()) {
    return { error: 'Linha inválida.' };
  }

  var locadora = String(sheet.getRange(rowNumber, RETIRADA_COL.LOCADORA).getValue() || '').trim();
  var visiveis = fornecedoresVisiveisPara(usuario);
  if (visiveis.indexOf(locadora) === -1) {
    return { error: 'Você não tem permissão para confirmar retiradas de ' + locadora + '.' };
  }

  var jaConfirmada = sheet.getRange(rowNumber, RETIRADA_COL.CONFIRMADA_EM).getValue();
  if (jaConfirmada) {
    return { error: 'Esta retirada já foi confirmada.' };
  }

  var confirmadaEmIso = normalizeIsoDate(new Date());
  sheet.getRange(rowNumber, RETIRADA_COL.CONFIRMADA_EM, 1, 2).setValues([[confirmadaEmIso, usuario.email]]);

  return { ok: true, confirmadaEm: confirmadaEmIso, confirmadoPor: usuario.email };
}

/** Aplica Aprovado/Reprovado numa linha, só se o usuário puder decidir sobre aquele fornecedor. */
function definirCredito(req, usuario) {
  if (usuario.perfil === PERFIS.CONSULTOR) {
    return { error: 'Perfil consultor99 tem acesso somente de leitura.' };
  }
  var fornecedor = req.fornecedor;
  if (FORNECEDORES.indexOf(fornecedor) === -1) return { error: 'Fornecedor inválido.' };

  var visiveis = fornecedoresVisiveisPara(usuario);
  if (visiveis.indexOf(fornecedor) === -1) {
    return { error: 'Você não tem permissão para decidir sobre ' + fornecedor + '.' };
  }
  if (['Aprovado', 'Reprovado'].indexOf(req.novoStatus) === -1) {
    return { error: 'Status inválido.' };
  }

  var sheet = getSheet();
  var cols = FORNECEDOR_COLS[fornecedor];
  var rowNumber = parseInt(req.rowNumber, 10);
  if (!rowNumber || rowNumber < 2 || rowNumber > sheet.getLastRow()) {
    return { error: 'Linha inválida.' };
  }
  // Confere que a linha de fato tem um envio para este fornecedor, para que
  // um usuário não consiga gravar decisão numa linha/fornecedor sem envio real.
  var dataEnvioAtual = sheet.getRange(rowNumber, cols.dataEnvio).getValue();
  if (!dataEnvioAtual) {
    return { error: 'Esta linha não tem envio registrado para ' + fornecedor + '.' };
  }

  var dataAnaliseIso = normalizeIsoDate(new Date());
  sheet.getRange(rowNumber, cols.credito, 1, 2).setValues([[req.novoStatus, dataAnaliseIso]]);
  sheet.getRange(rowNumber, cols.aprovador).setValue(usuario.email);

  return { ok: true, credito: req.novoStatus, dataAnalise: dataAnaliseIso, aprovador: usuario.email };
}

// ---------- Endpoints de gestão de usuários (só administrador) ----------

function listarUsuariosAction(usuario) {
  if (!isAdmin(usuario)) return { error: 'Somente administradores podem gerenciar usuários.' };
  return { usuarios: listUsuarios() };
}

function salvarUsuarioAction(req, usuario) {
  if (!isAdmin(usuario)) return { error: 'Somente administradores podem gerenciar usuários.' };
  var email = String(req.email || '').trim().toLowerCase();
  var perfil = String(req.perfil || '').trim();
  var locadora = String(req.locadora || '').trim();

  if (!email || email.indexOf('@') === -1) return { error: 'Email inválido.' };
  if ([PERFIS.ADMIN, PERFIS.LOCADORA, PERFIS.CONSULTOR].indexOf(perfil) === -1) return { error: 'Perfil inválido.' };
  if (perfil === PERFIS.LOCADORA && FORNECEDORES.indexOf(locadora) === -1) {
    return { error: 'Para perfil locadora, informe uma locadora válida: ' + FORNECEDORES.join(', ') + '.' };
  }
  if (perfil !== PERFIS.LOCADORA) locadora = '';

  var sheet = getUsersSheet();
  var usuarios = listUsuarios();
  var existente = null;
  for (var i = 0; i < usuarios.length; i++) {
    if (usuarios[i].email === email) { existente = usuarios[i]; break; }
  }

  if (existente) {
    sheet.getRange(existente.rowNumber, 1, 1, 3).setValues([[email, perfil, locadora]]);
  } else {
    sheet.appendRow([email, perfil, locadora]);
  }
  return { ok: true };
}

function removerUsuarioAction(req, usuario) {
  if (!isAdmin(usuario)) return { error: 'Somente administradores podem gerenciar usuários.' };
  var email = String(req.email || '').trim().toLowerCase();
  if (email === usuario.email) return { error: 'Você não pode remover o próprio acesso.' };

  var sheet = getUsersSheet();
  var usuarios = listUsuarios();
  for (var i = 0; i < usuarios.length; i++) {
    if (usuarios[i].email === email) {
      sheet.deleteRow(usuarios[i].rowNumber);
      return { ok: true };
    }
  }
  return { error: 'Usuário não encontrado.' };
}

// ---------- Aba gerencial: SLA e taxa de aprovação ----------

/**
 * Agrega decisões (Aprovado/Reprovado) dentro de [dataInicio, dataFim],
 * filtrando por fornecedores visíveis ao perfil do usuário. O período é
 * aplicado sobre a Data de Envio de cada análise.
 */
function listarGerencial(req, usuario) {
  var sheet = getSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { porFornecedor: {}, geral: statsVazio() };
  var data = sheet.getRange(2, 1, lastRow - 1, LAST_COL).getValues();

  // dataInicio/dataFim chegam como timestamp ISO completo (preferido, calculado
  // em UTC no navegador) ou como "aaaa-mm-dd" (filtro manual De/Até). No segundo
  // caso, completa o horário em UTC explicitamente — nunca via setHours(), que
  // usa o fuso do runtime do Apps Script e pode cortar o próprio dia corrente.
  var dataInicio = req.dataInicio ? parseLimiteData(req.dataInicio, false) : null;
  var dataFim = req.dataFim ? parseLimiteData(req.dataFim, true) : null;
  Logger.log('listarGerencial: req.dataInicio=' + req.dataInicio + ' req.dataFim=' + req.dataFim +
    ' | parsed dataInicio=' + (dataInicio ? dataInicio.toISOString() : 'null') +
    ' dataFim=' + (dataFim ? dataFim.toISOString() : 'null') +
    ' | usuario.perfil=' + usuario.perfil + ' usuario.locadora=' + usuario.locadora);

  var fornecedoresVisiveis = fornecedoresVisiveisPara(usuario);
  var porFornecedor = {};
  fornecedoresVisiveis.forEach(function (f) { porFornecedor[f] = { horasList: [], aprovados: 0, decididos: 0, pendentes: 0 }; });
  var geral = { horasList: [], aprovados: 0, decididos: 0, pendentes: 0 };
  Logger.log('listarGerencial: linhas na planilha=' + data.length + ' fornecedoresVisiveis=' + JSON.stringify(fornecedoresVisiveis));

  for (var r = 0; r < data.length; r++) {
    var row = data[r];
    for (var f = 0; f < FORNECEDORES.length; f++) {
      var fornecedor = FORNECEDORES[f];
      if (fornecedoresVisiveis.indexOf(fornecedor) === -1) continue;
      var cols = FORNECEDOR_COLS[fornecedor];
      var dataEnvioVal = row[cols.dataEnvio - 1];
      if (!dataEnvioVal) continue;

      var dataEnvio = new Date(dataEnvioVal);
      if (isNaN(dataEnvio.getTime())) continue;
      if (dataInicio && dataEnvio < dataInicio) continue;
      if (dataFim && dataEnvio > dataFim) continue;

      var credito = String(row[cols.credito - 1] || '').trim();
      var dataAnaliseVal = row[cols.dataAnalise - 1];
      var bucket = porFornecedor[fornecedor];

      if (!credito) {
        bucket.pendentes++;
        geral.pendentes++;
        continue;
      }

      bucket.decididos++;
      geral.decididos++;
      if (credito === 'Aprovado') { bucket.aprovados++; geral.aprovados++; }

      if (dataAnaliseVal) {
        var dataAnalise = new Date(dataAnaliseVal);
        if (!isNaN(dataAnalise.getTime())) {
          var horas = (dataAnalise.getTime() - dataEnvio.getTime()) / 3600000;
          if (horas >= 0) {
            bucket.horasList.push(horas);
            geral.horasList.push(horas);
          }
        }
      }
    }
  }

  var resultado = { porFornecedor: {}, geral: resumoStats(geral) };
  fornecedoresVisiveis.forEach(function (f) {
    resultado.porFornecedor[f] = resumoStats(porFornecedor[f]);
  });
  Logger.log('listarGerencial: resultado=' + JSON.stringify(resultado));
  return resultado;
}

/**
 * Interpreta um limite de período vindo do HTML. Aceita timestamp ISO
 * completo (ex: "2026-12-04T18:30:00.000Z") usado sem modificação, ou
 * "aaaa-mm-dd" (filtro manual), completado em UTC explícito — nunca via
 * setHours()/setDate(), que usam o fuso do runtime do Apps Script e podem
 * cortar o próprio dia corrente dependendo da configuração do projeto.
 */
function parseLimiteData(valor, fimDoDia) {
  var str = String(valor || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) {
    str += fimDoDia ? 'T23:59:59.999Z' : 'T00:00:00.000Z';
  }
  var d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

function statsVazio() {
  return { aprovados: 0, decididos: 0, pendentes: 0, taxaAprovacao: null, slaMedioHoras: null, slaMedianaHoras: null };
}

function resumoStats(bucket) {
  var horas = bucket.horasList.slice().sort(function (a, b) { return a - b; });
  var media = horas.length ? horas.reduce(function (a, b) { return a + b; }, 0) / horas.length : null;
  var mediana = null;
  if (horas.length) {
    var mid = Math.floor(horas.length / 2);
    mediana = horas.length % 2 === 0 ? (horas[mid - 1] + horas[mid]) / 2 : horas[mid];
  }
  return {
    aprovados: bucket.aprovados,
    decididos: bucket.decididos,
    pendentes: bucket.pendentes,
    taxaAprovacao: bucket.decididos ? bucket.aprovados / bucket.decididos : null,
    slaMedioHoras: media,
    slaMedianaHoras: mediana
  };
}
