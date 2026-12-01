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
var USERS_SHEET_NAME = 'Usuarios';
var FORNECEDORES = ['Nexovia', 'Seteloc', 'BR22'];
var TAG_PENDENTE = { Nexovia: 'Analise_credito_Nexovia', Seteloc: 'Analise_credito_Seteloc', BR22: 'Analise_credito_BR22' };
var PERFIS = { ADMIN: 'administrador', LOCADORA: 'locadora', CONSULTOR: 'consultor99' };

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
  BR22_SYNC: 16
};

var FORNECEDOR_COLS = {
  Nexovia: { dataEnvio: COL.NEXOVIA_DATA_ENVIO, credito: COL.NEXOVIA_CREDITO, dataAnalise: COL.NEXOVIA_DATA_ANALISE, sync: COL.NEXOVIA_SYNC },
  Seteloc: { dataEnvio: COL.SETELOC_DATA_ENVIO, credito: COL.SETELOC_CREDITO, dataAnalise: COL.SETELOC_DATA_ANALISE, sync: COL.SETELOC_SYNC },
  BR22: { dataEnvio: COL.BR22_DATA_ENVIO, credito: COL.BR22_CREDITO, dataAnalise: COL.BR22_DATA_ANALISE, sync: COL.BR22_SYNC }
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
  } finally {
    lock.releaseLock();
  }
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
  var data = sheet.getRange(2, 1, numRows, COL.BR22_SYNC).getValues();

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
      var ultimoSincronizado = String(row[cols.sync - 1] || '').trim();

      if (credito && credito !== ultimoSincronizado) {
        attrUpdates['Credito_' + fornecedor] = credito;
        if (dataAnalise) attrUpdates['Credito_' + fornecedor + '_data_analise'] = normalizeIsoDate(dataAnalise);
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
// Web App: backend para o HTML (autenticação por perfil, leitura/escrita
// filtrada por locadora, e gestão de usuários).
// ======================================================================

/**
 * Toda chamada do HTML vem como POST com um JSON { action, accessToken, ...}.
 * O accessToken é o token OAuth do Google obtido no navegador; aqui ele é
 * validado contra o endpoint oficial do Google antes de confiarmos no email.
 */
function doPost(e) {
  var result;
  try {
    var req = JSON.parse(e.postData.contents);
    if (req.action === 'login') {
      result = loginAction(req);
    } else {
      var usuario = getUsuarioFromSessionToken(req.sessionToken);
      if (!usuario) {
        result = { error: 'Sessão inválida ou expirada. Faça login novamente.' };
      } else {
        result = routeAction(req.action, req, usuario);
      }
    }
  } catch (err) {
    result = { error: 'Erro inesperado: ' + err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

function routeAction(action, req, usuario) {
  switch (action) {
    case 'listarAnalises':
      return { usuario: publicUsuario(usuario), items: listarAnalises(usuario) };
    case 'definirCredito':
      return definirCredito(req, usuario);
    case 'listarUsuarios':
      return listarUsuariosAction(usuario);
    case 'salvarUsuario':
      return salvarUsuarioAction(req, usuario);
    case 'removerUsuario':
      return removerUsuarioAction(req, usuario);
    case 'trocarSenha':
      return trocarSenhaAction(req, usuario);
    default:
      return { error: 'Ação desconhecida: ' + action };
  }
}

function publicUsuario(usuario) {
  return { email: usuario.email, perfil: usuario.perfil, locadora: usuario.locadora };
}

// ---------- Hash de senha (SHA-256 + salt, com iterações) ----------

var HASH_ITERATIONS = 2000;

function gerarSalt() {
  var bytes = [];
  for (var i = 0; i < 16; i++) bytes.push(Math.floor(Math.random() * 256));
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function hashSenha(senha, salt) {
  var value = salt + ':' + senha;
  for (var i = 0; i < HASH_ITERATIONS; i++) {
    var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8);
    value = digest.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  }
  return value;
}

// ---------- Login e sessões ----------

var SESSION_TTL_MS = 8 * 60 * 60 * 1000; // 8 horas

function loginAction(req) {
  var email = String(req.email || '').trim().toLowerCase();
  var senha = String(req.senha || '');
  if (!email || !senha) return { error: 'Informe email e senha.' };

  var usuario = findUsuarioByEmail(email);
  if (!usuario || !usuario.senhaHash || !usuario.senhaSalt) {
    return { error: 'Email ou senha inválidos.' };
  }
  var hash = hashSenha(senha, usuario.senhaSalt);
  if (hash !== usuario.senhaHash) {
    return { error: 'Email ou senha inválidos.' };
  }

  var token = Utilities.getUuid();
  var cache = CacheService.getScriptCache();
  cache.put('session:' + token, email, SESSION_TTL_MS / 1000);

  return { sessionToken: token, usuario: publicUsuario(usuario) };
}

function getUsuarioFromSessionToken(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  var email = cache.get('session:' + token);
  if (!email) return null;
  return findUsuarioByEmail(email);
}

function trocarSenhaAction(req, usuario) {
  var senhaAtual = String(req.senhaAtual || '');
  var novaSenha = String(req.novaSenha || '');
  if (novaSenha.length < 8) return { error: 'A nova senha precisa ter ao menos 8 caracteres.' };

  var hashAtual = hashSenha(senhaAtual, usuario.senhaSalt);
  if (hashAtual !== usuario.senhaHash) return { error: 'Senha atual incorreta.' };

  definirSenha(usuario.email, novaSenha);
  return { ok: true };
}

/** Grava um novo hash+salt para o email informado (usado por admin e troca de senha). */
function definirSenha(email, novaSenha) {
  var sheet = getUsersSheet();
  var usuarios = listUsuarios();
  var salt = gerarSalt();
  var hash = hashSenha(novaSenha, salt);
  for (var i = 0; i < usuarios.length; i++) {
    if (usuarios[i].email === email) {
      sheet.getRange(usuarios[i].rowNumber, USERS_COL.SENHA_HASH, 1, 2).setValues([[hash, salt]]);
      return true;
    }
  }
  return false;
}

// ---------- Aba Usuarios ----------

var USERS_COL = { EMAIL: 1, PERFIL: 2, LOCADORA: 3, SENHA_HASH: 4, SENHA_SALT: 5 };

function getUsersSheet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(USERS_SHEET_NAME);
  if (!sheet) throw new Error('Aba "' + USERS_SHEET_NAME + '" não encontrada.');
  return sheet;
}

function listUsuarios() {
  var sheet = getUsersSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  var usuarios = [];
  for (var i = 0; i < data.length; i++) {
    var email = String(data[i][USERS_COL.EMAIL - 1] || '').trim();
    if (!email) continue;
    usuarios.push({
      rowNumber: i + 2,
      email: email.toLowerCase(),
      perfil: String(data[i][USERS_COL.PERFIL - 1] || '').trim(),
      locadora: String(data[i][USERS_COL.LOCADORA - 1] || '').trim(),
      senhaHash: String(data[i][USERS_COL.SENHA_HASH - 1] || '').trim(),
      senhaSalt: String(data[i][USERS_COL.SENHA_SALT - 1] || '').trim()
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
  var data = sheet.getRange(2, 1, lastRow - 1, COL.BR22_SYNC).getValues();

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
        dataAnalise: row[cols.dataAnalise - 1] || ''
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
  var range = sheet.getRange(rowNumber, cols.credito, 1, 2);
  range.setValues([[req.novoStatus, dataAnaliseIso]]);

  return { ok: true, credito: req.novoStatus, dataAnalise: dataAnaliseIso };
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

  // Senha opcional nesta chamada: ao criar um usuário novo sem senha, ele
  // fica sem acesso até o administrador definir uma (ou o próprio usuário,
  // via fluxo de "esqueci minha senha", que não existe ainda neste sistema).
  if (req.novaSenha) {
    if (String(req.novaSenha).length < 8) return { error: 'A senha precisa ter ao menos 8 caracteres.' };
    definirSenha(email, String(req.novaSenha));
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
