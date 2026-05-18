// ══════════════════════════════════════════════════════
// TREEDOMUS — Registo de Horas
// Google Apps Script — Backend
// ══════════════════════════════════════════════════════

// Configuração — define estes valores em: Apps Script → Projecto → Script Properties
// Chaves: NOTION_TOKEN, NOTION_PROJECTS_DB, NOTION_HORAS_DB, SHEETS_ID
var PROPS              = PropertiesService.getScriptProperties();
var NOTION_TOKEN       = PROPS.getProperty("NOTION_TOKEN")       || "";
var NOTION_PROJECTS_DB = PROPS.getProperty("NOTION_PROJECTS_DB") || "";
var NOTION_HORAS_DB    = PROPS.getProperty("NOTION_HORAS_DB")    || "";
var SHEETS_ID          = PROPS.getProperty("SHEETS_ID")          || "";
var SHEET_NAME         = "Horas";

// ──────────────────────────────────────────────────────
// ENTRY POINTS
// ──────────────────────────────────────────────────────
function doGet(e) {
  var action = e.parameter.action;
  var result;

  if (action === "getProjects") {
    result = getProjectsData();
  } else if (action === "setupSheet") {
    result = setupSheetOnly();
  } else {
    result = { status: "ok", message: "Treedomus Horas API" };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.parameter.data);
    processHoras(payload);
    return ContentService.createTextOutput("OK");
  } catch (err) {
    Logger.log("doPost error: " + err.message);
    return ContentService.createTextOutput("ERROR: " + err.message);
  }
}

// ──────────────────────────────────────────────────────
// CARREGAR PROJECTOS ACTIVOS DO NOTION
// Retorna: { projects: [{id, name}] }
// ──────────────────────────────────────────────────────
function getProjectsData() {
  try {
    var url     = "https://api.notion.com/v1/databases/" + NOTION_PROJECTS_DB + "/query";
    var payload = {
      filter: {
        property: "Status",
        select: { equals: "ACT" }
      },
      sorts: [{ property: "Name", direction: "ascending" }]
    };

    var response = notionFetch(url, "POST", payload);
    var data     = JSON.parse(response);

    var projects = (data.results || []).map(function(page) {
      var nameProp = page.properties["Name"];
      var name = (nameProp && nameProp.title && nameProp.title.length > 0)
        ? nameProp.title[0].plain_text
        : "";
      return { id: page.id, name: name };
    }).filter(function(p) { return p.name; });

    return { projects: projects };

  } catch (err) {
    Logger.log("getProjectsData error: " + err.message);
    return { projects: [], error: err.message };
  }
}

// ──────────────────────────────────────────────────────
// PROCESSAR REGISTO DE HORAS
// ──────────────────────────────────────────────────────
function processHoras(payload) {
  updateNotionHoras(payload);
  addToGoogleSheets(payload);
}

// ──────────────────────────────────────────────────────
// ACTUALIZAR BASE DE DADOS HORAS NO NOTION
// ──────────────────────────────────────────────────────
function updateNotionHoras(payload) {
  var projectPageId = payload.projectId;
  var tempo         = (payload.tempo === "1 Dia") ? 1 : 0.5;

  // Mapear nome do colaborador → propriedade no Notion
  var colProp;
  if      (payload.colaborador === "Nuno Santos")  colProp = "Nuno";
  else if (payload.colaborador === "João Infante") colProp = "João";
  else { Logger.log("Colaborador desconhecido: " + payload.colaborador); return; }

  // Procurar entrada existente para este projecto
  var queryUrl  = "https://api.notion.com/v1/databases/" + NOTION_HORAS_DB + "/query";
  var queryBody = {
    filter: {
      property: "⬜ 01. PROJECTOS",
      relation: { contains: projectPageId }
    }
  };

  var queryResp = JSON.parse(notionFetch(queryUrl, "POST", queryBody));
  var results   = queryResp.results || [];

  if (results.length > 0) {
    // ── Actualizar entrada existente ──
    var page         = results[0];
    var currentValue = 0;
    if (page.properties[colProp] && page.properties[colProp].number !== null) {
      currentValue = page.properties[colProp].number || 0;
    }

    var updateProps  = {};
    updateProps[colProp] = { number: currentValue + tempo };

    notionFetch(
      "https://api.notion.com/v1/pages/" + page.id,
      "PATCH",
      { properties: updateProps }
    );

    Logger.log("HORAS actualizado: " + payload.projeto + " | " + colProp + " → " + (currentValue + tempo));

  } else {
    // ── Criar nova entrada ──
    var newProps = {};
    newProps["⬜ 01. PROJECTOS"] = { relation: [{ id: projectPageId }] };
    newProps[colProp]            = { number: tempo };

    notionFetch(
      "https://api.notion.com/v1/pages",
      "POST",
      { parent: { database_id: NOTION_HORAS_DB }, properties: newProps }
    );

    Logger.log("HORAS criado: " + payload.projeto + " | " + colProp + " = " + tempo);
  }
}

// ──────────────────────────────────────────────────────
// ADICIONAR LINHA AO GOOGLE SHEETS
// ──────────────────────────────────────────────────────
function addToGoogleSheets(payload) {
  var ss    = SpreadsheetApp.openById(SHEETS_ID);
  var sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    setupSheetHeaders(sheet);
  } else if (sheet.getLastRow() === 0) {
    setupSheetHeaders(sheet);
  }

  sheet.appendRow([
    payload.data,
    payload.colaborador,
    payload.projeto,
    payload.atividade,
    payload.tempo,
    payload.notas || ""
  ]);
}

// ──────────────────────────────────────────────────────
// FORMATAR CABEÇALHOS DO GOOGLE SHEETS
// ──────────────────────────────────────────────────────
function setupSheetHeaders(sheet) {
  var headers = ["Data", "Colaborador", "Projecto", "Actividade", "Tempo", "Notas"];
  sheet.appendRow(headers);

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setFontWeight("bold");
  headerRange.setBackground("#1a3a2a");
  headerRange.setFontColor("#ffffff");
  headerRange.setFontSize(11);
  sheet.setFrozenRows(1);

  // Larguras das colunas
  sheet.setColumnWidth(1, 110);  // Data
  sheet.setColumnWidth(2, 150);  // Colaborador
  sheet.setColumnWidth(3, 260);  // Projecto
  sheet.setColumnWidth(4, 130);  // Actividade
  sheet.setColumnWidth(5, 80);   // Tempo
  sheet.setColumnWidth(6, 320);  // Notas
}

// Acção GET para formatar a sheet manualmente (chamar uma vez):
// ?action=setupSheet
function setupSheetOnly() {
  try {
    var ss    = SpreadsheetApp.openById(SHEETS_ID);
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      setupSheetHeaders(sheet);
      return { status: "ok", message: "Sheet criada e formatada" };
    }
    if (sheet.getLastRow() === 0) {
      setupSheetHeaders(sheet);
      return { status: "ok", message: "Cabeçalhos adicionados" };
    }
    return { status: "ok", message: "Sheet já tem dados — nada alterado" };
  } catch (err) {
    return { status: "error", message: err.message };
  }
}

// ──────────────────────────────────────────────────────
// HELPER: Chamada à API Notion
// ──────────────────────────────────────────────────────
function notionFetch(url, method, body) {
  var options = {
    method          : method.toLowerCase(),
    headers         : {
      "Authorization" : "Bearer " + NOTION_TOKEN,
      "Notion-Version": "2022-06-28",
      "Content-Type"  : "application/json"
    },
    muteHttpExceptions: true
  };
  if (body) options.payload = JSON.stringify(body);

  var response = UrlFetchApp.fetch(url, options);
  var code     = response.getResponseCode();
  var text     = response.getContentText();

  if (code < 200 || code >= 300) {
    Logger.log("Notion API error " + code + ": " + text);
    throw new Error("Notion " + code + ": " + text);
  }
  return text;
}
