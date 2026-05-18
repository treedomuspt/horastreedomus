// ══════════════════════════════════════════════════════
// TREEDOMUS — Registo de Horas
// Google Apps Script — Backend
// ══════════════════════════════════════════════════════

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
  } else if (action === "setupDashboard") {
    result = setupDashboard();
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
  try {
    updateNotionHoras(payload);
  } catch (err) {
    Logger.log("Notion error (continuando para Sheets): " + err.message);
  }
  addToGoogleSheets(payload);
}

// ──────────────────────────────────────────────────────
// ACTUALIZAR BASE DE DADOS HORAS NO NOTION
// ──────────────────────────────────────────────────────
function updateNotionHoras(payload) {
  var projectPageId = payload.projectId;
  var tempo         = (payload.tempo === 1 || payload.tempo === "1 Dia") ? 1 : 0.5;

  var colProp;
  if      (payload.colaborador === "Nuno Santos")  colProp = "Nuno";
  else if (payload.colaborador === "João Infante") colProp = "João";
  else { Logger.log("Colaborador desconhecido: " + payload.colaborador); return; }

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

    Logger.log("HORAS actualizado: " + payload.projeto + " | " + colProp + " -> " + (currentValue + tempo));

  } else {
    var newProps = {};
    newProps["⬜ 01. PROJECTOS"] = { relation: [{ id: projectPageId }] };
    newProps[colProp]                = { number: tempo };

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
// Coluna E (Tempo) guarda valor numérico: 1 ou 0.5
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

  var dias = (payload.tempo === 1 || payload.tempo === "1 Dia") ? 1 : 0.5;
  sheet.appendRow([
    payload.data,
    payload.colaborador,
    payload.projeto,
    payload.atividade,
    dias,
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

  sheet.setColumnWidth(1, 110);
  sheet.setColumnWidth(2, 150);
  sheet.setColumnWidth(3, 260);
  sheet.setColumnWidth(4, 130);
  sheet.setColumnWidth(5, 80);
  sheet.setColumnWidth(6, 320);
}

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
      return { status: "ok", message: "Cabecalhos adicionados" };
    }
    return { status: "ok", message: "Sheet ja tem dados - nada alterado" };
  } catch (err) {
    return { status: "error", message: err.message };
  }
}

// ──────────────────────────────────────────────────────
// CRIAR SEPARADOR RESUMO NO GOOGLE SHEETS
// Chamar uma vez: executar setupDashboard() no editor
// Coluna E (Tempo) tem valores numéricos 1 ou 0.5
// ──────────────────────────────────────────────────────
function setupDashboard() {
  try {
    var ss = SpreadsheetApp.openById(SHEETS_ID);

    var old = ss.getSheetByName("Resumo");
    if (old) ss.deleteSheet(old);
    var sh = ss.insertSheet("Resumo", 0);

    var verde  = "#1a3a2a";
    var palido = "#e8f5ee";
    var bordas = "#c8e6d8";

    // Título
    sh.getRange("A1:C1").merge()
      .setValue("RESUMO DE HORAS")
      .setBackground(verde).setFontColor("#ffffff")
      .setFontSize(15).setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle");
    sh.setRowHeight(1, 44);

    // SECÇÃO 1: Por Projecto
    sh.getRange("A3:C3").merge()
      .setValue("POR PROJECTO")
      .setBackground(palido).setFontColor(verde)
      .setFontSize(11).setFontWeight("bold");

    sh.getRange("A4").setValue("Projecto:");
    sh.getRange("A5").setValue("Nuno Santos:");
    sh.getRange("A6").setValue("Joao Infante:");
    sh.getRange("A7").setValue("TOTAL:").setFontWeight("bold");

    var horasSheet = ss.getSheetByName("Horas");
    var projRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(horasSheet.getRange("C2:C5000"), true)
      .setAllowInvalid(false)
      .build();
    sh.getRange("B4").setDataValidation(projRule).setBackground("#f7f9f8");

    sh.getRange("B5").setFormula(
      '=IF(B4="","",SUMIFS(Horas!$E$2:$E$5000,Horas!$C$2:$C$5000,B4,Horas!$B$2:$B$5000,"Nuno Santos"))');
    sh.getRange("B6").setFormula(
      '=IF(B4="","",SUMIFS(Horas!$E$2:$E$5000,Horas!$C$2:$C$5000,B4,Horas!$B$2:$B$5000,"João Infante"))');
    sh.getRange("B7").setFormula('=IF(B4="","",B5+B6)')
      .setFontWeight("bold").setBackground(palido);

    sh.getRange("B5:B7").setNumberFormat('0.0 "dias"');

    // SECÇÃO 2: Por Colaborador
    sh.getRange("A9:C9").merge()
      .setValue("POR COLABORADOR")
      .setBackground(palido).setFontColor(verde)
      .setFontSize(11).setFontWeight("bold");

    sh.getRange("A10").setValue("Colaborador:");
    sh.getRange("A11").setValue("Total dias:");

    var colabRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(["Nuno Santos", "João Infante"], true)
      .build();
    sh.getRange("B10").setDataValidation(colabRule).setBackground("#f7f9f8");

    sh.getRange("B11").setFormula(
      '=IF(B10="","",SUMIFS(Horas!$E$2:$E$5000,Horas!$B$2:$B$5000,B10))')
      .setNumberFormat('0.0 "dias"');

    // SECÇÃO 3: Tabela Geral
    sh.getRange("A13:C13").merge()
      .setValue("TABELA GERAL")
      .setBackground(palido).setFontColor(verde)
      .setFontSize(11).setFontWeight("bold");

    sh.getRange("A14").setFormula(
      '=IFERROR(QUERY(Horas!A:F,"SELECT C, SUM(E) WHERE C <> \'\' GROUP BY C PIVOT B",1),"Sem dados ainda")');
    sh.getRange("A14").setFontWeight("bold");

    // Formatação geral
    sh.setColumnWidth(1, 200);
    sh.setColumnWidth(2, 140);
    sh.setColumnWidth(3, 140);

    sh.getRange("A4:B7").setBorder(true, true, true, true, false, false, bordas, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange("A10:B11").setBorder(true, true, true, true, false, false, bordas, SpreadsheetApp.BorderStyle.SOLID);

    sh.getRange("A4:A7").setFontWeight("bold");
    sh.getRange("A10:A11").setFontWeight("bold");

    return { status: "ok", message: "Dashboard criado com sucesso" };
  } catch (err) {
    Logger.log("setupDashboard error: " + err.message);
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
