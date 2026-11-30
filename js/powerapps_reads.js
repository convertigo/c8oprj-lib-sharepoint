// Reads of Power Apps, of the tables of Excel workbooks and of Dataverse with a delegated token of the user, for the
// import of a Power Apps app by C8Oforms (Rhino compatible; needs js/sharepoint_graph_common.js for its HTTP client: the
// proxy settings of the engine, https only).
// - Power Apps (audience https://service.powerapps.com/, delegated User): environments, apps of an environment, one app,
//   its package (.msapp) downloaded from the Azure blob storage address the app gives, without the token, into the
//   transfer folder. That address never leaves this file.
// - Excel: the rows of a table of a workbook by Microsoft Graph (Files.Read.All).
// - Dataverse: the rows of a table by its Web API on the instance given (user_impersonation), the next page by its skip
//   token only.
// Every answer keeps only the fields the import reads.

var PA_BAP = "https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform";
var PA_API = "https://api.powerapps.com/providers/Microsoft.PowerApps";
var PA_ENVIRONMENT = /^[A-Za-z0-9-]{1,100}$/;
var PA_GUID = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/;
var PA_BLOB_HOST = /^[a-z0-9]{3,24}(-secondary)?\.blob\.core\.windows\.net$/;
var PA_DATAVERSE = /^https:\/\/[a-z0-9-]{1,63}\.crm[0-9]{0,2}\.dynamics\.com$/;
var PA_ENTITY_SET = /^[A-Za-z_][A-Za-z0-9_]{0,127}$/;
var PA_MAX_PAGES = 10;

function pa_environment(value) {
  var name = gs_require("environment", value);
  if (!PA_ENVIRONMENT.test(name)) {
    throw new java.lang.IllegalArgumentException("Invalid environment");
  }
  return name;
}

function pa_appName(value) {
  var name = gs_require("appName", value);
  if (!PA_GUID.test(name)) {
    throw new java.lang.IllegalArgumentException("Invalid appName");
  }
  return name.toLowerCase();
}

// GET of a JSON answer with a token; an error keeps the status and Retry-After.
function pa_getJson(url, token, headers) {
  var result = gs_httpRequest("GET", url, token, null, "", "application/json", headers || null);
  if (result.statusCode < 200 || result.statusCode >= 300) {
    throw gs_httpFailure("Request failed", { statusCode: result.statusCode, body: String(gs_safeString(result.body)).substring(0, 500), retryAfter: result.retryAfter });
  }
  return gs_isBlank(result.body) ? {} : JSON.parse(result.body);
}

function pa_pick(object, keys) {
  var out = {};
  if (object === null || typeof object !== "object") {
    return out;
  }
  for (var i = 0; i < keys.length; i++) {
    if (object[keys[i]] !== undefined) {
      out[keys[i]] = object[keys[i]];
    }
  }
  return out;
}

// The environments of the user: name, display name, default, the address of its Dataverse instance.
function pa_listEnvironments(token) {
  var body = pa_getJson(PA_BAP + "/environments?api-version=2020-10-01", token);
  var values = body.value instanceof Array ? body.value : [];
  return values.slice(0, 500).map(function(e) {
    var p = e && e.properties ? e.properties : {};
    var linked = p.linkedEnvironmentMetadata || {};
    return { name: gs_safeString(e && e.name), properties: { displayName: gs_safeString(p.displayName), isDefault: p.isDefault === true,
      linkedEnvironmentMetadata: { instanceUrl: gs_safeString(linked.instanceUrl) } } };
  });
}

function pa_appSummary(a) {
  var p = a && a.properties ? a.properties : {};
  var embedded = p.embeddedApp || null;
  return {
    name: gs_safeString(a && a.name),
    properties: {
      displayName: gs_safeString(p.displayName), appType: gs_safeString(p.appType), lastModifiedTime: gs_safeString(p.lastModifiedTime),
      environment: { name: gs_safeString(p.environment && p.environment.name) },
      owner: { displayName: gs_safeString(p.owner && p.owner.displayName) },
      embeddedApp: embedded === null ? null : { type: gs_safeString(embedded.type), siteId: gs_safeString(embedded.siteId), listId: gs_safeString(embedded.listId) }
    }
  };
}

// The apps of an environment the user may open (canvas apps and forms of SharePoint lists), maxPages pages of 250.
function pa_listApps(token, environmentValue, maxPagesValue) {
  var environment = pa_environment(environmentValue);
  var maxPages = Math.max(1, Math.min(PA_MAX_PAGES, gs_parseInteger("maxPages", maxPagesValue, 4)));
  var url = PA_API + "/apps?api-version=2016-11-01&$top=250&$filter=" + gs_encodePathSegment("environment eq '" + environment + "'");
  var out = [];
  for (var page = 0; page < maxPages && url !== null; page++) {
    var body = pa_getJson(url, token);
    var values = body.value instanceof Array ? body.value : [];
    for (var i = 0; i < values.length; i++) {
      out.push(pa_appSummary(values[i]));
    }
    var next = gs_safeString(body.nextLink || body["@odata.nextLink"]);
    url = next.indexOf(PA_API + "/") === 0 ? next : null;
  }
  return out;
}

// One app by its name; the environment is optional: the form of a SharePoint list only knows its app (PowerAppFormProperties
// AppId), the answer names its environment.
function pa_getApp(token, environmentValue, appNameValue) {
  var appName = pa_appName(appNameValue);
  if (gs_isBlank(environmentValue)) {
    return pa_getJson(PA_API + "/apps/" + appName + "?api-version=2016-11-01", token);
  }
  var environment = pa_environment(environmentValue);
  return pa_getJson(PA_API + "/apps/" + appName + "?api-version=2016-11-01&$filter=" + gs_encodePathSegment("environment eq '" + environment + "'"), token);
}

// One app: its summary and the names of its connections and their data sources (never their secrets nor the address of
// its package).
function pa_appInfo(token, environmentValue, appNameValue) {
  var app = pa_getApp(token, environmentValue, appNameValue);
  var summary = pa_appSummary(app);
  var references = app.properties && app.properties.connectionReferences ? app.properties.connectionReferences : {};
  var connections = [];
  for (var key in references) {
    if (Object.prototype.hasOwnProperty.call(references, key) && connections.length < 100) {
      var c = references[key] || {};
      connections.push({ id: gs_safeString(c.id).substring(0, 200), displayName: gs_safeString(c.displayName).substring(0, 200),
        dataSources: (c.dataSources instanceof Array ? c.dataSources : []).slice(0, 100).map(function(d) { return gs_safeString(d).substring(0, 200); }) });
    }
  }
  summary.properties.connections = connections;
  return summary;
}

// The package of an app downloaded into the transfer folder: { path, fileName, size }. The address is the one the app
// gives (read only, else the address itself), https on Azure blob storage only, downloaded without the token.
function pa_downloadPackage(token, environmentValue, appNameValue, maxBytes) {
  var app = pa_getApp(token, environmentValue, appNameValue);
  var uris = app.properties && app.properties.appUris && app.properties.appUris.documentUri ? app.properties.appUris.documentUri : {};
  var url = gs_safeString(uris.readonlyValue || uris.value);
  var uri = null;
  try {
    uri = new java.net.URI(url);
  } catch (ignoreUri) {
    uri = null;
  }
  if (uri === null || String(uri.getScheme()).toLowerCase() !== "https" || !PA_BLOB_HOST.test(String(gs_safeString(uri.getHost())).toLowerCase()) ||
      uri.getRawUserInfo() !== null || (uri.getPort() !== -1 && uri.getPort() !== 443)) {
    throw gs_httpFailure("The app has no package", { statusCode: 404, body: "", retryAfter: "" });
  }
  return gs_downloadToTransferFile(url, "", "document.msapp", maxBytes);
}

// The rows of a table of a workbook (Graph), a page: { headers, rows: [{ values }] }.
function pa_workbookRows(token, driveIdValue, itemIdValue, tableValue, topValue, skipValue) {
  var driveId = gs_require("driveId", driveIdValue);
  var itemId = gs_require("itemId", itemIdValue);
  var table = gs_require("tableName", tableValue);
  if (!/^[A-Za-z0-9!_\-]{1,200}$/.test(driveId) || !/^[A-Za-z0-9!_\-]{1,200}$/.test(itemId) || !/^[^\/\\?#\u0000-\u001f]{1,255}$/.test(table)) {
    throw new java.lang.IllegalArgumentException("Invalid driveId, itemId or tableName");
  }
  var top = Math.max(1, Math.min(500, gs_parseInteger("top", topValue, 200)));
  var skip = Math.max(0, gs_parseInteger("skip", skipValue, 0));
  var base = "https://graph.microsoft.com/v1.0/drives/" + driveId + "/items/" + itemId + "/workbook/tables/" + gs_encodePathSegment(table);
  var header = pa_getJson(base + "/headerRowRange?$select=values", token);
  var headers = header.values instanceof Array && header.values[0] instanceof Array ? header.values[0].map(function(h) { return gs_safeString(h).substring(0, 255); }) : [];
  var body = pa_getJson(base + "/rows?$top=" + top + "&$skip=" + skip, token);
  var rows = (body.value instanceof Array ? body.value : []).map(function(r) { return { values: r && r.values instanceof Array ? r.values : [] }; });
  return { headers: headers, rows: rows };
}

// The rows of a Dataverse table, a page with the formatted values of choices and lookups: { value, nextLink }.
function pa_dataverseRows(token, instanceValue, entitySetValue, selectValue, pageSizeValue, skipTokenValue) {
  var instance = gs_require("instanceUrl", instanceValue).replace(/\/+$/, "").toLowerCase();
  var entitySet = gs_require("entitySet", entitySetValue);
  if (!PA_DATAVERSE.test(instance) || !PA_ENTITY_SET.test(entitySet)) {
    throw new java.lang.IllegalArgumentException("Invalid instanceUrl or entitySet");
  }
  var select = gs_safeString(selectValue).split(",").filter(function(c) { return /^[a-z_][a-z0-9_]{0,127}$/.test(c); }).slice(0, 200);
  var pageSize = Math.max(1, Math.min(5000, gs_parseInteger("pageSize", pageSizeValue, 200)));
  var url = instance + "/api/data/v9.2/" + entitySet + (select.length ? "?$select=" + select.join(",") : "");
  if (!gs_isBlank(skipTokenValue)) {
    url = gs_appendQueryParam(url, "$skiptoken", String(skipTokenValue).substring(0, 2000));
  }
  var body = pa_getJson(url, token, { "Prefer": "odata.include-annotations=\"OData.Community.Display.V1.FormattedValue\",odata.maxpagesize=" + pageSize, "OData-MaxVersion": "4.0", "OData-Version": "4.0" });
  var next = gs_safeString(body["@odata.nextLink"]);
  return { value: body.value instanceof Array ? body.value : [], nextLink: next.indexOf(instance + "/api/data/") === 0 ? next : null };
}
