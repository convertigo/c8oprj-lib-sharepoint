// The settings of the form of a list of SharePoint Online, read by its REST API with a delegated token of the host of
// the site (SharePoint permission AllSites.Read), as a neutral structure any application can rebuild a form from
// (ListGetFormSettings). Graph gives almost none of them. Needs js/sharepoint_graph_common.js (included first).
//
// Reads, each one bounded; only the fields are needed, a read refused leaves its part empty and is named in problems:
// - GET  <site>/_api/web/lists(guid'<list>')?$select=Title,ValidationFormula,ValidationMessage,EnableAttachments
//   (the validation of the list is left out of the default read of SharePoint: it is selected by name; its formula comes
//   back in the language of the site, =OU(ESTVIDE(...);...) on a French site)
// - GET  <site>/_api/web/lists(guid'<list>')?$select=SchemaXml (the same validation as SharePoint keeps it, whatever the
//   language: =OR(ISBLANK(FcDate),...), the internal names of the columns; preferred)
// - GET  .../fields?$filter=Hidden eq false (every property of each field, those of its type too: MaxLength, MinimumValue...,
//   ClientValidationFormula: the condition "show or hide this column" of the modern form, SchemaXml: its <Validation> is the
//   formula of the column as SharePoint keeps it, preferred to ValidationFormula, given in the language of the site)
// - GET  .../contenttypes?$select=StringId,Name,Hidden,ClientFormCustomFormatter&$expand=FieldLinks (the order of the fields
//   of each content type, their hidden and required flags, the formatting of the form: header, footer, body)
// - GET  .../RootFolder?$select=ContentTypeOrder,UniqueContentTypeOrder (the default content type: the first one)
// - GET  .../RootFolder/Properties (PowerAppFormProperties: the Power Apps form of the list, its app id)
// - POST .../RenderListDataAsStream, RenderOptions 64 (ClientFormSchema): the forms as SharePoint renders them, New, Edit
//   and Display, the fields in their order, and the render mode of each (FormRenderModes by the name of the content type:
//   1 classic, 2 modern, 3 Power Apps)
// Formulas and JSON are returned as text, never evaluated.

var LF_MAX_FIELDS = 500;
var LF_MAX_TEXT = 4000;
var LF_MAX_FORMATTER = 200000;
var LF_GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
var LF_NAME = /^[A-Za-z_][A-Za-z0-9_]{0,254}$/;
var LF_CT_ID = /^0x[0-9A-Fa-f]{2,1000}$/;

function lf_text(value, max) {
  var out = value === null || value === undefined ? "" : String(value);
  return max > 0 && out.length > max ? out.substring(0, max) : out;
}
function lf_array(value) {
  if (value === null || value === undefined) {
    return [];
  }
  if (Object.prototype.toString.call(value) === "[object Array]") {
    return value;
  }
  // odata=verbose and the collections of some answers: {results: [...]}
  if (typeof value === "object" && Object.prototype.toString.call(value.results) === "[object Array]") {
    return value.results;
  }
  return [];
}
function lf_object(value) {
  return value !== null && typeof value === "object" && Object.prototype.toString.call(value) !== "[object Array]" ? value : null;
}
function lf_bool(value) {
  return value === true || String(value).toLowerCase() === "true";
}
function lf_number(value) {
  if (value === null || value === undefined || value === "") {
    return null;
  }
  var n = Number(value);
  // SharePoint gives the bounds of a number column without bounds as the extremes of a double
  return isFinite(n) && Math.abs(n) < 1e300 ? n : null;
}
function lf_xmlDecode(value) {
  return String(value).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, "\"").replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (all, code) {
    return String.fromCharCode(Number(code));
  }).replace(/&amp;/g, "&");
}
// An attribute of the Field element of a SchemaXml (ShowInNewForm="FALSE"): its text, null when absent.
function lf_schemaAttribute(schema, name) {
  var field = /<Field\b[^>]*>/.exec(lf_text(schema, 0));
  if (field === null) {
    return null;
  }
  var match = new RegExp("\\s" + name + "=\"([^\"]*)\"").exec(field[0]);
  return match === null ? null : lf_xmlDecode(match[1]);
}
// An element of a SchemaXml (<DefaultFormula>=NOW()</DefaultFormula>, <Validation Message="...">=...</Validation>).
function lf_schemaElement(schema, name) {
  var match = new RegExp("<" + name + "(\\s[^>]*)?>([\\s\\S]*?)</" + name + ">").exec(lf_text(schema, 0));
  return match === null ? null : { text: lf_xmlDecode(match[2]), attributes: match[1] || "" };
}

// The URLs of the reads of the settings of the form of a list.
function lf_urls(siteUrl, listIdValue) {
  var listId = gs_require("listId", listIdValue).replace(/^\{|\}$/g, "").toLowerCase();
  if (!LF_GUID.test(listId)) {
    throw new java.lang.IllegalArgumentException("Invalid listId");
  }
  var list = siteUrl + "/_api/web/lists(guid'" + listId + "')";
  return {
    list: list + "?$select=Title,ValidationFormula,ValidationMessage,EnableAttachments",
    listSchema: list + "?$select=SchemaXml",
    fields: list + "/fields?$filter=Hidden%20eq%20false&$top=" + LF_MAX_FIELDS,
    contentTypes: list + "/contenttypes?$select=StringId,Name,Hidden,ClientFormCustomFormatter,FieldLinks/Name,FieldLinks/Hidden,FieldLinks/Required&$expand=FieldLinks",
    rootFolder: list + "/RootFolder?$select=ContentTypeOrder,UniqueContentTypeOrder",
    properties: list + "/RootFolder/Properties",
    render: list + "/RenderListDataAsStream"
  };
}

// The body of the read of the forms as SharePoint renders them: the schema of the forms only (RenderOptions 64), one row.
function lf_renderBody() {
  return JSON.stringify({ parameters: { RenderOptions: 64, ViewXml: "<View><ViewFields><FieldRef Name=\"ID\"/></ViewFields><RowLimit>1</RowLimit></View>", AddRequiredFields: false } });
}

// A field of the list as the settings give it.
function lf_field(raw) {
  var schema = lf_text(raw.SchemaXml, 100000);
  var defaultFormula = lf_text(raw.DefaultFormula, LF_MAX_TEXT);
  if (defaultFormula === "") {
    var formulaElement = lf_schemaElement(schema, "DefaultFormula");
    defaultFormula = formulaElement === null ? "" : lf_text(formulaElement.text, LF_MAX_TEXT);
  }
  // the validation as SharePoint keeps it (internal names, English functions), else as the site shows it (its language)
  var validationFormula = "";
  var validationMessage = lf_text(raw.ValidationMessage, 1024);
  var validationLocalized = false;
  var validation = lf_schemaElement(schema, "Validation");
  if (validation !== null && lf_text(validation.text, 0).replace(/^\s+|\s+$/g, "") !== "") {
    validationFormula = lf_text(validation.text, LF_MAX_TEXT);
    var message = /\sMessage="([^"]*)"/.exec(validation.attributes);
    validationMessage = validationMessage !== "" ? validationMessage : message === null ? "" : lf_text(lf_xmlDecode(message[1]), 1024);
  }
  else if (lf_text(raw.ValidationFormula, 0) !== "") {
    validationFormula = lf_text(raw.ValidationFormula, LF_MAX_TEXT);
    validationLocalized = true;
  }
  var flag = function (name) {
    var value = lf_schemaAttribute(schema, name);
    return value === null ? null : value.toUpperCase() !== "FALSE";
  };
  return {
    name: lf_text(raw.InternalName, 255),
    title: lf_text(raw.Title, 255),
    type: lf_text(raw.TypeAsString, 100),
    required: lf_bool(raw.Required),
    readOnly: lf_bool(raw.ReadOnlyField),
    defaultValue: lf_text(raw.DefaultValue, LF_MAX_TEXT),
    defaultFormula: defaultFormula,
    validationFormula: validationFormula,
    validationMessage: validationMessage,
    validationLocalized: validationLocalized,
    // the condition of the modern form to show the column (Edit form > Edit columns > Edit conditional formula)
    showCondition: lf_text(raw.ClientValidationFormula, LF_MAX_TEXT),
    enforceUniqueValues: lf_bool(raw.EnforceUniqueValues),
    maxLength: lf_number(raw.MaxLength),
    minimumValue: lf_number(raw.MinimumValue),
    maximumValue: lf_number(raw.MaximumValue),
    showInNewForm: flag("ShowInNewForm"),
    showInEditForm: flag("ShowInEditForm"),
    showInDisplayForm: flag("ShowInDisplayForm")
  };
}

// The id of a content type in an order of the root folder ({StringValue: "0x0100..."}).
function lf_orderIds(raw) {
  return lf_array(raw).map(function (entry) {
    return lf_text(lf_object(entry) !== null ? (entry.StringValue || entry.stringValue) : entry, 1000);
  }).filter(function (id) {
    return LF_CT_ID.test(id);
  });
}

// The validation of a list in its SchemaXml: the <Validation> of the list itself (not of its fields, views or forms).
function lf_listValidation(schemaXml) {
  var schema = lf_text(schemaXml, 0).replace(/<(Fields|Views|Forms|ContentTypes)\b[\s\S]*?<\/\1>/g, "");
  var validation = lf_schemaElement(schema, "Validation");
  if (validation === null || lf_text(validation.text, 0).replace(/^\s+|\s+$/g, "") === "") {
    return null;
  }
  var message = /\sMessage="([^"]*)"/.exec(validation.attributes);
  return { formula: lf_text(validation.text, LF_MAX_TEXT), message: message === null ? "" : lf_text(lf_xmlDecode(message[1]), 1024) };
}

// The settings of the form of a list from the answers of its reads ({list, listSchema, fields, contentTypes, rootFolder,
// properties, render}: each the parsed JSON of its answer, or null when it was not read): {list: {title, validationFormula,
// validationMessage, enableAttachments}, fields: [...], contentType: {id, name, fieldLinks: [{name, hidden, required}],
// formatter} (the default content type of the list, the first one of its order that the user sees), contentTypeCount (the
// content types a user may create an item of), forms: {new, edit, display} (the internal names of the fields each form
// shows, in its order) or null, renderModes: {new, edit, display} (the render type of each form: 3 = Power Apps), customForm:
// {kind: "powerapps", appId, state} or null, problems: the reads that failed}.
function lf_settings(answers) {
  var listRaw = lf_object(answers.list) || {};
  var fields = lf_array(lf_object(answers.fields) !== null ? answers.fields.value : null).filter(function (raw) {
    return lf_object(raw) !== null && LF_NAME.test(lf_text(raw.InternalName, 0)) && !lf_bool(raw.Hidden);
  }).slice(0, LF_MAX_FIELDS).map(lf_field);
  var types = lf_array(lf_object(answers.contentTypes) !== null ? answers.contentTypes.value : null).filter(function (raw) {
    var id = lf_text(raw && raw.StringId, 1000);
    // folders (0x0120...) are no items of the form
    return lf_object(raw) !== null && LF_CT_ID.test(id) && id.toUpperCase().indexOf("0X0120") !== 0 && !lf_bool(raw.Hidden);
  });
  var folder = lf_object(answers.rootFolder) || {};
  var order = lf_orderIds(folder.UniqueContentTypeOrder);
  if (order.length === 0) {
    order = lf_orderIds(folder.ContentTypeOrder);
  }
  var chosen = null;
  for (var i = 0; i < order.length && chosen === null; i++) {
    for (var t = 0; t < types.length && chosen === null; t++) {
      if (lf_text(types[t].StringId, 1000).toUpperCase() === order[i].toUpperCase()) {
        chosen = types[t];
      }
    }
  }
  if (chosen === null && types.length > 0) {
    chosen = types[0];
  }
  var contentType = null;
  if (chosen !== null) {
    var formatter = lf_text(chosen.ClientFormCustomFormatter, 0);
    contentType = {
      id: lf_text(chosen.StringId, 1000),
      name: lf_text(chosen.Name, 255),
      fieldLinks: lf_array(chosen.FieldLinks).filter(function (link) {
        return lf_object(link) !== null && LF_NAME.test(lf_text(link.Name, 0));
      }).slice(0, LF_MAX_FIELDS).map(function (link) {
        return { name: lf_text(link.Name, 255), hidden: lf_bool(link.Hidden), required: lf_bool(link.Required) };
      }),
      formatter: formatter.length <= LF_MAX_FORMATTER ? formatter : ""
    };
  }
  // the forms as SharePoint renders them, for the default content type (ClientForms by content type name)
  var forms = null;
  var renderModes = null;
  var render = lf_object(answers.render);
  if (render !== null && contentType !== null) {
    var clientForms = lf_object(render.ClientForms) || {};
    var names = lf_object(render.ContentTypeIdToNameMap) || {};
    var ctName = lf_text(names[contentType.id], 255) || contentType.name;
    var formOf = function (mode) {
      var byType = lf_object(clientForms[mode]) || {};
      var entries = lf_array(byType[ctName]);
      return entries.filter(function (entry) {
        return lf_object(entry) !== null && LF_NAME.test(lf_text(entry.InternalName, 0)) && !lf_bool(entry.Hidden);
      }).slice(0, LF_MAX_FIELDS).map(function (entry) {
        return lf_text(entry.InternalName, 255);
      });
    };
    forms = { "new": formOf("New"), edit: formOf("Edit"), display: formOf("Display") };
    if (forms["new"].length === 0 && forms.edit.length === 0 && forms.display.length === 0) {
      forms = null;
    }
    // the condition to show a column, as the rendered form gives it, for a field whose own read did not
    ["Edit", "New", "Display"].forEach(function (mode) {
      lf_array((lf_object(clientForms[mode]) || {})[ctName]).forEach(function (entry) {
        var formula = lf_text(entry && entry.ClientValidationFormula, LF_MAX_TEXT);
        fields.forEach(function (field) {
          if (formula !== "" && field.showCondition === "" && field.name === lf_text(entry.InternalName, 255)) {
            field.showCondition = formula;
          }
        });
      });
    });
    // by the name of the content type (as SharePoint Online gives them), else by its id
    var renderModes0 = lf_object(render.FormRenderModes) || {};
    var modes = lf_object(renderModes0[ctName]) || lf_object(renderModes0[contentType.id]);
    if (modes !== null) {
      var typeOf = function (mode) {
        var entry = lf_object(modes[mode]);
        return entry === null || entry.RenderType === null || entry.RenderType === undefined ? null : Number(entry.RenderType);
      };
      renderModes = { "new": typeOf("New"), edit: typeOf("Edit"), display: typeOf("Display") };
    }
  }
  // the Power Apps form of the list: its app id, and its state for the default content type (0 none, 1 saved, 2 published)
  var customForm = null;
  var properties = lf_object(answers.properties) || {};
  var powerApps = lf_text(properties.PowerAppFormProperties || properties.powerAppFormProperties, 100000);
  if (powerApps !== "") {
    var parsed = null;
    try {
      parsed = JSON.parse(powerApps);
    }
    catch (e) {
      parsed = null;
    }
    var appId = parsed !== null ? lf_text(parsed.AppId, 100) : "";
    if (LF_GUID.test(appId)) {
      var states = lf_object(parsed.ContentTypeStates) || {};
      var state = null;
      Object.keys(states).forEach(function (id) {
        if (contentType !== null && contentType.id.toUpperCase().indexOf(id.toUpperCase()) === 0 && state === null) {
          state = Number(states[id]);
        }
      });
      customForm = { kind: "powerapps", appId: appId.toLowerCase(), state: state };
    }
  }
  var listValidation = lf_listValidation(lf_object(answers.listSchema) !== null ? answers.listSchema.SchemaXml : null);
  var problems = [];
  ["list", "listSchema", "contentTypes", "rootFolder", "properties", "render"].forEach(function (key) {
    if (answers[key] === null || answers[key] === undefined) {
      problems.push(key);
    }
  });
  return {
    list: {
      title: lf_text(listRaw.Title, 255),
      validationFormula: listValidation !== null ? listValidation.formula : lf_text(listRaw.ValidationFormula, LF_MAX_TEXT),
      validationMessage: lf_text(listRaw.ValidationMessage, 1024) || (listValidation !== null ? listValidation.message : ""),
      validationLocalized: listValidation === null && lf_text(listRaw.ValidationFormula, 0) !== "",
      enableAttachments: listRaw.EnableAttachments === undefined ? null : lf_bool(listRaw.EnableAttachments)
    },
    fields: fields,
    contentType: contentType,
    contentTypeCount: types.length,
    forms: forms,
    renderModes: renderModes,
    customForm: customForm,
    problems: problems
  };
}

// Reads the settings of the form of a list: the fields are needed (their read failing throws), every other read is
// optional.
function lf_read(siteUrl, listId, token) {
  var urls = lf_urls(siteUrl, listId);
  var optional = function (read) {
    try {
      return read();
    }
    catch (e) {
      return null;
    }
  };
  var answers = {
    fields: gs_restGetJson(urls.fields, token),
    list: optional(function () { return gs_restGetJson(urls.list, token); }),
    listSchema: optional(function () { return gs_restGetJson(urls.listSchema, token); }),
    contentTypes: optional(function () { return gs_restGetJson(urls.contentTypes, token); }),
    rootFolder: optional(function () { return gs_restGetJson(urls.rootFolder, token); }),
    properties: optional(function () { return gs_restGetJson(urls.properties, token); }),
    render: optional(function () { return lf_restPostJson(urls.render, token, lf_renderBody()); })
  };
  return lf_settings(answers);
}

// A POST of the REST API that reads (RenderListDataAsStream), its answer as JSON.
function lf_restPostJson(url, token, body) {
  var result = gs_httpRequest("POST", url, token, body, "application/json;odata=nometadata", "application/json;odata=nometadata", null);
  if (result.statusCode < 200 || result.statusCode >= 300) {
    throw gs_httpFailure("SharePoint request failed", result);
  }
  return gs_isBlank(result.body) ? {} : JSON.parse(result.body);
}
