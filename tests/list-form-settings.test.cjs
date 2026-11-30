// node --test tests/ : js/sharepoint_list_forms.js (ListGetFormSettings) with the REST API of SharePoint answered by
// fixtures (no Java, no network): the reads made, the settings of the form of a list as they come back, a read refused.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const SITE = 'https://contoso.sharepoint.com/sites/support';
const LIST = 'a2769934-7f55-468c-83fd-9ba12dc1d7cc';
const CT = '0x0100A1B2C3D4E5F60718293A4B5C6D7E8F90';
const fixture = (name) => JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures', 'list-forms', name), 'utf8'));
const plain = (value) => JSON.parse(JSON.stringify(value));
const deep = (actual, expected, message) => assert.deepEqual(plain(actual), plain(expected), message);

// the library loaded with the helpers of sharepoint_graph_common.js it uses, SharePoint answered by a map of URLs
function load(answers) {
  const calls = [];
  const context = {
    calls,
    java: { lang: { IllegalArgumentException: Error } },
    gs_isBlank: (v) => v === null || v === undefined || String(v).trim().length === 0,
    gs_require: (n, v) => { if (v === null || v === undefined || String(v).trim() === '') { throw new Error(n + ' is required'); } return String(v); },
    gs_httpFailure: (message, r) => { const e = new Error(message); e.httpStatus = r.statusCode; return e; },
    gs_restGetJson: (url, token) => {
      calls.push(['GET', url, token]);
      if (!(url in answers)) { const e = new Error('404 ' + url); e.httpStatus = 404; throw e; }
      return JSON.parse(JSON.stringify(answers[url]));
    },
    gs_httpRequest: (method, url, token, body, contentType, accept) => {
      calls.push([method, url, token, body, contentType, accept]);
      return url in answers ? { statusCode: 200, body: JSON.stringify(answers[url]) } : { statusCode: 403, body: '' };
    }
  };
  vm.createContext(context);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'js', 'sharepoint_list_forms.js'), 'utf8'), context);
  return context;
}
const base = `${SITE}/_api/web/lists(guid'${LIST}')`;
const URLS = {
  list: `${base}?$select=Title,ValidationFormula,ValidationMessage,EnableAttachments`,
  listSchema: `${base}?$select=SchemaXml`,
  fields: `${base}/fields?$filter=Hidden%20eq%20false&$top=500`,
  contentTypes: `${base}/contenttypes?$select=StringId,Name,Hidden,ClientFormCustomFormatter,FieldLinks/Name,FieldLinks/Hidden,FieldLinks/Required&$expand=FieldLinks`,
  rootFolder: `${base}/RootFolder?$select=ContentTypeOrder,UniqueContentTypeOrder`,
  properties: `${base}/RootFolder/Properties`,
  render: `${base}/RenderListDataAsStream`
};
const ALL = {
  [URLS.list]: fixture('demandes-list.json'),
  [URLS.listSchema]: { SchemaXml: '<List Title="Demandes"><Fields><Field Name="X"><Validation>=1</Validation></Field></Fields><Validation Message="La date de r&#233;solution suit la date d&apos;ouverture.">=DemDateResolution&gt;=DemDateOuverture</Validation></List>' },
  [URLS.fields]: fixture('demandes-fields.json'),
  [URLS.contentTypes]: fixture('demandes-contenttypes.json'),
  [URLS.rootFolder]: fixture('demandes-rootfolder.json'),
  [URLS.properties]: fixture('demandes-properties.json'),
  [URLS.render]: fixture('demandes-render.json')
};

test('the reads of the settings of the form: the list by its id, the validation of the list selected by name, one POST that reads', () => {
  const lib = load(ALL);
  lib.lf_read(SITE, '{' + LIST.toUpperCase() + '}', 'tok');
  assert.deepEqual(lib.calls.map((c) => c[0] + ' ' + c[1]), ['GET ' + URLS.fields, 'GET ' + URLS.list, 'GET ' + URLS.listSchema, 'GET ' + URLS.contentTypes,
    'GET ' + URLS.rootFolder, 'GET ' + URLS.properties, 'POST ' + URLS.render]);
  assert.ok(lib.calls.every((c) => c[2] === 'tok'));
  const post = lib.calls[6];
  assert.deepEqual(JSON.parse(post[3]), { parameters: { RenderOptions: 64, ViewXml: '<View><ViewFields><FieldRef Name="ID"/></ViewFields><RowLimit>1</RowLimit></View>', AddRequiredFields: false } });
  assert.equal(post[4], 'application/json;odata=nometadata');
  for (const bad of ["x') or 1 eq 1 or ('", '../lists', '', null]) {
    assert.throws(() => lib.lf_read(SITE, bad, 'tok'), /listId/, String(bad));
  }
});

test('the fields: required, defaults (a formula from the schema), validations, the condition to show them, bounds and form flags', () => {
  const settings = plain(load(ALL).lf_read(SITE, LIST, 'tok'));
  const byName = Object.fromEntries(settings.fields.map((f) => [f.name, f]));
  assert.deepEqual(Object.keys(byName), ['Title', 'DemStatut', 'DemResolution', 'DemDateOuverture', 'DemEcheance', 'DemCout', 'DemUtilisateurs', 'DemCode', 'DemUrgent', 'DemNiveau', 'Attachments'],
    'hidden fields and invalid names left out');
  assert.equal(byName.Title.required, true);
  assert.equal(byName.DemStatut.defaultValue, 'Nouveau');
  assert.equal(byName.DemDateOuverture.defaultValue, '[today]');
  assert.equal(byName.DemEcheance.defaultFormula, '=[Today]+7', 'read in the SchemaXml');
  assert.equal(byName.DemCout.validationFormula, '=[Coût estimé]>=0');
  assert.equal(byName.DemCout.validationMessage, 'Le coût ne peut pas être négatif.');
  assert.equal(byName.DemCode.validationFormula, '=OR(ISBLANK([Code]),LEN([Code])=11)', 'read in the SchemaXml, entities decoded');
  assert.equal(byName.DemCode.validationMessage, '11 caractères');
  assert.equal(byName.DemResolution.showCondition, "=if([$DemStatut] == 'Résolu' || [$DemStatut] == 'Fermé', 'true', 'false')");
  assert.equal(byName.DemResolution.showInNewForm, false);
  assert.equal(byName.DemResolution.showInEditForm, null);
  assert.equal(byName.DemCout.minimumValue, null, 'the extremes of a double are no bounds');
  assert.equal(byName.DemUtilisateurs.minimumValue, 0);
  assert.equal(byName.DemUtilisateurs.maximumValue, 10000);
  assert.equal(byName.DemCode.maxLength, 11);
  assert.equal(byName.DemCode.enforceUniqueValues, true);
  assert.equal(byName.DemNiveau.readOnly, true);
});

test('the default content type, its field links and formatting; the forms as rendered; the validation of the list; the Power Apps form', () => {
  const settings = plain(load(ALL).lf_read(SITE, LIST, 'tok'));
  assert.equal(settings.contentType.id, CT);
  assert.equal(settings.contentType.name, 'Élément');
  assert.equal(settings.contentTypeCount, 1, 'the folder and the hidden content types are not counted');
  assert.deepEqual(settings.contentType.fieldLinks.slice(0, 3), [{ name: 'ContentType', hidden: false, required: false }, { name: 'Title', hidden: false, required: true }, { name: 'DemStatut', hidden: false, required: false }]);
  assert.equal(JSON.parse(settings.contentType.formatter).footerJSONFormatter.style.padding, '8px');
  assert.deepEqual(settings.forms.new, ['Title', 'DemStatut', 'DemDateOuverture', 'DemEcheance', 'DemCout', 'DemUtilisateurs', 'DemCode', 'DemUrgent', 'Attachments']);
  assert.deepEqual(settings.forms.edit.slice(-4), ['DemUrgent', 'DemResolution', 'DemNiveau', 'Attachments'], 'a hidden field is not in a form');
  assert.deepEqual(settings.renderModes, { new: 3, edit: 3, display: 3 });
  // the validation of the list as SharePoint keeps it (its schema), not as the site shows it
  assert.deepEqual(settings.list, { title: 'Demandes', validationFormula: '=DemDateResolution>=DemDateOuverture',
    validationMessage: "La date de résolution suit la date d'ouverture.", validationLocalized: false, enableAttachments: true });
  assert.deepEqual(settings.customForm, { kind: 'powerapps', appId: '4c00d9b6-642f-4785-86b1-38728655b96f', state: 2 });
  assert.deepEqual(settings.problems, []);
});

test('the default content type is the first of the order of the root folder; a list without a Power Apps form has none', () => {
  const types = fixture('demandes-contenttypes.json');
  types.value.push({ StringId: '0x0100BBBB', Name: 'Incident', Hidden: false, ClientFormCustomFormatter: '', FieldLinks: [{ Name: 'Title', Hidden: false, Required: true }] });
  const settings = plain(load({ ...ALL, [URLS.contentTypes]: types, [URLS.rootFolder]: { UniqueContentTypeOrder: [{ StringValue: '0x0100BBBB' }], ContentTypeOrder: [] },
    [URLS.properties]: { vti_x005f_listtitle: 'Demandes' } }).lf_read(SITE, LIST, 'tok'));
  assert.equal(settings.contentType.name, 'Incident');
  assert.equal(settings.contentTypeCount, 2);
  assert.equal(settings.forms, null, 'no rendered form of that content type');
  assert.equal(settings.customForm, null);
});

test('a read refused leaves its part empty and is named; the fields are needed', () => {
  const partial = { [URLS.fields]: ALL[URLS.fields] };
  const settings = plain(load(partial).lf_read(SITE, LIST, 'tok'));
  assert.equal(settings.fields.length, 11);
  assert.equal(settings.contentType, null);
  assert.equal(settings.forms, null);
  assert.deepEqual(settings.problems, ['list', 'listSchema', 'contentTypes', 'rootFolder', 'properties', 'render']);
  assert.throws(() => load({}).lf_read(SITE, LIST, 'tok'), /404/);
  // a PowerAppFormProperties that is not one: no form
  const broken = plain(load({ ...ALL, [URLS.properties]: { PowerAppFormProperties: '{"AppId":"<script>"}' } }).lf_read(SITE, LIST, 'tok'));
  assert.equal(broken.customForm, null);
});

// Answers of a real SharePoint Online list (a test list of a French site, 2026-11-30; host replaced by contoso): the
// formulas of the validations come back in the language of the site (=OU(ESTVIDE(Code);NBCAR(Code)=11)) through
// ValidationFormula, as SharePoint keeps them in SchemaXml (=OR(ISBLANK(FcCode),LEN(FcCode)=11)); the render modes by the
// name of the content type; no Display form in ClientForms.
const real = (name) => fixture('real/' + name);
const REAL = {
  [URLS.list]: real('list.json'),
  [`${base}?$select=SchemaXml`]: real('list-schema.json'),
  [URLS.fields]: real('fields.json'),
  [URLS.contentTypes]: real('contenttypes.json'),
  [URLS.rootFolder]: real('rootfolder.json'),
  [URLS.properties]: real('properties.json'),
  [URLS.render]: real('render.json')
};

test('a real list: the formulas as SharePoint keeps them, whatever the language of the site', () => {
  const settings = plain(load(REAL).lf_read(SITE, LIST, 'tok'));
  const byName = Object.fromEntries(settings.fields.map((f) => [f.name, f]));
  assert.equal(byName.FcCode.validationFormula, '=OR(ISBLANK(FcCode),LEN(FcCode)=11)');
  assert.equal(byName.FcCode.validationLocalized, false);
  assert.equal(byName.FcCout.validationFormula, '=FcCout>=0');
  assert.equal(byName.FcCout.validationMessage, 'Le coût ne peut pas être négatif.');
  assert.equal(byName.FcEcheance.defaultFormula, '=Today+7');
  assert.equal(byName.FcDateOuverture.defaultValue, '[today]');
  assert.equal(byName.FcUrgent.showCondition, "=if([$FcCout] > 1000, 'true', 'false')");
  assert.equal(byName.FcDateResolution.showInNewForm, false);
  deep(settings.list, { title: 'Formulaire C8Oforms', validationFormula: '=OR(ISBLANK(FcDateResolution),FcDateResolution>=FcDateOuverture)',
    validationMessage: "La date de résolution suit la date d'ouverture.", validationLocalized: false, enableAttachments: true });
  assert.equal(settings.contentType.name, 'Élément');
  deep(settings.forms.new, ['Title', 'FcCategorie', 'FcStatut', 'FcDateOuverture', 'FcEcheance', 'FcCout', 'FcUtilisateurs', 'FcUrgent', 'FcCode', 'FcResolution', 'Attachments']);
  deep(settings.forms.edit.slice(-2), ['FcDateResolution', 'Attachments']);
  deep(settings.forms.display, []);
  deep(settings.renderModes, { new: 2, edit: 2, display: 2 }, 'by the name of the content type');
  assert.equal(settings.customForm, null);
  deep(settings.problems, []);
  // the schema of the list not read: its validation as the site shows it, said so
  const localized = plain(load({ ...REAL, [`${base}?$select=SchemaXml`]: undefined }).lf_read(SITE, LIST, 'tok'));
  assert.equal(localized.list.validationFormula, "=OU(ESTVIDE([Date de résolution]);[Date de résolution]>=[Date d'ouverture])");
  assert.equal(localized.list.validationLocalized, true);
  deep(localized.problems, ['listSchema']);
});
