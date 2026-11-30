// node --test tests/powerapps-reads.test.cjs : the reads of Power Apps, Excel and Dataverse (js/powerapps_reads.js) with
// HTTP answered by fakes: the addresses built from checked names, what each answer keeps, the package downloaded from
// Azure blob storage only and without the token, the next page of Dataverse on its instance only.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const src = fs.readFileSync(path.join(__dirname, '..', 'js', 'powerapps_reads.js'), 'utf8');
const common = fs.readFileSync(path.join(__dirname, '..', 'js', 'sharepoint_graph_common.js'), 'utf8');
// the plain helpers of the common file (no Java): gs_isBlank, gs_safeString, gs_require, gs_encodePathSegment...
const helpers = ['gs_isBlank', 'gs_safeString', 'gs_defaultString', 'gs_parseInteger', 'gs_appendQueryParam', 'gs_httpFailure'].map((name) => {
  const start = common.indexOf('function ' + name + '(');
  const end = common.indexOf('\n}\n', start) + 3;
  return common.substring(start, end);
}).join('\n');

function load(answers) {
  const calls = [];
  const downloads = [];
  const env = {
    java: {
      lang: { IllegalArgumentException: class extends Error {} },
      net: { URI: class { constructor(u) { const p = new URL(u); this.p = p; } getScheme() { return this.p.protocol.replace(':', ''); } getHost() { return this.p.hostname; } getRawUserInfo() { return this.p.username ? this.p.username : null; } getPort() { return this.p.port === '' ? -1 : Number(this.p.port); } } }
    },
    gs_require: (name, value) => { if (value === null || value === undefined || String(value).trim() === '') { throw new Error('Missing required input: ' + name); } return String(value); },
    gs_encodePathSegment: (v) => encodeURIComponent(String(v)).replace(/'/g, '%27'),
    gs_httpRequest: (method, url, token, payload, contentType, accept, headers) => {
      calls.push({ url, token, headers });
      if (!(url in answers)) { return { statusCode: 404, body: '', retryAfter: '' }; }
      return { statusCode: 200, body: JSON.stringify(answers[url]) };
    },
    gs_downloadToTransferFile: (url, token, name, max) => { downloads.push({ url, token, name, max }); return { path: '/tmp/c8o-file-transfer/x/document.msapp', fileName: name, size: 10 }; },
    GS_MAX_FILE_BYTES: 52428800
  };
  const code = helpers.replace('function gs_require(', 'function gs_require_unused(') + '\n' + src +
    '\nreturn { pa_listEnvironments, pa_listApps, pa_appInfo, pa_downloadPackage, pa_workbookRows, pa_dataverseRows };';
  const api = new Function(...Object.keys(env), code)(...Object.values(env));
  return { api, calls, downloads };
}

const BAP = 'https://api.bap.microsoft.com/providers/Microsoft.BusinessAppPlatform';
const API = 'https://api.powerapps.com/providers/Microsoft.PowerApps';
const ENV = 'Default-72f988bf-86f1-41af-91ab-2d7cd011db47';
const APP = '3f1c7a6e-0b2d-4c3e-9f1a-2b3c4d5e6f70';
const filter = "%24filter=environment%20eq%20%27" + ENV + "%27";

test('environments: name, display name, default, instance; nothing else of the answer', () => {
  const { api, calls } = load({ [BAP + '/environments?api-version=2020-10-01']: { value: [{ name: ENV, id: '/x', properties: { displayName: 'Contoso (default)', isDefault: true, linkedEnvironmentMetadata: { instanceUrl: 'https://org1.crm4.dynamics.com/', resourceId: 'secretish' }, createdBy: { email: 'a@contoso.example' } } }] } });
  const envs = api.pa_listEnvironments('T');
  assert.deepEqual(envs, [{ name: ENV, properties: { displayName: 'Contoso (default)', isDefault: true, linkedEnvironmentMetadata: { instanceUrl: 'https://org1.crm4.dynamics.com/' } } }]);
  assert.equal(calls[0].token, 'T');
});

test('apps of an environment: filtered by it, next pages on the Power Apps API only, forms of lists kept', () => {
  const first = API + '/apps?api-version=2016-11-01&$top=250&$filter=' + filter.replace('%24filter=', '');
  const { api, calls } = load({
    [first]: { value: [{ name: APP, properties: { displayName: 'Tasks', appType: 'ClassicCanvasApp', lastModifiedTime: '2026-11-20T10:00:00Z', owner: { displayName: 'Alice' }, appUris: { documentUri: { value: 'https://pafeblobprodam.blob.core.windows.net/x?sig=s' } } } }], nextLink: 'https://evil.example/next' }
  });
  const apps = api.pa_listApps('T', ENV, '3');
  assert.equal(calls.length, 1, 'a next link of another host is never followed');
  assert.equal(apps[0].name, APP);
  assert.equal(JSON.stringify(apps).includes('blob.core.windows.net'), false, 'the address of the package is not answered');
  assert.throws(() => api.pa_listApps('T', "x' or 1 eq 1", '1'), /Invalid environment/);
});

test('one app: its connections by name, never the address of its package', () => {
  const url = API + '/apps/' + APP + '?api-version=2016-11-01&$filter=' + filter.replace('%24filter=', '');
  const { api } = load({ [url]: { name: APP, properties: { displayName: 'Tasks', embeddedApp: { type: 'SharepointFormApp', siteId: 'https://contoso.sharepoint.com/sites/x', listId: 'L' },
    appUris: { documentUri: { value: 'https://pafeblobprodam.blob.core.windows.net/x?sig=s' } }, connectionReferences: { 'a1': { id: '/providers/microsoft.powerapps/apis/shared_sharepointonline', displayName: 'SharePoint', dataSources: ['Tasks'], connectionString: 'secret' } } } } });
  const app = api.pa_appInfo('T', ENV, APP.toUpperCase());
  assert.deepEqual(app.properties.connections, [{ id: '/providers/microsoft.powerapps/apis/shared_sharepointonline', displayName: 'SharePoint', dataSources: ['Tasks'] }]);
  assert.equal(app.properties.embeddedApp.type, 'SharepointFormApp');
  assert.equal(JSON.stringify(app).includes('secret') || JSON.stringify(app).includes('sig='), false);
  assert.throws(() => api.pa_appInfo('T', ENV, 'not-a-guid'), /Invalid appName/);
});

test('the package: from Azure blob storage only, https, downloaded without the token', () => {
  const url = API + '/apps/' + APP + '?api-version=2016-11-01&$filter=' + filter.replace('%24filter=', '');
  const blob = 'https://pafeblobprodam-secondary.blob.core.windows.net/c/document.msapp?sv=1&sig=s';
  const ok = load({ [url]: { properties: { appUris: { documentUri: { value: 'https://pafeblobprodam.blob.core.windows.net/c/document.msapp?sig=x', readonlyValue: blob } } } } });
  ok.api.pa_downloadPackage('T', ENV, APP, 1000);
  assert.deepEqual(ok.downloads, [{ url: blob, token: '', name: 'document.msapp', max: 1000 }]);
  for (const bad of ['http://pafeblobprodam.blob.core.windows.net/c/d.msapp', 'https://evil.example/d.msapp', 'https://user@pafeblobprodam.blob.core.windows.net/c', 'https://pafeblobprodam.blob.core.windows.net.evil.example/c', 'https://pafeblobprodam.blob.core.windows.net:8443/c', 'file:///etc/passwd']) {
    const refused = load({ [url]: { properties: { appUris: { documentUri: { value: bad } } } } });
    assert.throws(() => refused.api.pa_downloadPackage('T', ENV, APP, 1000), /no package/, bad);
    assert.equal(refused.downloads.length, 0);
  }
});

test('an app by its name alone (the form of a SharePoint list): no environment filter, the environment it answers kept', () => {
  const url = API + '/apps/' + APP + '?api-version=2016-11-01';
  const blob = 'https://pafeblobprodam.blob.core.windows.net/c/document.msapp?sv=1&sig=s';
  const { api, calls, downloads } = load({ [url]: { name: APP, properties: { displayName: 'Demandes form', environment: { name: ENV, id: '/x' },
    embeddedApp: { type: 'SharepointFormApp', siteId: 'https://contoso.sharepoint.com/sites/x', listId: 'L' }, appUris: { documentUri: { readonlyValue: blob } } } } });
  for (const none of [null, undefined, '', '  ']) {
    assert.equal(api.pa_appInfo('T', none, APP).properties.environment.name, ENV);
  }
  assert.deepEqual(calls.map(c => c.url), [url, url, url, url]);
  api.pa_downloadPackage('T', '', APP, 1000);
  assert.deepEqual(downloads, [{ url: blob, token: '', name: 'document.msapp', max: 1000 }]);
  assert.throws(() => api.pa_appInfo('T', "x' or 1 eq 1", APP), /Invalid environment/);
});

test('Excel: the header row and a page of rows of a table, checked names', () => {
  const base = 'https://graph.microsoft.com/v1.0/drives/b!abc/items/01XYZ/workbook/tables/Table1';
  const { api } = load({ [base + '/headerRowRange?$select=values']: { values: [['Name', 'Price']] }, [base + '/rows?$top=200&$skip=400']: { value: [{ index: 0, values: [['Pen', 2]] }] } });
  assert.deepEqual(api.pa_workbookRows('G', 'b!abc', '01XYZ', 'Table1', '200', '400'), { headers: ['Name', 'Price'], rows: [{ values: [['Pen', 2]] }] });
  assert.throws(() => api.pa_workbookRows('G', '../x', '01XYZ', 'Table1', '200', '0'), /Invalid/);
});

test('Dataverse: its instance only, the columns checked, the next page on the same instance only', () => {
  const instance = 'https://org1.crm4.dynamics.com';
  const first = instance + '/api/data/v9.2/accounts?$select=name,revenue';
  const { api, calls } = load({ [first]: { value: [{ name: 'A' }], '@odata.nextLink': instance + '/api/data/v9.2/accounts?$select=name&$skiptoken=abc' } });
  const page = api.pa_dataverseRows('D', instance + '/', 'accounts', 'name,revenue,bad col', '200', '');
  assert.equal(page.nextLink, instance + '/api/data/v9.2/accounts?$select=name&$skiptoken=abc');
  assert.match(calls[0].headers.Prefer, /odata\.maxpagesize=200/);
  const other = load({ [first]: { value: [], '@odata.nextLink': 'https://evil.example/api/data/v9.2/accounts' } });
  assert.equal(other.api.pa_dataverseRows('D', instance, 'accounts', 'name,revenue', '200', '').nextLink, null);
  for (const bad of ['http://org1.crm4.dynamics.com', 'https://org1.crm4.dynamics.com.evil.example', 'https://evil.example']) {
    assert.throws(() => api.pa_dataverseRows('D', bad, 'accounts', '', '200', ''), /Invalid instanceUrl/, bad);
  }
  assert.throws(() => api.pa_dataverseRows('D', instance, 'accounts?$top=1', '', '200', ''), /Invalid/);
});

test('the sequences of the reads are declared in c8oProject.yaml (a file not listed there is not loaded)', () => {
  const project = fs.readFileSync(path.join(__dirname, '..', 'c8oProject.yaml'), 'utf8');
  for (const name of ['PowerAppsListEnvironments', 'PowerAppsListApps', 'PowerAppsGetApp', 'PowerAppsDownloadPackage', 'WorkbookTableRows', 'DataverseListRows']) {
    assert.ok(fs.existsSync(path.join(__dirname, '..', '_c8oProject', 'sequences', name + '.yaml')), name);
    assert.ok(project.includes('↓' + name + ' [sequences.GenericSequence]: 🗏 sequences/' + name + '.yaml'), name);
  }
});
