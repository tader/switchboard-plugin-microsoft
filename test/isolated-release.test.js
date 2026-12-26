import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import test from 'node:test';

const read = file => JSON.parse(readFileSync(new URL('../' + file, import.meta.url)));
const versions = read('.release-please-manifest.json');
const {packages} = read('release-please-config.json');
const helper = read('plugins/microsoft/plugin.json');
const products = helper.permissions.required[0].rules[0].webApi.app.products;

test('all isolated releases select a compatible Microsoft application', () => {
  // Before the first release PR all version fields are still owned by the legacy releases.
  const legacy = {
    onedrive:'1.4.0', microsoft:'1.5.0', 'outlook-calendar':'1.4.0', 'outlook-mail':'1.5.0',
    'microsoft-todo':'1.2.0', 'microsoft-authentication':'1.4.0', excel:'1.2.0', teams:'0.17.0',
    word:'1.1.0', powerpoint:'1.2.0', 'org-explorer':'1.1.0', sharepoint:'1.1.0',
  };
  const transitioning = Object.entries(legacy).every(([id,v]) => versions['plugins/'+id] === v);
  if (!transitioning) {
    assert.match(helper.version, /^2\./, 'The isolated application requires a breaking release');
    for (const [id,v] of Object.entries(legacy)) {
      assert.notEqual(versions['plugins/'+id], v, 'Missing isolated release for ' + id);
    }
  }
  for (const id of Object.keys(legacy)) {
    const path = 'plugins/' + id;
    const plugin = read(path + '/plugin.json');
    assert.equal(packages[path].component, id);
    assert.equal(packages[path]['include-component-in-tag'], true);
    assert.equal(plugin.version, versions[path], path);
    assert.equal(read(path + '/package.json').version, versions[path], path);
    const consumer = !['microsoft', 'microsoft-authentication', 'teams'].includes(id);
    assert.equal(products.includes(plugin.id), consumer, path);
    assert.deepEqual(plugin.dependencies ?? [], consumer ? ['microsoft'] : [], path);
    assert.deepEqual(plugin.dependencyVersions ?? {}, consumer ? {microsoft:'^2.0.0'} : {}, path);
  }
  assert.equal(read('plugins/teams/openapi/teams.json').info.version, versions['plugins/teams']);
});
