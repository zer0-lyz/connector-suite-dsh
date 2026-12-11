import test from 'node:test';
import assert from 'node:assert/strict';
import { checkWpsRegistrationTarget, registerSetupTools } from '../setupTool.js';
import { handlePaneFetch } from '../paneRoutes.js';

const ready = { fixedPort: 40260 };
test('WPS registration accepts only the running listener URL', () => {
  assert.equal(checkWpsRegistrationTarget(ready).ok, true);
  assert.equal(checkWpsRegistrationTarget({ fixedPort: 45678 }, 'http://127.0.0.1:45678/').ok, true);
  for (const url of ['http://127.0.0.1:3891', 'http://localhost:40260', 'https://127.0.0.1:40260', 'http://127.0.0.1:40260/x', 'http://user@127.0.0.1:40260', 'http://127.0.0.1:40260/?x=1', 'not a URL']) {
    assert.equal(checkWpsRegistrationTarget(ready, url).code, 'WPS_REGISTRATION_TARGET_MISMATCH', url);
  }
  assert.equal(checkWpsRegistrationTarget({ fixedPortError: 'occupied' }).code, 'WPS_BRIDGE_NOT_READY');
});

test('both setup tools fail closed on target mismatch', async () => {
  const tools = new Map();
  registerSetupTools({ get: () => ({ register(tool) { tools.set(tool.name, tool); return () => {}; } }) }, ready, { wpsAddinUrl: 'http://127.0.0.1:3891' });
  for (const name of ['connector_suite_wps_setup', 'connector_suite_setup']) {
    const result = await tools.get(name).execute({});
    assert.equal(result.error.code, 'WPS_REGISTRATION_TARGET_MISMATCH');
  }
});

test('both panel setup routes reject writes but allow labelled previews', async () => {
  let writes = 0;
  const setup = { runSetup: async ({ dryRun }) => { if (!dryRun) writes++; return { ok: true }; },
    inspectSetup: async () => ({ wps: { registered: false }, office: [], certificate: {} }), loadManifestText: async () => '<manifest/>' };
  for (const path of ['wps-setup', 'setup']) {
    for (const dryRun of [false, true]) {
      const req = new Request(`http://localhost/api/connector/pane/${path}/run`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ dryRun }) });
      const res = await handlePaneFetch(req, { state: ready, config: { wpsAddinUrl: 'http://127.0.0.1:3891' }, setup });
      const body = await res.json();
      assert.equal(res.status, dryRun ? 200 : 409);
      assert.equal((dryRun ? body.wpsTargetWarning : body.error).code, 'WPS_REGISTRATION_TARGET_MISMATCH');
    }
  }
  assert.equal(writes, 0);
});
