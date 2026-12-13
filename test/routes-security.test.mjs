import test from 'node:test';
import assert from 'node:assert/strict';
import { handleConnectorFetch } from '../routes.js';

const route = (path, { method = 'GET', headers = {}, body } = {}) => handleConnectorFetch(
  new Request(`http://127.0.0.1${path}`, { method, headers, body }),
  { origin: null },
);

test('handshake refuses cross-site and untrusted Origin without disclosing token', async () => {
  for (const headers of [
    { 'sec-fetch-site': 'cross-site' },
    { origin: 'https://attacker.example', 'sec-fetch-site': 'same-site' },
  ]) {
    const response = await route('/api/handshake', { headers });
    assert.equal(response.status, 403);
    assert.equal((await response.json()).token, undefined);
  }
});

test('handshake stays compatible with official add-ins and origin-less native clients', async () => {
  for (const origin of ['http://127.0.0.1:3891', 'http://127.0.0.1:40260', 'https://localhost:40261', null]) {
    const response = await route('/api/handshake', { headers: origin ? { origin } : {} });
    assert.equal(response.status, 200);
    assert.equal(typeof (await response.json()).token, 'string');
  }
});

test('JSON request bodies are capped when content length is missing or understated', async () => {
  const overLimit = 'x'.repeat(1024 * 1024 + 1);
  const handshake = await route('/api/handshake');
  const { token } = await handshake.json();
  const response = await route('/api/echo', {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-connector-token': token },
    body: JSON.stringify({ data: overLimit }),
  });
  assert.equal(response.status, 413);
  assert.equal((await response.json()).error.code, 'BODY_TOO_LARGE');
});
