import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawnSync } from 'node:child_process';

const moduleUrl = new URL('../bindingStore.js', import.meta.url).href;
const script = `
  import { bindingsPath, loadBindings, upsertBinding, saveAgentThread, persistAgentProviderState } from ${JSON.stringify(moduleUrl)};
  import { createStore } from ${JSON.stringify(new URL('../sessionStore.js', import.meta.url).href)};
  const store = createStore(); await loadBindings(store);
  const session = { sessionId: 'fake', documentKey: '/synthetic/doc', host: 'et', documentName: 'fake' };
  await upsertBinding(store, session, { threadId: 'synthetic' });
  saveAgentThread(store, session, 'deepseek', { threadId: 'synthetic' });
  await persistAgentProviderState(store);
  console.log(bindingsPath);
`;

// 夹具根目录必须用环境变量注入：Windows 上 os.homedir() 读的是 USERPROFILE 而不是 HOME，
// 且默认运行时根目录落在 %LOCALAPPDATA% 下；macOS / Linux 只看 HOME，LOCALAPPDATA 无害。
function envForRoot(root, extra = {}) {
  const env = { ...process.env, HOME: root, USERPROFILE: root, LOCALAPPDATA: root, ...extra };
  for (const key of ['WPS_CONNECTOR_RUNTIME_ROOT', 'WPS_CONNECTOR_BINDINGS_PATH', 'WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH']) delete env[key];
  return env;
}

// 各平台的默认运行时根目录（相对夹具根）。Windows 是 <root>/connector-suite-dsh/runtime，
// macOS / Linux 是 <root>/.local/share/connector-suite-dsh/runtime。
const runtimeSegments = process.platform === 'win32'
  ? ['connector-suite-dsh', 'runtime']
  : ['.local/share/connector-suite-dsh/runtime'];

test('default files are isolated from old bridge without migration or deletion', async () => {
  const root = await mkdtemp(join(tmpdir(), 'cs-state-isolation-'));
  try {
    const old = join(root, '.local/share/wps-connector/runtime');
    await mkdir(old, { recursive: true });
    const paths = ['project-bindings.local.json', 'agent-provider-state.local.json'];
    for (const file of paths) await writeFile(join(old, file), `sentinel:${file}`);
    const env = envForRoot(root);
    const child = spawnSync(process.execPath, ['--input-type=module', '-e', script], { env, encoding: 'utf8' });
    assert.equal(child.status, 0, child.stderr);
    const runtime = join(root, ...runtimeSegments);
    assert.equal(child.stdout.trim(), join(runtime, 'project-bindings.local.json'));
    for (const file of paths) {
      assert.equal(await readFile(join(old, file), 'utf8'), `sentinel:${file}`);
      assert.match(await readFile(join(runtime, file), 'utf8'), /synthetic/);
    }
  } finally { await rm(root, { recursive: true, force: true }); }
});

test('explicit environment overrides remain supported', async () => {
  const root = await mkdtemp(join(tmpdir(), 'cs-state-override-'));
  try {
    const env = { ...process.env, HOME: root, USERPROFILE: root, LOCALAPPDATA: root, WPS_CONNECTOR_RUNTIME_ROOT: join(root, 'runtime'), WPS_CONNECTOR_BINDINGS_PATH: join(root, 'custom', 'bindings.json'), WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH: join(root, 'custom', 'agent.json') };
    const child = spawnSync(process.execPath, ['--input-type=module', '-e', script], { env, encoding: 'utf8' });
    assert.equal(child.status, 0, child.stderr);
    assert.equal(child.stdout.trim(), env.WPS_CONNECTOR_BINDINGS_PATH);
    assert.match(await readFile(env.WPS_CONNECTOR_AGENT_PROVIDER_STATE_PATH, 'utf8'), /synthetic/);
  } finally { await rm(root, { recursive: true, force: true }); }
});
