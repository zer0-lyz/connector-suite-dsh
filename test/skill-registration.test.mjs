import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { registerBundledSkills } from '../skillRegistration.js';

const names = ['connector-suite-dsh', 'connector-suite-dsh-wps', 'connector-suite-dsh-office'];

test('registers distinct bundled skills and disposes every registration', () => {
  const registry = new Map();
  const ctx = { skills: { register(skill) {
    assert.ok(!registry.has(skill.name));
    registry.set(skill.name, skill);
    return () => registry.delete(skill.name);
  } } };
  const dispose = registerBundledSkills(ctx);
  assert.deepEqual([...registry.keys()], names);
  for (const skill of registry.values()) {
    assert.equal(skill.source, 'bundled');
    assert.equal(skill.resourceBase.kind, 'directory');
    assert.ok(skill.path.startsWith(skill.resourceBase.path));
    assert.ok(skill.description && skill.content.trim());
    assert.doesNotMatch(skill.content, /^---/);
    assert.ok(readFileSync(skill.path, 'utf8').includes(skill.content.trim()));
  }
  dispose();
  assert.equal(registry.size, 0);
});

test('registration failure rolls back earlier skills', () => {
  const registry = new Map();
  const ctx = { skills: { register(skill) {
    if (skill.name === names[1]) throw new Error('registration failed');
    registry.set(skill.name, skill);
    return () => registry.delete(skill.name);
  } } };
  assert.throws(() => registerBundledSkills(ctx), /registration failed/);
  assert.equal(registry.size, 0);
});
