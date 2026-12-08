import assert from 'node:assert/strict';
import test from 'node:test';
import { loadSaraminTemplate, saveSaraminTemplate } from '../src/lib/saraminTemplateStorage.js';

const mockOpen = (t, request) => {
  const original = Object.getOwnPropertyDescriptor(globalThis, 'indexedDB');
  Object.defineProperty(globalThis, 'indexedDB', {
    configurable: true,
    value: { open: () => request },
  });
  t.after(() => {
    if (original) Object.defineProperty(globalThis, 'indexedDB', original);
    else delete globalThis.indexedDB;
  });
  t.mock.timers.enable({ apis: ['setTimeout'] });
};

test('times out when the saved template cannot be opened and closes a late connection', async (t) => {
  const close = t.mock.fn();
  const transaction = t.mock.fn();
  const open = { result: { close, transaction } };
  mockOpen(t, open);

  const failed = assert.rejects(loadSaraminTemplate(), /timed out/);
  t.mock.timers.tick(2000);
  await failed;
  open.onsuccess();
  assert.equal(transaction.mock.callCount(), 0);
  assert.equal(close.mock.callCount(), 1);
});

test('aborts a stalled save and closes its connection', async (t) => {
  const abort = t.mock.fn();
  const close = t.mock.fn();
  const transaction = { abort, objectStore: () => ({ put: () => ({}) }) };
  const open = { result: { close, transaction: () => transaction } };
  mockOpen(t, open);

  const failed = assert.rejects(saveSaraminTemplate({}), /timed out/);
  open.onsuccess();
  t.mock.timers.tick(2000);
  await failed;
  assert.equal(abort.mock.callCount(), 1);
  assert.equal(close.mock.callCount(), 1);
});

test('loads a stored template without timing out on a completed transaction', async (t) => {
  const template = { parts: [] };
  const abort = t.mock.fn();
  const close = t.mock.fn();
  const transaction = { abort, objectStore: () => ({ get: () => ({ result: template }) }) };
  const open = { result: { close, transaction: () => transaction } };
  mockOpen(t, open);

  const loaded = loadSaraminTemplate();
  open.onsuccess();
  transaction.oncomplete();
  assert.equal(await loaded, template);
  t.mock.timers.tick(2000);
  assert.equal(abort.mock.callCount(), 0);
  assert.equal(close.mock.callCount(), 1);
});
