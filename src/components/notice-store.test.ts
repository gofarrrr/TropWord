import assert from 'node:assert/strict';
import test from 'node:test';
import {
  dismissNotice,
  dismissNoticeIf,
  getNoticeSnapshot,
  pushNotice,
  resetNoticeStoreForTests,
  subscribeNotice,
} from '../app/notice-store';

test('pushNotice publishes to subscribers and dismissNotice clears it', () => {
  resetNoticeStoreForTests();
  let calls = 0;
  const off = subscribeNotice(() => { calls += 1; });
  pushNotice('Zapisano', 'info');
  assert.equal(getNoticeSnapshot()?.message, 'Zapisano');
  assert.equal(getNoticeSnapshot()?.kind, 'info');
  dismissNotice();
  assert.equal(getNoticeSnapshot(), null);
  assert.equal(calls, 2);
  off();
  pushNotice('x', 'error');
  assert.equal(calls, 2);
  dismissNotice();
});

test('dismissNoticeIf only clears matching notices', () => {
  resetNoticeStoreForTests();
  pushNotice('błąd', 'error');
  dismissNoticeIf((n) => n.kind === 'info');
  assert.equal(getNoticeSnapshot()?.message, 'błąd');
  dismissNoticeIf((n) => n.kind === 'error');
  assert.equal(getNoticeSnapshot(), null);
});

test('auto-dismisses after 3500ms (info) and 7000ms (error)', async (t) => {
  resetNoticeStoreForTests();
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'] });
  pushNotice('i', 'info');
  t.mock.timers.tick(3499);
  assert.ok(getNoticeSnapshot());
  t.mock.timers.tick(1);
  assert.equal(getNoticeSnapshot(), null);
  t.mock.timers.tick(1);
  pushNotice('e', 'error');
  t.mock.timers.tick(6999);
  assert.ok(getNoticeSnapshot());
  t.mock.timers.tick(1);
  assert.equal(getNoticeSnapshot(), null);
});
