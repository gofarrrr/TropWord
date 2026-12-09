/** R4j C: the panel shows a mark "internal" whose comment is not in the file, with the start of the comment and a control that takes it off. */
import test from 'node:test';
import assert from 'node:assert/strict';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { InspectorPanel } from '../components/InspectorPanel';

const noop = () => undefined;

test('R4j C the panel lists a lost internal mark with its start and the control to take it off', () => {
  const html = renderToStaticMarkup(createElement(InspectorPanel, {
    trackedChanges: [], comments: [], audit: null, activeTab: 'changes', activeChangeId: null, isAuditing: false,
    onChangeTab: noop, onJumpToAnchor: noop, onAcceptChange: noop, onRejectChange: noop, onAcceptAllAi: noop, onRunAudit: noop, onResolveComment: noop,
    onSetCommentInternal: noop, lawyerAuthor: 'r.pr. Jan Kowalski',
    lostInternalMarks: [{ stableId: 'cm_1', preview: 'Prywatna notatka' }],
  } as never));
  assert.ok(html.includes('id="lost-internal-marks"'));
  assert.ok(html.includes('„Prywatna notatka”'));
  assert.ok(html.includes('Zdejmij oznaczenie'));
  assert.ok(html.includes('Eksport dla drugiej strony jest zablokowany'));
});
