/**
 * R3l item 4 (Sol's review of R3k): after the lawyer's typing split the assistant's replacement "dwóch" → "trzech"
 * into "trz" and "ech", every part of the assistant can be accepted and rejected (panel and MCP decide the same way,
 * through the hub). Expected (the oracle): rejecting the assistant's parts leaves "dwóch" and the lawyer's "X";
 * accepting them leaves "trzXech".
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { decodeXmlBytes } from '../../src/core/xml-text';
import { ENGINES, LAWYER, call, inspect, openCase } from './helpers';

/** Reproduce commit: fails before the fix (todo, so the suite stays green). */
const REPRO: { todo?: string } = {};

for (const engine of ENGINES) {
  for (const action of ['accept', 'reject'] as const) {
    test(`[${engine}] R3l item 4: ${action} every assistant part of a replacement the lawyer typed inside`, REPRO, async (t) => {
      const c = await openCase(engine, 'umowa-lo');
      t.after(c.cleanup);
      const anchor = (await inspect(c)).anchors.find((a) => a.visibleText.includes('Umowę sporządzono'))!;
      assert.equal((await call(c, 'propose_edit', { anchorId: anchor.anchorId, oldText: 'dwóch', newText: 'trzech', reason: 'Trzy egzemplarze' })).status, 'applied');
      const wc = await c.hub.getWorkingCopy(c.docId);
      const zip = await JSZip.loadAsync(wc.bytes);
      const xml = decodeXmlBytes(await zip.file('word/document.xml')!.async('uint8array'), false);
      const typed = xml.replace(
        /(<w:ins\b[^>]*w:author="Asystent"[^>/]*>)([\s\S]*?)<w:t([^>]*)>trzech<\/w:t>([\s\S]*?)<\/w:ins>/,
        (_m, open: string, before: string, tAttrs: string, after: string) =>
          `${open}${before}<w:t${tAttrs}>trz</w:t>${after}</w:ins><w:ins w:id="9901" w:author="${LAWYER}" w:date="2026-12-04T10:00:00Z"><w:r><w:t>X</w:t></w:r></w:ins>${open.replace(/w:id="\d+"/, 'w:id="9902"')}<w:r><w:t>ech</w:t></w:r></w:ins>`,
      );
      zip.file('word/document.xml', typed);
      const saved = await c.hub.editorSave(c.docId, wc.docRevision, await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }));
      assert.equal(saved.status, 'applied', 'reason' in saved ? saved.reason : '');
      for (let guard = 0; guard < 6; guard++) {
        const pending = (await inspect(c)).trackedChanges.filter((change) => change.author === 'Asystent');
        if (pending.length === 0) break;
        const { result } = await c.hub.resolveChange(c.docId, pending[0].changeId, action);
        assert.equal(result.status, 'applied', `${action} ${pending[0].changeId} ("${pending[0].oldText}" → "${pending[0].newText}"): ${result.reason}`);
      }
      const after = await inspect(c);
      assert.equal(after.trackedChanges.filter((change) => change.author === 'Asystent').length, 0, 'every assistant part is decided');
      const text = after.anchors.find((a) => a.anchorId === anchor.anchorId)!.visibleText;
      assert.ok(text.includes(action === 'accept' ? 'trzXech' : 'dwóchX'), text);
    });
  }
}
