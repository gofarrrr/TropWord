/**
 * R4h C: akapity naglowkow, stopek i przypisow sa kotwicami widocznymi w inspect_document (pole storyAnchors, z nazwa czesci),
 * tylko do odczytu. Propozycja edycji, wstawienia akapitu lub komentarza w takiej kotwicy jest odrzucana zdaniem, ktore nazywa
 * czesc i mowi, czego silnik nie robi; dokument sie nie zmienia. Kotwice tresci glownej (anchors) zostaja bez zmian.
 */
import test from 'node:test';
import assert from 'node:assert/strict';
import { ENGINES, call, inspect, openCase } from './helpers';

interface Story { anchorId: string; partName: string; kind: string; locationLabel: string; visibleText: string }

for (const engine of ENGINES) {
  test(`[${engine}] R4h C inspect_document lists the paragraphs of the header, the footer and the notes with their part, apart from the anchors of the main text`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const snapshot = await inspect(c) as unknown as { anchors: Array<{ anchorId: string }>; storyAnchors?: Story[] };
    const stories = snapshot.storyAnchors ?? [];
    const header = stories.find((anchor) => anchor.kind === 'header');
    const footer = stories.find((anchor) => anchor.kind === 'footer');
    const note = stories.find((anchor) => anchor.kind === 'footnote');
    assert.ok(header && footer && note, JSON.stringify(stories));
    assert.equal(header.partName, 'word/header1.xml');
    assert.equal(header.locationLabel, 'Nagłówek 1');
    assert.equal(footer.partName, 'word/footer1.xml');
    assert.equal(note.partName, 'word/footnotes.xml');
    assert.match(note.anchorId, /^footnotes_n\d+_p_001$/);
    for (const anchor of stories) assert.equal(snapshot.anchors.some((main) => main.anchorId === anchor.anchorId), false, 'the anchors of the main text do not hold them');
  });

  test(`[${engine}] R4h C a proposal on an anchor in a header, a footer or a note is refused with the part named, and the document does not change`, async (t) => {
    const c = await openCase(engine, 'umowa-lo');
    t.after(c.cleanup);
    const snapshot = await inspect(c) as unknown as { docRevision: number; storyAnchors: Story[] };
    const header = snapshot.storyAnchors.find((anchor) => anchor.kind === 'header')!;
    const footer = snapshot.storyAnchors.find((anchor) => anchor.kind === 'footer')!;
    const note = snapshot.storyAnchors.find((anchor) => anchor.kind === 'footnote')!;
    const word = (anchor: Story) => anchor.visibleText.split(/\s+/).find((part) => part.length > 2) ?? anchor.visibleText;

    const edit = await call(c, 'propose_edit', { anchorId: header.anchorId, oldText: word(header), newText: 'Zmieniony', reason: 'Test.' });
    assert.equal(edit.status, 'rejected');
    assert.match(edit.reason ?? '', /Nagłówek 1 \(część word\/header1\.xml\)/);
    assert.match(edit.reason ?? '', /czyta tekst tej części \(inspect_document, pole storyAnchors\), ale nie zapisuje w niej zmian/);

    const insert = await call(c, 'propose_insert_paragraph', { anchorId: footer.anchorId, position: 'after', text: 'Nowy akapit.', reason: 'Test.' });
    assert.equal(insert.status, 'rejected');
    assert.match(insert.reason ?? '', /Stopka 1 \(część word\/footer1\.xml\)/);

    const headerComment = await call(c, 'propose_comment', { anchorId: header.anchorId, quote: word(header), body: 'Uwaga.', category: 'drafting' });
    assert.equal(headerComment.status, 'rejected');
    assert.match(headerComment.reason ?? '', /Word nie przyjmuje komentarzy w nagłówkach i stopkach/);

    const noteComment = await call(c, 'propose_comment', { anchorId: note.anchorId, quote: word(note), body: 'Uwaga.', category: 'drafting' });
    assert.equal(noteComment.status, 'rejected');
    assert.match(noteComment.reason ?? '', /nie wstawia komentarzy do przypisów/);

    const after = await inspect(c) as unknown as { docRevision: number };
    assert.equal(after.docRevision, snapshot.docRevision, 'the document did not change');
  });
}
