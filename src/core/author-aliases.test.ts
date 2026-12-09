import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildCleanExportAliasHint,
  canonicalPersonTokens,
  classifyAuthorAlias,
  detectAuthorAliasWarnings,
  foldAuthorDiacritics,
  isWordCraftApplication,
  isWordCraftDefaultAuthor,
} from './author-aliases';

test('R-WC5 detects known default editor aliases regardless of case, diacritics or spacing', () => {
  const defaultAliases = [
    'WordCraft User',
    '  wordcraft   user ',
    'Author',
    'AUTHOR',
    'Autor',
    'Microsoft Office User',
    'Word User',
    'User',
    'Użytkownik',
    'Uzytkownik',
    'Unknown Author',
  ];
  for (const alias of defaultAliases) {
    const result = classifyAuthorAlias(alias, 'r.pr. Anna Nowak');
    assert.ok(result, `expected default_alias classification for "${alias}"`);
    assert.equal(result.kind, 'default_alias', `expected default_alias for "${alias}"`);
  }

  // Extensible default list supports caller-supplied entries.
  const custom = classifyAuthorAlias('OnlyOffice User', 'r.pr. Anna Nowak', [
    { normalized: 'onlyoffice user', description: 'domyślna nazwa OnlyOffice' },
  ]);
  assert.equal(custom?.kind, 'default_alias');
});

test('R-WC5 detects likely variants of the configured lawyer name (titles, case, Polish diacritics, spacing, order)', () => {
  const variantsForAnna = [
    'Anna Nowak',
    'ANNA NOWAK',
    'anna   nowak',
    'r. pr. Anna Nowak',
    'adw. Anna Nowak',
    'mec. Anna Nowak',
    'radca prawny Anna Nowak',
    'dr r.pr. Anna Nowak',
    'Nowak, Anna',
    'R.PR. ANNA NOWAK',
  ];
  for (const variant of variantsForAnna) {
    const result = classifyAuthorAlias(variant, 'r.pr. Anna Nowak');
    assert.ok(result, `expected name_variant for "${variant}"`);
    assert.equal(result.kind, 'name_variant', `expected name_variant for "${variant}"`);
  }

  // Polish diacritics including ł -> l (which NFD does not decompose).
  assert.equal(foldAuthorDiacritics('Łukasz Żółć Świątek'), 'lukasz zolc swiatek');
  assert.deepEqual(canonicalPersonTokens('r.pr. dr hab. Łukasz Żółć'), ['lukasz', 'zolc']);
  for (const variant of ['Lukasz Zolc', 'łukasz żółć', 'mec. Lukasz Zolc', 'Zolc, Lukasz']) {
    const result = classifyAuthorAlias(variant, 'r.pr. Łukasz Żółć');
    assert.equal(result?.kind, 'name_variant', `expected name_variant for "${variant}"`);
  }
});

test('R-WC5 never flags exact lawyer name, Asystent, partial surnames, or genuinely different people', () => {
  const nonAliases = [
    'r.pr. Anna Nowak',
    'Asystent',
    'asystent',
    'Nowak',
    'Jan Nowak',
    'Anna Kowalska',
    'mec. Piotr Wiśniewski',
    'Ewa Lis',
    '',
    '   ',
  ];
  for (const candidate of nonAliases) {
    assert.equal(
      classifyAuthorAlias(candidate, 'r.pr. Anna Nowak'),
      null,
      `expected null (not an alias) for "${candidate}"`,
    );
  }
});

test('R-WC5 detectAuthorAliasWarnings counts changes and comments, skips confirmed aliases, and builds clean-export hints', () => {
  const warnings = detectAuthorAliasWarnings({
    defaultAuthor: 'r.pr. Anna Nowak',
    trackedChanges: [
      { author: 'WordCraft User' },
      { author: 'WordCraft User' },
      { author: 'Anna Nowak' },
      { author: 'mec. Piotr Wiśniewski' },
      { author: 'Asystent' },
      { author: 'r.pr. Anna Nowak' },
    ],
    comments: [
      {
        author: 'WordCraft User',
        replies: [{ author: 'Anna Nowak' }, { author: 'mec. Piotr Wiśniewski' }],
      },
    ],
  });

  assert.equal(warnings.length, 2);
  assert.equal(warnings[0].alias, 'WordCraft User');
  assert.equal(warnings[0].kind, 'default_alias');
  assert.equal(warnings[0].trackedChangesCount, 2);
  assert.equal(warnings[0].commentsCount, 1);
  assert.match(warnings[0].message, /WordCraft User/);

  assert.equal(warnings[1].alias, 'Anna Nowak');
  assert.equal(warnings[1].kind, 'name_variant');
  assert.equal(warnings[1].trackedChangesCount, 1);
  assert.equal(warnings[1].commentsCount, 1);

  const afterConfirm = detectAuthorAliasWarnings({
    defaultAuthor: 'r.pr. Anna Nowak',
    trackedChanges: [{ author: 'WordCraft User' }, { author: 'Anna Nowak' }],
    comments: [],
    confirmedAliases: ['WordCraft User'],
  });
  assert.deepEqual(afterConfirm.map((w) => w.alias), ['Anna Nowak']);

  assert.equal(buildCleanExportAliasHint([], 'r.pr. Anna Nowak'), '');
  assert.match(buildCleanExportAliasHint([warnings[0]], 'r.pr. Anna Nowak'), /prawdopodobny alias.*„WordCraft User”/);
  assert.match(buildCleanExportAliasHint(warnings, 'r.pr. Anna Nowak'), /prawdopodobne aliasy.*„WordCraft User”, „Anna Nowak”/);
});

test('R-WC5 WordCraft docProps matchers identify WordCraft application and default author only', () => {
  assert.equal(isWordCraftApplication('WordCraft'), true);
  assert.equal(isWordCraftApplication('WordCraft 0.20.2'), true);
  assert.equal(isWordCraftApplication('wordcraft/0.21'), true);
  assert.equal(isWordCraftApplication('Microsoft Office Word'), false);
  assert.equal(isWordCraftApplication('LibreOffice'), false);

  assert.equal(isWordCraftDefaultAuthor('WordCraft User'), true);
  assert.equal(isWordCraftDefaultAuthor('  wordcraft  user '), true);
  assert.equal(isWordCraftDefaultAuthor('r.pr. Anna Nowak'), false);
});
