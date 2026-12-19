/**
 * Node-side check of the .docx reader in client.js.
 *
 * client.js is a browser script: it hands its factory to `window.__ModuleLoader__`.
 * This harness stubs that global, evaluates the file, and drives the pure
 * `readZip` / `convertDocx` functions exposed on `plugin.apply.__test`.
 *
 * Run: node test/docx.test.mjs
 */
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import vm from 'node:vm';

const here = dirname(fileURLToPath(import.meta.url));
const pluginRoot = join(here, '..');
const clientPath = join(pluginRoot, 'client.js');
/** Synthetic fixture generated for this repository; exact counts below belong to it. */
const FIXTURE = join(here, 'fixtures', 'sample.docx');
const LIVE = process.env.DOCX_PATH || '';
const DOC = LIVE || FIXTURE;
const STRICT = LIVE === '';

let spec = null;
const reactStub = new Proxy(
  {},
  {
    get: () => () => null,
  },
);

const sandbox = {
  window: {
    __ModuleLoader__: {
      load(spec_) {
        spec = spec_;
      },
    },
    localStorage: {
      getItem: () => null,
      setItem: () => {},
      removeItem: () => {},
    },
    setTimeout: () => 0,
    clearTimeout: () => {},
  },
  console,
  Blob,
  Response,
  DecompressionStream,
  TextDecoder,
  TextEncoder,
  URL,
  setTimeout,
  clearTimeout,
  navigator: { clipboard: null },
};

const context = vm.createContext(sandbox);
vm.runInContext(readFileSync(clientPath, 'utf8'), context, { filename: clientPath });

if (!spec) throw new Error('client.js did not reach window.__ModuleLoader__.load');
const plugin = spec.factory((id) => (id === 'react' ? reactStub : {}));
const core = plugin && plugin.apply && plugin.apply.__test;
if (!core) throw new Error('apply.__test is missing');

const bytes = readFileSync(DOC);
const started = Date.now();
const result = await core.convertDocx(bytes);
const elapsed = Date.now() - started;

const failures = [];
const check = (condition, message) => {
  if (!condition) failures.push(message);
};

const lines = result.text.split('\n');
const text = result.text;
const tableLines = lines.filter((line) => line.trim().startsWith('|'));
const separators = tableLines.filter((line) => /^\|\s*---/.test(line.trim()));

if (STRICT) {
  check(result.stats.tables === 2, 'tables: expected 2, got ' + result.stats.tables);
  check(result.stats.images === 2, 'images: expected 2, got ' + result.stats.images);
  check(result.stats.paragraphs === 11, 'paragraphs: expected 11, got ' + result.stats.paragraphs);
  check(result.images.length === 2, 'image payloads: expected 2, got ' + result.images.length);
  check(result.stats.headings === 5, 'headings: expected 5, got ' + result.stats.headings);
  check(
    tableLines.length - separators.length === 5,
    'table rows: expected 5, got ' + (tableLines.length - separators.length),
  );
} else {
  check(result.stats.tables > 0, 'no tables were found in ' + DOC);
  check(result.images.length > 0, 'no images were found in ' + DOC);
  check(result.images.length === result.stats.images, 'image stats and payloads disagree');
}
check(text.includes('# DOCX Reader Test Document'), 'first heading is not the document title');
check(text.includes('## Section One') && text.includes('### Details'), 'heading levels are missing');

const headingLine = lines.indexOf('## Section One') + 1;
check(result.locators[headingLine] === 'P3', 'locator of Section One: expected P3, got ' + result.locators[headingLine]);

const firstTableLine = lines.findIndex((line) => line.trim().startsWith('|')) + 1;
check(result.locators[firstTableLine] === 'T1', 'locator of first table: expected T1, got ' + result.locators[firstTableLine]);
check(/\| Group \| n \| Note \|/.test(lines[firstTableLine - 1]), 'first table header row lost Group/n/Note');
check(/^\|\s*AA\s*\|\s*51\s*\|/.test(lines[firstTableLine + 1]), 'first table body row lost AA/51');

check(String(result.text).includes('[图 1](docx-image:1)'), 'image 1 placeholder is missing');
check(result.images.every((item) => item.bytes && item.bytes.length > 0), 'an embedded image came back empty');
check(
  Object.values(result.locators).some((locator) => /^T\d+·r\d+c\d+$/.test(locator)),
  'no table-cell locator for the images embedded in table cells',
);
const locatorValues = Object.values(result.locators);
check(locatorValues.includes('T2·r2c2'), 'image inside the second table cell should be located as T2·r2c2, got ' + locatorValues.join(', '));
check(
  locatorValues.every((locator) => /^(P\d+|T\d+|T\d+·r\d+c\d+)$/.test(locator)),
  'an unexpected locator shape turned up: ' + locatorValues.filter((locator) => !/^(P\d+|T\d+|T\d+·r\d+c\d+)$/.test(locator)).join(', '),
);

// --- wiring: the plugin registers a Word preview and its body ---
const registered = { previews: [], slots: [], dictionaries: [] };
const fakeCtx = {
  locale: {
    bind: () => (key) => key,
    register: (ns, dictionaries) => registered.dictionaries.push(dictionaries),
  },
  effect: (fn) => fn(),
  documentPreviews: { register: (definition) => registered.previews.push(definition) },
  slots: {
    inject: (name, fn) => fn(),
    register: (definition, component) => registered.slots.push({ definition, component }),
  },
  remote: { workspaceFiles: { readRelated: async () => ({ ok: false }) } },
};
plugin.apply(fakeCtx);

const wordPreview = registered.previews.find((item) => item.id === 'dsh-doc-annotate/word');
check(Boolean(wordPreview), 'no Word preview was registered');
if (wordPreview) {
  check(wordPreview.loading === 'bytes-complete', 'Word preview is not bytes-complete, got ' + wordPreview.loading);
  check(
    Array.isArray(wordPreview.binaryExtensions) && wordPreview.binaryExtensions.join(',') === 'docx,docm',
    'Word preview binaryExtensions: expected docx,docm, got ' + wordPreview.binaryExtensions,
  );
  check(wordPreview.priority === 'extension', 'Word preview priority: expected extension, got ' + wordPreview.priority);
}
check(
  registered.slots.some((item) => item.definition.key === 'dsh-doc-annotate/word'),
  'no body was registered for the Word preview key',
);
check(
  registered.dictionaries.some((item) => item.zh && typeof item.zh.rulesDocx === 'string'),
  'the Chinese dictionary has no rulesDocx text',
);
check(
  registered.dictionaries.some(
    (item) => item.zh && typeof item.zh.revise === 'string' && typeof item.zh.revRulesDocx === 'string',
  ),
  'the Chinese dictionary has no revision-mode text',
);

// --- revision helpers: the edit model behind the in-place view ---
const { diffParts, revisionKey } = core;
check(typeof diffParts === 'function', 'apply.__test.diffParts is missing');
check(typeof revisionKey === 'function', 'apply.__test.revisionKey is missing');
if (typeof diffParts === 'function') {
  const unchanged = diffParts('保留原文', '保留原文');
  check(unchanged.length === 1 && unchanged[0].kind === 'same', 'an unchanged edit should be one same part');
  const changed = diffParts('把这一段缩短一点', '把这一段压缩成两句');
  check(changed.some((part) => part.kind === 'del'), 'a changed edit has no deletion part');
  check(changed.some((part) => part.kind === 'ins'), 'a changed edit has no insertion part');
  check(
    changed.filter((part) => part.kind !== 'del').map((part) => part.text).join('') === '把这一段压缩成两句',
    'the diff does not rebuild the new text',
  );
  check(
    changed.filter((part) => part.kind !== 'ins').map((part) => part.text).join('') === '把这一段缩短一点',
    'the diff does not rebuild the old text',
  );
}
if (typeof revisionKey === 'function') {
  check(revisionKey(12, null) === '12', 'revisionKey of a paragraph should be its line');
  check(revisionKey(12, [2, 3]) === '12:2:3', 'revisionKey of a cell should include row and column');
}

console.log('stats      :', JSON.stringify(result.stats));
console.log('text length:', text.length, 'chars,', lines.length, 'lines,', elapsed + 'ms');
console.log('images     :', result.images.map((item) => item.token + ':' + item.name + '(' + item.bytes.length + 'B)').join(', '));
console.log('tables     :', result.stats.tables, 'headers:', tableLines.filter((line) => !/^\|\s*---/.test(line.trim())).length);
console.log('--- first 24 lines ---');
console.log(lines.slice(0, 24).join('\n'));
console.log('--- first table ---');
console.log(lines.slice(firstTableLine - 1, firstTableLine + 3).join('\n'));
console.log('--- locators around title ---');
console.log(Object.entries(result.locators).slice(0, 6).map(([line, locator]) => line + ':' + locator).join(' '));

if (failures.length > 0) {
  console.error('\nFAILED:');
  for (const failure of failures) console.error(' - ' + failure);
  process.exit(1);
}
console.log('\nOK: all docx checks passed');
