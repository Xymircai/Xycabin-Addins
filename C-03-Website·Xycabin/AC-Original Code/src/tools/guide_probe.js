// Run the same storyboard definitions as the published single-file page.
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const html = fs.readFileSync(process.argv[2], 'utf8');
const data = JSON.parse(html.match(/<script id="site-data" type="application\/json">([\s\S]*?)<\/script>/)[1]);
const scope = vm.createContext({});
function block(start, end) {
  const first = html.indexOf(start), last = html.indexOf(end, first);
  assert.ok(first >= 0 && last > first, 'Missing production source: ' + start);
  return html.slice(first, last);
}
vm.runInContext([
  block('const caseExamples=', 'function categoryRoute('),
  block('function exampleFor(', 'function drawScene('),
  block('function caseMedia(', 'function usableMedia(')
].join('\n'), scope);

const totals = {};
let editable = 0;
for (const p of data.products) {
  let steps = 0;
  for (const g of p.guides) {
    const scenes = new Set();
    for (const [index] of g.steps.entries()) {
      const key = [p.id, g.id, index + 1].join('/');
      const field = scope.demoInput(p, g, index);
      const story = scope.stepScene(p, g, index, field?.[1] ?? '');
      assert.ok(['sheet', 'doc', 'files', 'panel', 'pdf'].includes(story.kind), key);
      assert.ok(story.title && story.action && story.result, key);
      if (story.kind === 'pdf') {
        assert.equal(story.pages.length, 3, key);
      } else {
        const cells = story.rows.flat();
        assert.ok(cells.some(c => c && typeof c === 'object' && 'after' in c), key);
        assert.ok(story.rows.every(row => row.length === story.rows[0].length), key);
      }
      const signature = JSON.stringify(story);
      assert.ok(!/NaN|undefined/.test(signature), key);
      if (field) {
        const next = field[2] ? 'ZX0102' : '8759.874';
        assert.notEqual(JSON.stringify(scope.stepScene(p, g, index, next)), signature, key);
        editable++;
      }
      scenes.add(signature);
      steps++;
    }
    assert.equal(scenes.size, g.steps.length, p.id + '/' + g.id);
  }
  totals[p.id] = [p.guides.length, steps];
}
assert.deepEqual(totals, {word:[13,38], excel:[26,84]});
const word = data.products.find(p=>p.id==='word');
const wan = word.guides.find(g=>g.id==='07');
assert.match(JSON.stringify(scope.stepScene(word,wan,1,'100170')), /10\.02万/);
assert.match(JSON.stringify(scope.stepScene(word,wan,1,'12345678')), /1,234\.57万/);
for (const p of data.catalog) {
  for (const g of p.guides) {
    g.steps.forEach((text, index) => {
      const story = scope.stepScene(p, g, index, '');
      assert.equal(story.kind, 'generic');
      assert.equal(story.instruction, text);
    });
  }
}
const first = {kind:'video'}, second = {kind:'image'};
assert.equal(scope.caseMedia({tutorials:[first, second]}, 1), second);
const sparse = {tutorials:[{kind:'image', step:3}]};
assert.equal(scope.caseMedia(sparse, 0), undefined);
assert.equal(scope.caseMedia(sparse, 2), sparse.tutorials[0]);
console.log('GuideProbe: 39 guides, 122 distinct steps within guides, ' + editable +
            ' editable examples, catalog fallback and media order PASS');
