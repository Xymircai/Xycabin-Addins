// Exercise the shared-file queue with its own dependencies and no user-management toolbar.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const source = fs.readFileSync(path.join(__dirname, "../site_admin.js"), "utf8").replace(/\r\n/g, "\n");
const html = fs.readFileSync(process.argv[2], "utf8").replace(/\r\n/g, "\n");
const queue = source.match(/async function reviewSharedFiles\(container\)\{[\s\S]*?\n \}/)[0];
assert(html.includes(queue), "Preview must run the production shared-upload review queue");

function node(tag, cls, text) {
  return {
    tag, cls, text, children: [],
    append(...items) { this.children.push(...items); },
    replaceChildren(...items) { this.children = items; },
    setAttribute() {},
    add(option) { if (!this.value) this.value = option.value; },
    addEventListener(event, handler) { this[event] = handler; }
  };
}
const requests = [];
const review = vm.runInNewContext("(" + queue + ")", {
  api: {request(url) { return new Promise((resolve, reject) => requests.push({url, resolve, reject})); }},
  n: node, a: node, b: node, T: {}, date: value => value, note: message => message,
  statusError: error => error,
  Option: function(label, value) { this.value = value; }
});
(async () => {
  const container = node("main");
  const initial = review(container);
  const [toolbar, bulkBar, list] = container.children[0].children;
  const filter = toolbar.children[1];
  const result = {items: [{kind:"learning", id:"file", location:"资料", name:"demo.pdf"}]};
  assert.equal(requests.length, 1);
  requests.shift().resolve(result);
  await initial;
  assert.equal(list.inert, false);
  assert.equal(bulkBar.hidden, false, "Bulk bar visible when items exist");
  assert.equal(list.children[0].children[2].children.length, 4, "Download, approve, reject, clear");
  filter.value = "approved";
  const old = filter.change();
  filter.value = "rejected";
  const latest = filter.change();
  requests.shift().resolve(result);
  await old;
  assert.equal(list.inert, true, "Stale filter response must not unlock current request");
  requests.shift().reject(new Error("加载失败"));
  await latest;
  assert.equal(list.inert, false);
  assert.equal(list.children[0], "加载失败");
  const retry = filter.change();
  requests.shift().resolve({items: []});
  await retry;
  assert.match(list.children[0], /没有符合/);
  assert.equal(list.inert, false);
  console.log("ReviewProbe: pending actions, stale responses, error recovery and empty list PASS");
})().catch(error => { console.error(error); process.exitCode = 1; });
