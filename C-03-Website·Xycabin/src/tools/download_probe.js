"use strict";
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const {createHash} = require("node:crypto");

const source = fs.readFileSync(path.join(__dirname, "../site_downloads.js"), "utf8");
const html = fs.readFileSync(process.argv[2], "utf8");
const fixtureIDs = ["download-options", "download-options-close", "download-resource-name",
    "download-main", "download-direct", "download-baidu", "download-direct-status",
    "download-baidu-status", "installer-assets"];
const clicked = [], blobs = [], notices = [], timers = [];
let allowed = true;

function element(tag) {
    const handlers = {};
    return {
        isConnected: true, open: false, disabled: false, textContent: "",
        addEventListener(name, callback) { handlers[name] = callback; },
        emit(name) { handlers[name]?.({target: this}); },
        showModal() { this.open = true; },
        close() { this.open = false; this.emit("close"); },
        focus() { doc.activeElement = this; },
        appendChild() {},
        remove() {},
        click() {
            if (this.disabled) return;
            if (tag === "a") clicked.push(this);
            else { this.emit("click"); this.onclick?.(); }
        },
    };
}

const nodes = Object.fromEntries(fixtureIDs.map(id => {
    assert.ok(html.includes('id="' + id + '"'), id);
    return [id, element(id)];
}));
const doc = {getElementById: id => nodes[id], createElement: element, body: element("body")};
const browserURL = class extends URL {};
browserURL.createObjectURL = blob => { blobs.push(blob); return "blob:test"; };
browserURL.revokeObjectURL = value => assert.equal(value, "blob:test");
const win = {URL: browserURL, Blob, atob, setTimeout: fn => timers.push(fn)};
const bytes = Buffer.from("MZ" + "a".repeat(150000));
nodes["installer-assets"].textContent = JSON.stringify({packages: {
    word: {filename: "WordUpdater_Setup.exe", bytes: bytes.length,
        sha256: createHash("sha256").update(bytes).digest("hex"), base64: bytes.toString("base64")},
}});
const data = {text: {}, downloads: {
    word: {baidu: "/downloads/resources/word/baidu"},
    tool: {default: "/downloads/resources/tool"},
    invalid: {default: "javascript:alert(1)", baidu: "https://user:pass@pan.baidu.com/s/no"},
}};
const createDownloads = vm.runInNewContext(source + "\ncreateCabinDownloads", {Uint8Array});
const word = {id: "word", name: "WordUpdater", version: "0.9.9.8"};
const trigger = nodes["download-main"], dialog = nodes["download-options"];
const direct = nodes["download-direct"], baidu = nodes["download-baidu"];
const controller = createDownloads(data, doc, win, () => word, text => notices.push(text), () => allowed);

(async () => {
    allowed = false;
    trigger.click();
    assert.equal(dialog.open, false);
    allowed = true;
    trigger.click();
    assert.equal(dialog.open, true);
    assert.equal(doc.activeElement, direct);
    assert.match(nodes["download-resource-name"].textContent, /WordUpdater/);
    baidu.click();
    assert.equal(clicked[0].href, "/downloads/resources/word/baidu");
    assert.equal(clicked[0].rel, "noopener noreferrer");
    assert.equal(doc.activeElement, trigger);
    trigger.click();
    direct.click();
    assert.equal(clicked[1].download, "WordUpdater_Setup.exe");
    assert.deepEqual(Buffer.from(await blobs[0].arrayBuffer()), bytes);
    timers[0]();
    controller.open(word, trigger, {default: "/downloads/welcome/2"});
    direct.click();
    assert.equal(clicked[2].href, "/downloads/welcome/2");
    assert.equal(blobs.length, 1);

    controller.open({id: "tool", name: "Tool"}, trigger);
    assert.equal(baidu.disabled, true);
    direct.click();
    assert.equal(clicked[3].href, "/downloads/resources/tool");
    controller.open({id: "invalid", name: "Invalid"}, trigger);
    assert.equal(direct.disabled, true);
    assert.equal(baidu.disabled, true);
    nodes["download-options-close"].click();
    assert.equal(dialog.open, false);

    controller.open(word, trigger);
    allowed = false;
    direct.click();
    assert.equal(clicked.length, 4);
    assert.equal(dialog.open, false);
    console.log("DownloadProbe: modal choices, login gate, safe links and offline installer bytes PASS");
})().catch(error => { console.error(error); process.exitCode = 1; });
