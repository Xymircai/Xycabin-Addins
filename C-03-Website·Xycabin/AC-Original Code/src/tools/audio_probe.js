/* Run with Node.js: isolated DOM/AudioContext doubles, no browser or playback. */
const fs = require("fs"), path = require("path"), vm = require("vm"), assert = require("assert");
const root = path.resolve(__dirname, "../.."), html = fs.readFileSync(process.argv[2] || path.join(root, "AA-Program/XyCabin.html"), "utf8");
const data = JSON.parse(html.match(/<script id="site-data" type="application\/json">([\s\S]*?)<\/script>/)[1]);
const source = fs.readFileSync(path.join(root, "src/site_audio.js"), "utf8");
let checks = 0;
const defaultFx = Math.round(data.sound.gain / data.sound.max_gain * 100), defaultBg = Math.round(data.background.volume * 100);
const recordingScene = data.background.scenes.find(s => s.audio_base64) || data.background.scenes[1];
const recordingId = recordingScene.id;
function check(value, name) { assert(value, name); checks++; }
class Element {
  constructor() { this.events = {}; this.children = []; this.style = {}; this.attrs = {}; this.hidden = true; }
  appendChild(child) { this.children.push(child); child.parent = this; }
  setAttribute(key, value) { this.attrs[key] = value; }
  addEventListener(key, fn) { this.events[key] = fn; }
  fire(key) { if (this.events[key]) this.events[key].call(this, {}); }
  contains(target) { return target === this || this.children.some(c => c.contains(target)); }
  focus() { this.focused = true; }
}
function harness(options = {}) {
  const elements = {}, nodes = [], contexts = [], timers = new Set();
  const input = JSON.parse(JSON.stringify(data));
  input.background.autoplay = options.automatic === true;
  if (options.fallbackDisabled) input.background.play_on_first_interaction = false;
  if (options.recordingDefault) input.background.default_scene = recordingId;
  const get = id => elements[id] || (elements[id] = new Element());
  get("music-next").parentElement=new Element();
  const doc = {getElementById: get, createElement: () => new Element(), addEventListener: () => {}};
  // Dynamic scene controls obtain IDs when added to the scene container.
  get("audio-scenes").appendChild = function (label) { this.children.push(label); label.parent = this; elements[label.children[0].id] = label.children[0]; };
  const param = () => ({value: 1, setValueAtTime(v) { this.value = v; }, linearRampToValueAtTime(v) { this.value = v; }, exponentialRampToValueAtTime(v) { this.value = v; }, cancelScheduledValues() {}, setTargetAtTime(v) { this.value = v; }});
  const make = kind => { const n = {kind, gain: param(), frequency: param(), connect() {}, disconnect() { this.disconnected = true; }, start(when,offset) { this.started = true; this.offset = offset; }, stop() { this.stopped = true; }}; nodes.push(n); return n; };
  let release, releaseDecode, decodeCount = 0, resumeCount = 0;
  class Audio {
    addEventListener(name, fn) { this[name] = fn; }
    createMediaElementSource() { return make("media"); }
    constructor() { if (options.constructorFails) throw Error("unavailable"); this.state = options.pending || options.refusesResume ? "suspended" : "running"; this.sampleRate = 1000; this.currentTime = 0; this.destination = {}; contexts.push(this); }
    createGain() { return make("gain"); }
    createOscillator() { return make("oscillator"); }
    createBufferSource() { return make("buffer"); }
    decodeAudioData(bytes, resolve, reject) { decodeCount++; if (options.decodeFails) { reject(Error("bad MP3")); return; } const done = () => resolve({duration: 51}); if (options.decodePending) releaseDecode = done; else done(); }
    createBiquadFilter() { return make("filter"); }
    close() { this.state = "closed"; return Promise.resolve(); }
    createDynamicsCompressor() { if (options.graphFails) throw Error("graph failure"); return {threshold: param(), knee: param(), ratio: param(), connect() {}}; }
    createBuffer(channels, length) { const samples = Array.from({length: channels}, () => new Float32Array(length)); return {getChannelData: i => samples[i]}; }
    resume() { resumeCount++; if (options.refusesResume) return Promise.resolve(); if (options.pending) return new Promise(resolve => { release = () => { this.state = "running"; resolve(); }; }); this.state = "running"; return Promise.resolve(); }
  }
  const store = Object.assign({}, options.saved || {}), events = {};
  const win = {AudioContext: options.noAudio ? undefined : Audio, performance: {now: () => Date.now()},
    atob: b => Buffer.from(b, "base64").toString("binary"),
    localStorage: {getItem(k) { if (options.storageBlocked) throw Error("blocked"); return store[k] || null; }, setItem(k,v) { if (options.storageBlocked) throw Error("blocked"); store[k] = v; }},
    setInterval(fn) { const token = {fn}; timers.add(token); return token; }, clearInterval(t) { timers.delete(t); }, addEventListener(k,fn) { events[k] = fn; }};
  const delays = new Set(), media = [];
  if (options.clock) {
    win.performance.now = () => options.clock;
    win.setTimeout = (fn, ms) => { const job = {fn, ms}; delays.add(job); return job; };
    win.clearTimeout = job => delays.delete(job);
  }
  if (options.stream) {
    input.background.default_scene = "online";
    input.background.scenes = [{id:"online", name:"probe", audio_url:"/test", duration:239}];
    win.Audio = class {
      constructor() { media.push(this); }
      play() { this.requested = true; return options.blocked ? Promise.reject({name:"NotAllowedError"}) : options.stall ? new Promise(()=>{}) : Promise.resolve(); }
      pause() { this.paused = true; }
      load() {}
      removeAttribute() {}
    };
  }
  const sandbox = {Set, Promise, Math, Number}; vm.createContext(sandbox); vm.runInContext(source, sandbox);
  const api = sandbox.createCabinAudio(input, doc, win);
  function fireDelay(ms) {
    const job = [...delays].find(j => j.ms === ms);
    assert(job, "missing deadline " + ms); delays.delete(job); job.fn();
  }
  return {get, nodes, contexts, timers, store, events, api, media, fireDelay, delays, release: () => release(), releaseDecode: () => releaseDecode(), decodes: () => decodeCount, resumes: () => resumeCount};
}
async function flush() { for (let i = 0; i < 12; i++) await Promise.resolve(); }
(async () => {
  {
    const opt = {clock:1, pending:true, recordingDefault:true};
    const h = harness(opt), play = () => h.get("music-play").fire("click");
    play(); h.api.click(); h.fireDelay(3000); await flush();
    check(h.contexts[0].state === "closed" && h.get("audio-status").textContent.includes("设备"), "stalled resume retires context");
    opt.pending = false; play(); await flush(); h.release(); await flush();
    check(h.contexts.length === 2 && h.nodes.filter(n=>n.started).length === 1, "retry rebuilds once and ignores late audio");
    h.contexts[1].state = "interrupted"; h.contexts[1].statechange(); h.fireDelay(500); await flush();
    check(h.contexts.length === 3 && h.get("music-play").attrs["aria-pressed"] === "true", "interruption restores active playback");
    play(); h.events.pageshow();
    check(![...h.delays].some(j=>j.ms===500), "background return respects pause");
  }
  {
    const opt = {pending:true,clock:1,recordingDefault:true};
    const h = harness(opt), play = () => h.get("music-play").fire("click");
    play(); play(); opt.pending = false; play(); await flush();
    check(h.resumes() === 2 && h.nodes.filter(n=>n.started).length === 1, "pause and play issue a fresh resume without waiting");
    h.api.stop();
    const fx = {pending:true,clock:1,saved:{"xy-home-sound":"on","xy-home-audio":JSON.stringify({version:2,effects:40})}}, clicks = harness(fx);
    clicks.api.click(); fx.clock+=120; clicks.api.click(); clicks.release(); await flush();
    check(clicks.nodes.filter(n=>n.started).length === 1, "queued effects coalesce");
    const lateFx = harness(fx); lateFx.api.click(); fx.clock+=500; lateFx.release(); await flush();
    check(!lateFx.nodes.some(n=>n.started), "expired effect is dropped");
  }
  {
    const opt = {clock:1,stream:true,stall:true};
    const h = harness(opt), play = () => h.get("music-play").fire("click");
    play(); await flush(); h.fireDelay(220); h.fireDelay(10000); await flush();
    check(h.media[0].paused && h.get("audio-status").textContent.includes("加载失败"), "stalled media released");
    opt.stall=false; play(); await flush(); play(); opt.stall=true; play(); await flush(); play();
    check(h.media.at(-1).paused && ![...h.delays].some(j=>j.ms>=10000), "warm resume cancellation tears down player");
    opt.blocked=true; play(); await flush();
    check(h.get("audio-status").textContent.includes("浏览器"), "policy rejection has a separate hint");
  }
  const seq=harness({recordingDefault:true});
  const [mode,auto]=seq.get("music-next").parentElement.children;
  seq.api.syncCatalog([data.background.scenes.find(s=>s.id===recordingId)],{mode:"sequence",autoplay:false,revision:1});
  check(mode.attrs["data-mode"]==="sequence","sequence default applied");
  seq.get("music-play").fire("click");await flush();
  const buffer=seq.nodes.find(n=>n.kind==="buffer"&&n.started);
  check(buffer&&!buffer.loop,"a one-track sequential playlist must not loop");
  buffer.onended();await flush();
  check(seq.get("music-play").attrs["aria-pressed"]==="false","sequential last track stops");
  mode.fire("click");auto.fire("click");
  seq.api.syncCatalog(null,{mode:"shuffle",autoplay:false,revision:2});
  check(mode.attrs["data-mode"]==="list"&&auto.attrs["aria-pressed"]==="true","independent overrides survive a new revision");
  seq.api.stop();
  let h = harness(); check(h.contexts.length === 0, "no audio or autoplay at page load");
  check(h.get("effects-volume").value === defaultFx && h.get("background-volume").value === defaultBg, "raised initial effects and independent volume defaults");
  h.get("sound-toggle").fire("click"); check(h.get("audio-panel").hidden === false && h.get("sound-toggle").attrs["aria-expanded"] === "true", "volume button opens panel");
  for (const s of data.background.scenes) {
    h.get("audio-scene-" + s.id).fire("change"); h.get("music-play").fire("click"); await flush();
    check(h.get("music-play").textContent === data.text.music_pause && h.get("music-title").textContent === s.name && h.get("audio-status").textContent.includes(data.text.audio_playing), "plays selected scene " + s.id);
    check(h.timers.size === (s.id === "afternoon" ? 1 : 0), "one synth scheduler or looped MP3"); h.get("music-play").fire("click");
    check(h.timers.size === 0 && h.nodes.filter(n => n.started).every(n => n.stopped), "pause releases all scene sources");
  }
  h.get("effects-enabled").checked = true; h.get("effects-enabled").fire("change");
  h.get("effects-volume").value = "100"; h.get("effects-volume").fire("input");
  h.get("background-volume").value = "0"; h.get("background-volume").fire("input");
  h.api.click(); await flush(); check(h.nodes[1].gain.value === data.sound.max_gain && h.nodes[2].gain.value === 0, "slider reaches higher effects ceiling without changing background volume");
  const count = h.nodes.filter(n => n.kind === "oscillator").length; h.api.click(); await flush();
  check(h.nodes.filter(n => n.kind === "oscillator").length === count, "continuous clicks rate limited");
  h.get("audio-mute").fire("click"); check(h.nodes[0].gain.value === 0, "all sound muted immediately through master gain");
  check(h.nodes.filter(n => n.kind === "oscillator" && n.started).every(n => n.stopped), "mute stops pending effects");
  let remembered = harness({saved: h.store}); check(remembered.get("effects-volume").value === 100 && remembered.get("background-volume").value === 0 && remembered.get("audio-mute").attrs["aria-pressed"] === "true", "valid volume and mute preferences restored");
  check(remembered.contexts.length === 0, "remembered settings never autoplay");
  h = harness({storageBlocked: true}); h.get("music-play").fire("click"); await flush(); check(h.get("music-play").attrs["aria-pressed"] === "true", "blocked storage does not prevent playback"); h.api.stop();
  h = harness({saved: {"xy-home-audio": '{"effects":"bad","background":-1,"scene":"bad","muted":0}', "xy-home-sound": "off"}});
  check(h.get("effects-volume").value === defaultFx && h.get("background-volume").value === defaultBg && !h.get("effects-enabled").checked, "invalid settings fall back and old effects preference retained");
  h = harness({saved: {"xy-home-audio": "malformed JSON", "xy-home-sound": "off"}});
  check(!h.get("effects-enabled").checked, "malformed new settings preserve old explicit effects mute");
  const fault = {graphFails: true}; h = harness(fault); h.get("music-play").fire("click"); await flush();
  check(h.contexts[0].state === "closed" && h.get("audio-status").textContent === data.text.audio_failure, "partial audio graph failure releases broken context");
  h.get("background-volume").value = "75"; h.get("background-volume").fire("input"); fault.graphFails = false;
  h.get("music-play").fire("click"); await flush();
  check(h.contexts.length === 2 && h.get("music-play").attrs["aria-pressed"] === "true", "graph can retry successfully and volume controls remain usable"); h.api.stop();
  h = harness({pending: true}); h.get("music-play").fire("click"); h.get("music-play").fire("click"); h.release(); await flush();
  check(h.timers.size === 0 && !h.nodes.some(n => n.started), "pause invalidates pending resume");
  h = harness({pending: true}); h.get("effects-enabled").checked = true; h.get("effects-enabled").fire("change"); h.get("effects-volume").value = "50"; h.get("effects-volume").fire("input"); h.api.click(); h.get("audio-mute").fire("click"); h.release(); await flush(); check(!h.nodes.some(n => n.started), "mute invalidates delayed effects");
  h = harness(); h.get("music-play").fire("click"); await flush();
  for (const s of data.background.scenes) { h.get("audio-scene-" + s.id).fire("change"); await flush(); check(h.timers.size === (s.id === "afternoon" ? 1 : 0) && h.get("music-title").textContent === s.name && h.get("audio-status").textContent.includes(data.text.audio_playing), "live scene switch keeps one active scene " + s.id); }
  h.events.pagehide(); check(h.timers.size === 0, "page departure releases background sound");
  for (const options of [{noAudio: true}, {constructorFails: true}, {refusesResume: true}]) {
    h = harness(options); h.get("music-play").fire("click"); await flush();
    check(h.timers.size === 0 && [data.text.sound_unavailable, data.text.audio_failure].includes(h.get("audio-status").textContent), "unavailable audio fails without hanging or playing");
  }
  check(data.background.scenes.length === 2 && data.background.scenes[0].id === "afternoon" && !!recordingScene.audio_base64, "only two supported music choices");
  check(data.background.scenes[1].audio_base64.length > 100000, "cropped recording embedded in HTML");
  h = harness({automatic: true}); await flush();
  check(h.get("music-play").attrs["aria-pressed"] === "true", "allowed page-load autoplay starts music");
  const started = h.nodes.filter(n => n.started).length; h.api.interaction({isTrusted:true}); await flush();
  check(h.nodes.filter(n => n.started).length === started, "normal click never restarts successful autoplay"); h.api.stop();
  h = harness({automatic: true, refusesResume: true}); await flush();
  check(h.get("audio-status").textContent === data.text.audio_paused && !h.nodes.some(n => n.started), "blocked autoplay stays silently paused");
  h.contexts[0].state = "running"; h.api.click(); await flush();
  check(!h.nodes.some(n => n.kind === "buffer" && n.started) && h.timers.size === 0, "unrelated effects click never retries blocked music");
  h.get("music-play").fire("click"); await flush();
  check(h.get("music-play").attrs["aria-pressed"] === "true", "manual playback works after autoplay denial"); h.api.stop();
  const blocked = {automatic:true, refusesResume:true, recordingDefault:true}; h = harness(blocked); await flush();
  h.api.interaction({isTrusted:false}); await flush(); check(h.resumes() === 0, "synthetic event cannot consume fallback");
  h.get("effects-enabled").checked = false; h.get("effects-enabled").fire("change"); blocked.refusesResume = false; blocked.pending = true;
  h.api.interaction({isTrusted:true}); h.api.click(); h.api.interaction({isTrusted:true});
  check(h.resumes() === 1 && h.contexts.length === 1, "trusted click resumes immediately once with effects disabled");
  h.release(); await flush(); check(h.nodes.filter(n => n.kind === "buffer" && n.started).length === 1 && h.decodes() === 1, "consecutive clicks create only one decoded music source"); h.api.stop();
  const shared = {automatic:true, refusesResume:true, recordingDefault:true}; h = harness(shared); await flush(); shared.refusesResume = false; shared.pending = true;
  h.api.interaction({isTrusted:true}); h.api.click(); check(h.resumes() === 1, "effects and music share pending resume request"); h.release(); await flush(); h.api.stop();
  h = harness({automatic:true, refusesResume:true, recordingDefault:true}); await flush(); h.api.interaction({isTrusted:true}); await flush();
  check(h.resumes() === 1 && h.get("audio-status").textContent === data.text.audio_paused, "failed fallback is quiet");
  check(h.get("sound-toggle").attrs["data-resume"] === "yes", "a suspended context retains the next trusted attempt");
  h.api.interaction({isTrusted:true}); await flush(); check(h.resumes() === 2, "a subsequent gesture can retry a blocked resume");
  h.contexts[0].state = "running"; h.get("music-play").fire("click"); await flush(); check(h.nodes.some(n => n.kind === "buffer" && n.started), "manual playback can retry after failed fallback"); h.api.stop();
  for (const cancel of ["mute", "zero", "scene", "pause", "pagehide"]) {
    const opt = {automatic:true, refusesResume:true, recordingDefault:true}; h = harness(opt); await flush();
    if (cancel === "mute") h.get("audio-mute").fire("click");
    if (cancel === "zero") { h.get("background-volume").value = "0"; h.get("background-volume").fire("input"); }
    if (cancel === "scene") h.get("audio-scene-afternoon").fire("change");
    if (cancel === "pause") h.api.stop();
    if (cancel === "pagehide") h.events.pagehide();
    opt.refusesResume = false; h.api.interaction({isTrusted:true}); await flush();
    check(!h.nodes.some(n => n.started) && h.resumes() === 0, cancel + " disarms pending first-click fallback");
  }
  {
    const gesture = {isTrusted:true}, opt = {automatic:true,stream:true,clock:1,refusesResume:true};
    const tab = harness(opt); await flush();
    opt.refusesResume = false; opt.pending = true;
    tab.api.interaction(gesture);
    const requested = tab.media.at(-1);
    check(requested.requested && tab.resumes() === 1, "bookmark gesture requests both media and context before returning");
    tab.api.click(); await flush();
    check(tab.get("audio-panel").attrs["data-playing"] === "false", "an early play promise cannot mask a suspended context");
    tab.fireDelay(3000); await flush();
    check(requested.paused && tab.contexts[0].state === "closed" && tab.get("sound-toggle").attrs["data-resume"] === "yes", "timed out bootstrap frees both outputs and re-arms");
    opt.pending = false; opt.clock += 3300;
    tab.api.interaction(gesture); tab.api.click(); tab.release(); await flush();
    check(tab.contexts.length === 2 && tab.get("audio-panel").attrs["data-playing"] === "true" &&
      tab.nodes.filter(n=>n.kind==="oscillator" && n.started).length === Number(data.sound.enabled), "next button restores music and respects the effect preference");
    tab.get("music-play").fire("click"); tab.api.interaction(gesture); await flush();
    check(tab.get("audio-panel").attrs["data-playing"] === "false", "explicit pause survives another gesture");
    tab.api.stop();
    const deny = {automatic:true,stream:true,blocked:true}, denied = harness(deny); await flush();
    denied.api.interaction(gesture); await flush();
    check(denied.get("sound-toggle").attrs["data-resume"]==="yes", "play policy denial retains retry");
    deny.blocked = false; denied.api.interaction(gesture); await flush();
    check(denied.get("audio-panel").attrs["data-playing"]==="true", "next trusted gesture recovers a denied play");
    denied.api.stop();
    const waking = harness({automatic:true, refusesResume:true, recordingDefault:true}); await flush();
    waking.contexts[0].state = "running"; waking.contexts[0].statechange(); waking.events.pageshow(); await flush();
    check(waking.nodes.filter(n=>n.kind==="buffer" && n.started).length===1, "late browser permission triggers a single start");
    waking.api.stop();
    const delayed = harness({automatic:true,pending:true,recordingDefault:true,clock:1,saved:{"xy-home-sound":"on"}}); await flush();
    delayed.api.interaction(gesture); delayed.api.click();
    delayed.contexts[0].state = "running"; delayed.contexts[0].statechange(); await flush();
    check(delayed.nodes.some(n=>n.kind==="oscillator" && n.started) &&
      delayed.get("audio-panel").attrs["data-playing"]==="true", "running event releases music and fresh click before a delayed promise");
    delayed.release(); await flush();
    check(delayed.nodes.filter(n=>n.kind==="buffer" && n.started).length===1, "late resume result cannot start a duplicate");
    delayed.api.stop();
    const off = harness({automatic:true,refusesResume:true,recordingDefault:true}); await flush();
    off.get("music-next").parentElement.children[1].fire("click");
    off.contexts[0].state = "running"; off.contexts[0].statechange(); off.api.interaction(gesture); await flush();
    check(!off.nodes.some(n=>n.started), "turning autoplay off disarms browser and gesture recovery");
  }
  const late = {automatic:true, refusesResume:true, recordingDefault:true, decodePending:true}; h = harness(late); await flush(); late.refusesResume = false;
  h.api.interaction({isTrusted:true}); await flush(); h.get("music-play").fire("click"); h.releaseDecode(); await flush();
  check(!h.nodes.some(n => n.started), "pause during fallback decoding prevents late playback");
  h = harness({automatic:true, refusesResume:true, fallbackDisabled:true}); await flush(); h.api.interaction({isTrusted:true}); await flush(); check(h.resumes() === 0, "disabled config suppresses first-click fallback");
  h = harness(); h.api.interaction({isTrusted:true}); await flush(); check(h.contexts.length === 0, "autoplay off suppresses first-click fallback");
  const bad = {automatic:true, refusesResume:true, recordingDefault:true, decodeFails:true}; h = harness(bad); await flush(); bad.refusesResume = false; h.api.interaction({isTrusted:true}); await flush();
  check(!h.nodes.some(n => n.started) && h.get("audio-status").textContent === data.text.audio_paused, "fallback decode failure is quiet and canceled");
  for (const saved of [{effects:100, background:35, muted:false}, {effects:50, background:0, muted:true}]) {
    h = harness({saved:{"xy-home-audio":JSON.stringify(saved)}});
    check(h.get("effects-volume").value === saved.effects/2 && h.get("background-volume").value === saved.background/2, "both legacy volumes migrate at unchanged gain");
    check(h.get("background-value").textContent === saved.background/2 + "%", "fractional percent displayed accurately");
    let again = harness({saved:h.store}); check(again.get("effects-volume").value === saved.effects/2, "migration never repeats");
  }
  for (const saved of [{version:2, effects:0, background:50, muted:true}, {version:2,effects:40,background:0,muted:false}]) {
    h = harness({automatic:true,saved:{"xy-home-audio":JSON.stringify(saved)}}); await flush();
    check(h.contexts.length === 0, "saved mute or zero background prevents autoplay");
  }
  h = harness(); h.get("audio-scene-" + recordingId).fire("change"); h.get("background-volume").value = "100"; h.get("background-volume").fire("input"); h.get("music-play").fire("click"); await flush();
  check(h.nodes[2].gain.value === data.background.max_gain, "background slider reaches doubled ceiling");
  h.contexts[0].currentTime = 12; h.get("music-play").fire("click"); h.get("music-play").fire("click"); await flush();
  check(h.decodes() === 1, "MP3 decoded once across pause/resume"); check(h.nodes.filter(n=>n.kind==="buffer").at(-1).offset===12,"pause resumes MP3 from saved offset"); h.api.stop();
  h = harness({automatic:true, decodePending:true, recordingDefault:true}); await flush(); h.api.stop(); h.releaseDecode(); await flush();
  check(!h.nodes.some(n=>n.started), "late decode cannot restart canceled autoplay");
  h = harness({decodeFails:true}); h.get("audio-scene-" + recordingId).fire("change"); h.get("music-play").fire("click"); await flush();
  check(h.get("audio-status").textContent === data.text.audio_failure, "manual decoder failure visible without disabling controls");
  h.get("audio-scene-afternoon").fire("change"); h.get("music-play").fire("click"); await flush(); check(h.timers.size===1, "synth still usable after decoder failure"); h.api.stop();
  console.log("AudioProbe: " + checks + " PASS, 0 FAIL (isolated logic, no browser or listening claim)");
})().catch(error => { console.error(error); process.exitCode = 1; });
