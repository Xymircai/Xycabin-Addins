/* Online recordings load separately. Offline pages keep their embedded MP3. */
function createCabinAudio(data, doc, win, readRecording) {
  "use strict";
  var T = data.text, cfg = data.sound, bg = data.background;
  var el = function (name) { return doc.getElementById(name); };
  var AudioClass = win.AudioContext || win.webkitAudioContext;
  var ctx = null, master = null, effects = null, ambience = null;
  var enabled = cfg.enabled, fxVolume = cfg.gain / cfg.max_gain * 100;
  var bgVolume = bg.volume * 100, scene = bg.default_scene, muted = false;
  var playing = false, failure = false, fxEpoch = 0, musicEpoch = 0, lastClick = -Infinity;
  var pulses = new Set(), group = null, pending = false, offset = 0, decoded = {};
  var fallbackEligible = false, resumeRequest = null;
  var button = el("sound-toggle"), panel = el("audio-panel");
  var tracks = bg.scenes;
  var disc = el("vinyl"), seek = el("music-seek"), drag = null, frame = null;
  var beatSeconds = 60 / 68, loopSeconds = 32 * beatSeconds, durations = {};
  function clock(seconds) {
    return Math.floor(seconds / 60) + ":" + String(Math.floor(seconds % 60)).padStart(2, "0");
  }
  function duration() {
    var track = tracks.find(function (item) { return item.id === scene; });
    if (!track) return 0;
    return track.audio_url || track.audio_base64 ? durations[scene] || 0 : loopSeconds;
  }
  function position() {
    return group ? (group.offset + ctx.currentTime - group.started) % group.length : offset;
  }
  function showPosition() {
    var length = duration(), time = drag ? drag.time : position();
    seek.disabled = !length || pending || !AudioClass;
    seek.max = length || 1;
    seek.value = time;
    seek.setAttribute("aria-valuetext", clock(time) + (length ? " / " + clock(length) : ""));
    el("music-elapsed").textContent = clock(time);
    el("music-duration").textContent = length ? clock(length) : "--:--";
    disc.style.transform = "rotate(" + time * 60 + "deg)";
    disc.setAttribute("data-ready", String(!seek.disabled));
    panel.style.setProperty?.("--played", (length ? time / length * 100 : 0) + "%");
    if (!panel.hidden && playing && !drag && frame === null && win.requestAnimationFrame) {
      frame = win.requestAnimationFrame(function () { frame = null; showPosition(); });
    }
  }
  function commitSeek(time, resume) {
    var length = duration();
    if (!length) return;
    if (playing) stopMusic();
    offset = Math.max(0, Math.min(time, length - 0.01));
    if (resume) startMusic(false, false);
    else showPosition();
  }
  seek.addEventListener("input", function () {
    if (!drag) drag = {time: position(), resume: playing};
    drag.time = Number(seek.value);
    showPosition();
  });
  function releaseSeek() {
    if (!drag) return;
    var previous = drag;
    drag = null;
    commitSeek(previous.time, previous.resume);
  }
  seek.addEventListener("change", releaseSeek);
  seek.addEventListener("blur", releaseSeek);
  function angle(event) {
    var rect = disc.getBoundingClientRect();
    return Math.atan2(event.clientY - rect.top - rect.height / 2, event.clientX - rect.left - rect.width / 2);
  }
  disc.addEventListener("pointerdown", function (event) {
    if (drag || seek.disabled || event.button !== 0) return;
    disc.setPointerCapture(event.pointerId);
    drag = {id: event.pointerId, angle: angle(event), time: position(), resume: playing};
    if (playing) stopMusic();
  });
  disc.addEventListener("pointermove", function (event) {
    if (!drag || drag.id !== event.pointerId) return;
    var next = angle(event), delta = next - drag.angle;
    drag.angle = next;
    var seconds = Math.atan2(Math.sin(delta), Math.cos(delta)) * 3 / Math.PI;
    drag.time = Math.max(0, Math.min(duration(), drag.time + seconds));
    showPosition();
  });
  disc.addEventListener("lostpointercapture", function (event) {
    if (drag && drag.id === event.pointerId) releaseSeek();
  });
  if (!tracks.some(function (track) { return track.id === scene; })) scene = tracks[0]?.id || "";
  function validVolume(value) { return typeof value === "number" && Number.isFinite(value) && value >= 0 && value <= 100; }
  try {
    var saved = JSON.parse(win.localStorage.getItem("xy-home-audio") || "null");
    if (saved && typeof saved === "object") {
      var divisor = saved.version === 2 ? 1 : 2;
      if (validVolume(saved.effects)) fxVolume = saved.effects / divisor;
      if (validVolume(saved.background)) bgVolume = saved.background / divisor;
      if (tracks.some(function (s) { return s.id === saved.scene; })) scene = saved.scene;
      if (typeof saved.muted === "boolean") muted = saved.muted;
    }
  } catch (error) { /* Storage is optional, including on file:// pages. */ }
  // Malformed new preferences must not discard an existing explicit mute.
  try {
    var legacy = win.localStorage.getItem("xy-home-sound");
    if (legacy === "on" || legacy === "off") enabled = legacy === "on";
  } catch (error) {}
  function remember() {
    try {
      win.localStorage.setItem("xy-home-sound", enabled ? "on" : "off");
      win.localStorage.setItem("xy-home-audio", JSON.stringify({version: 2, effects: fxVolume, background: bgVolume, scene: scene, muted: muted}));
    } catch (error) {}
  }
  function smooth(param, value) {
    param.cancelScheduledValues(ctx.currentTime);
    param.setTargetAtTime(value, ctx.currentTime, 0.015);
  }
  function levels() {
    if (!ctx || ctx.state === "closed") return;
    smooth(master.gain, muted ? 0 : 1);
    smooth(effects.gain, enabled ? cfg.max_gain * fxVolume / 100 : 0);
    smooth(ambience.gain, bg.max_gain * bgVolume / 100);
  }
  function state() {
    el("effects-enabled").checked = enabled;
    el("effects-volume").value = fxVolume;
    el("background-volume").value = bgVolume;
    el("effects-value").textContent = Number(fxVolume.toFixed(2)) + "%";
    el("background-value").textContent = Number(bgVolume.toFixed(2)) + "%";
    el("music-play").textContent = playing || pending ? T.music_pause : T.music_play;
    el("music-play").setAttribute("aria-pressed", String(playing || pending));
    el("audio-mute").textContent = muted ? T.audio_unmute : T.audio_mute;
    el("audio-mute").setAttribute("aria-pressed", String(muted));
    var selected = tracks.find(function (s) { return s.id === scene; });
    el("music-title").textContent = selected?.name || T.audio_empty;
    var running = playing && ctx?.state === "running";
    panel.setAttribute("data-playing", String(running));
    el("music-play").setAttribute("aria-label", el("music-play").textContent);
    el("music-prev").setAttribute("aria-label", T.audio_previous);
    el("music-next").setAttribute("aria-label", T.audio_next);
    showPosition();
    el("audio-status").textContent = !AudioClass ? T.sound_unavailable : !selected ? T.audio_empty : failure ? T.audio_failure :
      pending ? T.audio_starting : running ? (muted || bgVolume === 0 ? T.audio_muted + " · " : "") + T.audio_playing : T.audio_paused;
    var silent = muted || (playing && bgVolume === 0);
    var mode = silent ? "muted" : pending ? "loading" : running ? "playing" : "paused";
    button.setAttribute("data-sound", mode);
    var description = silent ? T.audio_muted : el("audio-status").textContent;
    if (mode === "playing") description += " · " + selected.name;
    button.title = [T.audio_title, description, T.audio_controls_hint].join(" · ");
    button.setAttribute("aria-label", button.title);
    tracks.forEach(function (s) { el("audio-scene-" + s.id).checked = scene === s.id; });
    ["audio-mute", "effects-enabled", "effects-volume", "background-volume"].forEach(function (name) { el(name).disabled = !AudioClass; });
    el("music-play").disabled = !AudioClass || !selected;
    el("music-prev").disabled = el("music-next").disabled = !AudioClass || tracks.length < 2;
  }
  function ready(automatic) {
    if (!ctx || ctx.state === "closed") {
      try {
        ctx = new AudioClass();
        ctx.addEventListener?.("statechange", state);
        master = ctx.createGain(); effects = ctx.createGain(); ambience = ctx.createGain();
        var limiter = ctx.createDynamicsCompressor();
        limiter.threshold.value = -10; limiter.knee.value = 14; limiter.ratio.value = 4;
        master.connect(limiter); limiter.connect(ctx.destination);
        effects.connect(master); ambience.connect(master); levels();
      } catch (error) {
        var broken = ctx; ctx = master = effects = ambience = null;
        try { if (broken) Promise.resolve(broken.close()).catch(function () {}); } catch (closeError) {}
        throw error;
      }
    }
    // resume() must be invoked inside the trusted event, before asynchronous decoding.
    if (automatic || ctx.state === "running") return Promise.resolve();
    if (resumeRequest) return resumeRequest;
    var request = Promise.resolve(ctx.resume()); resumeRequest = request;
    function complete() { if (resumeRequest === request) resumeRequest = null; }
    request.then(complete, complete); return request;
  }
  function stopEffects() {
    fxEpoch++;
    pulses.forEach(function (p) { try { p.osc.stop(); } catch (error) {} p.osc.disconnect(); p.gain.disconnect(); });
    pulses.clear();
  }
  function failed() { failure = true; state(); }
  function click() {
    if (!AudioClass || !enabled || muted || fxVolume === 0) return;
    var stamp = win.performance.now(); if (stamp - lastClick < 100) return;
    lastClick = stamp; var epoch = fxEpoch;
    try {
      Promise.resolve(ready()).then(function () {
        if (epoch !== fxEpoch || !enabled || muted || fxVolume === 0 || ctx.state !== "running") return;
        var osc = ctx.createOscillator(), gain = ctx.createGain(), now = ctx.currentTime, duration = cfg.duration_ms / 1000;
        var pulse = {osc: osc, gain: gain};
        osc.type = cfg.waveform; osc.frequency.setValueAtTime(cfg.frequency_hz, now);
        gain.gain.setValueAtTime(0.0001, now); gain.gain.linearRampToValueAtTime(1, now + 0.004);
        gain.gain.exponentialRampToValueAtTime(0.0001, now + duration);
        osc.connect(gain); gain.connect(effects); pulses.add(pulse);
        osc.onended = function () { osc.disconnect(); gain.disconnect(); pulses.delete(pulse); };
        osc.start(now); osc.stop(now + duration); failure = false; state();
      }).catch(failed);
    } catch (error) { failed(); }
  }
  function dispose(g) {
    if (!g) return; win.clearInterval(g.timer);
    g.sources.forEach(function (source) { try { source.stop(); } catch (error) {} });
    g.nodes.forEach(function (n) { try { n.disconnect(); } catch (error) {} });
    g.sources.clear(); g.nodes.clear();
  }
  function stopMusic(reset, preserveFallback) {
    if (!preserveFallback) fallbackEligible = false;
    if (group) offset = position();
    if (reset) drag = null;
    if (reset) offset = 0;
    musicEpoch++; pending = false; playing = false; dispose(group); group = null; state();
  }
  function soundscape(buffer) {
    var g = {nodes: new Set(), sources: new Set(), timer: null};
    function own(n) { g.nodes.add(n); return n; }
    var bus = own(ctx.createGain()); bus.gain.setValueAtTime(0, ctx.currentTime);
    bus.gain.linearRampToValueAtTime(1, ctx.currentTime + 0.18); bus.connect(ambience);
    function tone(frequency, when, length, amount, wave) {
      var osc = own(ctx.createOscillator()), envelope = own(ctx.createGain());
      osc.type = wave || "sine"; osc.frequency.setValueAtTime(frequency, when);
      envelope.gain.setValueAtTime(0.0001, when);
      envelope.gain.exponentialRampToValueAtTime(amount, when + 0.025);
      envelope.gain.exponentialRampToValueAtTime(0.0001, when + length);
      osc.connect(envelope); envelope.connect(bus); g.sources.add(osc);
      osc.onended = function () { osc.disconnect(); envelope.disconnect(); g.sources.delete(osc); g.nodes.delete(osc); g.nodes.delete(envelope); };
      osc.start(when); osc.stop(when + length + 0.03);
    }
    function hz(midi) { return 440 * Math.pow(2, (midi - 69) / 12); }
    g.length = buffer ? buffer.duration : loopSeconds;
    g.offset = offset % g.length;
    g.started = ctx.currentTime;
    var beat = Math.ceil(g.offset / beatSeconds), horizon = 4;
    var next = g.started + 0.05 + beat * beatSeconds - g.offset;
    var chords = [[53,57,60,65],[50,53,57,62],[46,53,58,62],[48,55,60,64]];
    var melody = [69,72,74,72,69,67,65,67,69,65,62,65,67,69,72,69];
    function schedule() {
      if (ctx.state !== "running") return;
      if (next < ctx.currentTime) next = ctx.currentTime + 0.04;
      while (next < ctx.currentTime + horizon) {
        var chord = chords[Math.floor(beat / 8) % chords.length];
        tone(hz(chord[beat % 4]), next, 2.7, 0.29, "triangle");
        if (beat % 2 === 0) tone(hz(melody[Math.floor(beat / 2) % melody.length]), next + 0.1, 1.8, 0.2);
        if (beat % 8 === 0) tone(hz(chord[0] - 12), next, 4.5, 0.22);
        next += beatSeconds; beat++;
      }
    }
    try {
      if (buffer) {
        var source = own(ctx.createBufferSource()); source.buffer = buffer; source.loop = true;
        source.connect(bus); g.sources.add(source); g.buffer = buffer;
        durations[scene] = buffer.duration;
        source.start(0, g.offset); return g;
      }
      schedule(); g.timer = win.setInterval(function () { try { schedule(); } catch (error) { stopMusic(); failed(); } }, 300);
      return g;
    } catch (error) { dispose(g); throw error; }
  }
  function recording(selected) {
    if (!selected.audio_base64 && !selected.audio_url) return Promise.resolve(null);
    if (!decoded[selected.id]) {
      function decode(buffer) {
        return new Promise(function (resolve, reject) { ctx.decodeAudioData(buffer, resolve, reject); });
      }
      var recording;
      if (selected.audio_url) {
        recording = readRecording(selected.audio_url).then(decode);
      } else {
        var binary = win.atob(selected.audio_base64), bytes = new Uint8Array(binary.length);
        for (var i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
        recording = decode(bytes.buffer);
      }
      var pendingRecording = recording.catch(function (error) {
        if (decoded[selected.id] === pendingRecording) delete decoded[selected.id];
        throw error;
      });
      decoded[selected.id] = pendingRecording;
    }
    return decoded[selected.id];
  }
  function startMusic(unmute, automatic, fromInteraction) {
    var selected = tracks.find(function (s) { return s.id === scene; });
    if (!selected) return;
    fallbackEligible = false;
    var epoch = ++musicEpoch; pending = true; failure = false; state();
    function reject(error) {
      if (epoch !== musicEpoch) return;
      stopMusic(false, true);
      fallbackEligible = !!(automatic && !error && ctx && ctx.state === "suspended" &&
        bg.autoplay && bg.play_on_first_interaction && !muted && bgVolume > 0);
      if (!automatic && !fromInteraction) failed();
    }
    try {
      Promise.resolve(ready(automatic)).then(function () {
        if (epoch !== musicEpoch || !pending) return;
        if (ctx.state !== "running") { reject(); return; }
        return recording(selected).then(function (buffer) {
          if (epoch !== musicEpoch || !pending) return;
          if (ctx.state !== "running" || (automatic && (muted || bgVolume === 0))) { reject(); return; }
          var old = group; group = soundscape(buffer); dispose(old);
          pending = false; playing = true; if (unmute) muted = false;
          levels(); remember(); state();
        });
      }).catch(reject);
    } catch (error) { reject(error); }
  }
  function chooseScene(next) {
    if (scene === next) return;
    var resume = playing || pending;
    delete decoded[scene];
    stopMusic(true); scene = next; remember();
    if (resume) startMusic(false, false);
    else state();
  }
  function stepScene(direction) {
    if (tracks.length < 2) return;
    var index = tracks.findIndex(function (track) { return track.id === scene; });
    chooseScene(tracks[(index + direction + tracks.length) % tracks.length].id);
  }
  tracks.forEach(function (s) {
    var label = doc.createElement("label"), radio = doc.createElement("input"), text = doc.createElement("span"), name = doc.createElement("strong"), note = doc.createElement("small");
    label.className = "audio-scene";
    radio.className = "sr"; radio.type = "radio"; radio.name = "audio-scene"; radio.id = "audio-scene-" + s.id; radio.value = s.id;
    name.textContent = s.name; note.textContent = s.description;
    text.appendChild(name); if (s.description) text.appendChild(note);
    label.appendChild(radio); label.appendChild(text); el("audio-scenes").appendChild(label);
    radio.addEventListener("change", function () { chooseScene(s.id); });
  });
  el("audio-playlist").hidden = !tracks.length;
  function closePanel(restore) { panel.hidden = true; button.setAttribute("aria-expanded", "false"); if (restore) button.focus(); }
  button.setAttribute("aria-label", T.audio_title); button.setAttribute("aria-controls", "audio-panel"); button.setAttribute("aria-expanded", "false");
  button.addEventListener("click", function () { panel.hidden = !panel.hidden; showPosition(); button.setAttribute("aria-expanded", String(!panel.hidden)); });
  el("audio-close").addEventListener("click", function () { closePanel(true); });
  doc.addEventListener("click", function (e) { if (!panel.hidden && !panel.contains(e.target) && !button.contains(e.target)) closePanel(false); });
  doc.addEventListener("keydown", function (e) { if (e.key === "Escape" && !panel.hidden) { closePanel(true); e.preventDefault(); } });
  el("music-play").addEventListener("click", function () { if (playing || pending) stopMusic(); else startMusic(true, false); });
  el("music-prev").addEventListener("click", function () { stepScene(-1); });
  el("music-next").addEventListener("click", function () { stepScene(1); });
  el("audio-mute").addEventListener("click", function () { fallbackEligible = false; muted = !muted; if (muted) { stopEffects(); if (pending) stopMusic(); } levels(); remember(); state(); });
  el("effects-enabled").addEventListener("change", function () { enabled = this.checked; if (!enabled) stopEffects(); levels(); remember(); state(); });
  ["effects", "background"].forEach(function (kind) {
    el(kind + "-volume").addEventListener("input", function () {
      var value = Number(this.value); if (!validVolume(value)) return;
      if (kind === "effects") { fxVolume = value; if (value === 0) stopEffects(); } else { bgVolume = value; if (value === 0) { fallbackEligible = false; if (pending) stopMusic(); } }
      levels(); remember(); state();
    });
  });
  win.addEventListener("pagehide", function () { stopMusic(true); stopEffects(); });
  remember(); state();
  if (bg.autoplay && AudioClass && !muted && bgVolume > 0) startMusic(false, true);
  return {click: click, interaction: function (event) {
    if (!event || event.isTrusted !== true || !fallbackEligible || playing || pending || muted || bgVolume === 0) return;
    fallbackEligible = false; startMusic(false, false, true);
  }, stop: function () { stopMusic(); stopEffects(); }};
}
