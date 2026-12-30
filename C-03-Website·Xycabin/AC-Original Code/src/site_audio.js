/* Online recordings stream via MSE / Range with head-chunk prewarm. Offline pages keep embedded MP3. */
function createCabinAudio(data, doc, win, readRecording, streamRecording) {
  "use strict";
  var T = data.text, cfg = data.sound, bg = data.background;
  var el = function (name) { return doc.getElementById(name); };
  var AudioClass = win.AudioContext || win.webkitAudioContext;
  var ctx = null, master = null, effects = null, ambience = null;
  var enabled = cfg.enabled, fxVolume = cfg.gain / cfg.max_gain * 100;
  var bgVolume = bg.volume * 100, scene = bg.default_scene, muted = false, playMode = "list";
  var defaultsRev = Number(bg.defaults_revision || 0), userVolume = false;
  var modeOrder = ["list", "single", "shuffle", "sequence"], modeLabels = {list: "列表循环", single: "单曲循环", shuffle: "随机播放", sequence: "顺序播放"};
  var userMode = false, userAuto = false, autoPlay = !!bg.autoplay, manualPlayback = false;
  if (modeOrder.includes(bg.mode)) playMode = bg.mode;
  function repeatTrack() { return playMode === "single" || (playMode !== "sequence" && tracks.length < 2); }
  var playing = false, failure = false, fxEpoch = 0, musicEpoch = 0, lastClick = -Infinity;
  var pulses = new Set(), group = null, loadingGroup = null, pausedGroup = null, pending = false, pendingVisual = false;
  var pendingVisualTimer = null, nextPrewarmTimer = null, bootPrewarmTimer = null, offset = 0, decoded = {};
  var headCache = new Map(), headPending = new Map(), warmStandby = null;
  var fallbackEligible = false, resumeRequest = null;
  var startupTimer = null, recoverTimer = null, lastEffect = 0;
  var engineError = "音频设备未响应，请点击播放重试";
  var blockedError = "浏览器限制了播放，请点击播放";
  var streamError = "曲目加载失败，请重试或切换曲目";
  var button = el("sound-toggle"), panel = el("audio-panel");
  var tracks = bg.scenes.slice();
  var builtinById = new Map(tracks.map(function (t) { return [t.id, Object.assign({}, t)]; }));
  var disc = el("vinyl"), seek = el("music-seek"), drag = null, frame = null;
  var beatSeconds = 60 / 68, loopSeconds = 32 * beatSeconds, durations = {};
  tracks.forEach(function (t) { if (Number(t.duration) > 0) durations[t.id] = Number(t.duration); });
  var synthSpecs = {
    velvet_jazz: {length: 78, bpm: 96, stepDiv: 2, filterHz: 1850},
    graceful_nocturne: {length: 78, bpm: 66, stepDiv: 2, filterHz: 1650},
    sunny_stroll: {length: 72, bpm: 108, stepDiv: 2, filterHz: 2500},
    afternoon: {length: loopSeconds, bpm: 68, stepDiv: 1, filterHz: 2200}
  };
  var modeBtn = doc.createElement("button");
  modeBtn.id = "music-mode"; modeBtn.type = "button"; modeBtn.className = "music-mode-btn";
  var playbackRow = el("music-next").parentElement || el("music-next").parent;
  if (playbackRow && playbackRow.appendChild) playbackRow.appendChild(modeBtn);
  var autoBtn = doc.createElement("button");
  autoBtn.id = "music-auto"; autoBtn.type = "button"; autoBtn.className = "music-mode-btn";
  if (playbackRow && playbackRow.appendChild) playbackRow.appendChild(autoBtn);
  autoBtn.addEventListener("click", function () {
    userAuto = true; autoPlay = !autoPlay;
    if (!autoPlay) fallbackEligible = false;
    remember(); state();
  });
  function clock(seconds) {
    return Math.floor(seconds / 60) + ":" + String(Math.floor(seconds % 60)).padStart(2, "0");
  }
  function synthDuration(id) {
    return (synthSpecs[id] || synthSpecs.afternoon).length;
  }
  function duration() {
    var track = tracks.find(function (item) { return item.id === scene; });
    if (!track) return 0;
    return track.audio_url || track.audio_base64 ? durations[scene] || Number(track.duration) || 0 : synthDuration(track.id);
  }
  function position() {
    if (!group) return offset;
    if (group.media) {
      var cur = Number(group.media.currentTime);
      return Number.isFinite(cur) ? cur : group.offset;
    }
    var elapsed = group.offset + ctx.currentTime - group.started;
    if (repeatTrack()) return elapsed % group.length;
    return Math.min(group.length, Math.max(0, elapsed));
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
    var target = Math.max(0, Math.min(time, length - 0.05));
    if (group && group.media && playing && resume) {
      offset = target;
      group.offset = target;
      if (typeof group.seekTo === "function") group.seekTo(target);
      else { try { group.media.currentTime = target; } catch (error) {} }
      showPosition();
      return;
    }
    if (playing) stopMusic(true);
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
      var keepVolume = defaultsRev === 0 || saved.defaults_revision === defaultsRev || saved.user_volume === true;
      if (keepVolume) {
        if (validVolume(saved.effects)) fxVolume = saved.effects / divisor;
        if (validVolume(saved.background)) bgVolume = saved.background / divisor;
        if (saved.user_volume === true) userVolume = true;
      }
      if (tracks.some(function (s) { return s.id === saved.scene; })) scene = saved.scene;
      if (typeof saved.muted === "boolean") muted = saved.muted;
      // Legacy clients persisted "list" even when the visitor never changed it.
      userMode = saved.user_mode === true || (saved.user_mode === undefined && saved.mode !== "list" && modeOrder.includes(saved.mode));
      if (userMode && modeOrder.includes(saved.mode)) playMode = saved.mode;
      userAuto = saved.user_auto === true && typeof saved.autoplay === "boolean";
      if (userAuto) autoPlay = saved.autoplay;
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
      win.localStorage.setItem("xy-home-audio", JSON.stringify({version: 2, effects: fxVolume, background: bgVolume, scene: scene, muted: muted, mode: playMode, user_mode: userMode, autoplay: autoPlay, user_auto: userAuto, user_volume: userVolume, defaults_revision: defaultsRev}));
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
    var showPending = pending && pendingVisual;
    panel.setAttribute("data-playing", String(running));
    el("music-play").setAttribute("aria-label", el("music-play").textContent);
    el("music-prev").setAttribute("aria-label", T.audio_previous);
    el("music-next").setAttribute("aria-label", T.audio_next);
    showPosition();
    el("audio-status").textContent = !AudioClass ? T.sound_unavailable : !selected ? T.audio_empty : failure ? failure :
      showPending ? T.audio_starting : running ? (muted || bgVolume === 0 ? T.audio_muted + " · " : "") + T.audio_playing : T.audio_paused;
    var silent = muted || (playing && bgVolume === 0);
    var mode = silent ? "muted" : showPending ? "loading" : running ? "playing" : "paused";
    button.setAttribute("data-sound", mode);
    try { if (doc.documentElement && doc.documentElement.dataset) delete doc.documentElement.dataset.initialAudio; } catch (error) {}
    var description = silent ? T.audio_muted : el("audio-status").textContent;
    if (mode === "playing") description += " · " + selected.name;
    autoBtn.textContent = autoPlay ? "自动播放 · 开" : "自动播放 · 关";
    autoBtn.setAttribute("aria-pressed", String(autoPlay));
    autoBtn.title = "下次进入网站时自动播放";
    button.setAttribute("data-resume", fallbackEligible ? "yes" : "no");
    button.title = fallbackEligible ? "浏览器已暂停自动播放，点击页面开启声音" : [T.audio_title, description, T.audio_controls_hint].join(" · ");
    button.setAttribute("aria-label", button.title);
    tracks.forEach(function (s) {
      var radio = el("audio-scene-" + s.id);
      if (radio) radio.checked = scene === s.id;
    });
    ["audio-mute", "effects-enabled", "effects-volume", "background-volume"].forEach(function (name) { el(name).disabled = !AudioClass; });
    el("music-play").disabled = !AudioClass || !selected;
    el("music-prev").disabled = el("music-next").disabled = !AudioClass || tracks.length < 2;
    modeBtn.textContent = modeLabels[playMode] || modeLabels.list;
    modeBtn.disabled = !AudioClass;
    modeBtn.setAttribute("data-mode", playMode);
    modeBtn.setAttribute("aria-label", "播放模式：" + modeBtn.textContent);
    modeBtn.title = "点击切换播放模式（当前：" + modeBtn.textContent + "）";
  }
  function cancelRecovery() {
    if (recoverTimer !== null) win.clearTimeout(recoverTimer);
    recoverTimer = null;
  }
  function retireContext() {
    var old = ctx;
    cancelRecovery();
    if (resumeRequest) resumeRequest.cancel();
    stopEffects();
    dispose(pausedGroup); pausedGroup = null;
    ctx = master = effects = ambience = null;
    try { if (old && old.state !== "closed") Promise.resolve(old.close()).catch(function () {}); } catch (error) {}
  }
  // Keep a paused track paused. Only recover playback interrupted by the device/browser.
  function checkOutput() {
    cancelRecovery();
    // Some devices only report a running context after the initial autoplay check.
    if (fallbackEligible && !failure && !playing && !pending && !doc.hidden && ctx?.state === "running") {
      startMusic(false, true);
      return;
    }
    if (!playing || !ctx || ctx.state === "running" || doc.hidden || muted || !bgVolume || !win.setTimeout) return;
    recoverTimer = win.setTimeout(function () {
      recoverTimer = null;
      if (!playing || !ctx || ctx.state === "running" || doc.hidden || muted || !bgVolume) return;
      stopMusic(false, true);
      retireContext();
      startMusic(false, false);
    }, 500);
  }
  function ready(automatic) {
    if (!ctx || ctx.state === "closed") {
      if (ctx) retireContext();
      try {
        ctx = new AudioClass();
        var owner = ctx;
        ctx.addEventListener?.("statechange", function () {
          if (ctx !== owner) return;
          // The device can report running before the resume promise settles.
          if (owner.state === "running" && resumeRequest) resumeRequest.running();
          state(); checkOutput();
        });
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
    if (resumeRequest) return resumeRequest.promise;
    var active = ctx, ticket = {}, timer;
    resumeRequest = ticket;
    ticket.promise = new Promise(function (resolve, reject) {
      function finish(error) {
        if (resumeRequest !== ticket) return;
        resumeRequest = null;
        if (timer != null) win.clearTimeout(timer);
        if (error) reject(error); else resolve();
      }
      ticket.running = function () { finish(); };
      ticket.cancel = function () { finish(new Error("canceled")); };
      if (win.setTimeout) timer = win.setTimeout(function () {
        if (active.state === "running") { finish(); return; }
        finish(new Error(engineError));
      }, 3000);
      try { Promise.resolve(active.resume()).then(function () { finish(); }, finish); }
      catch (error) { finish(error); }
    });
    return ticket.promise;
  }
  function stopEffects() {
    fxEpoch++;
    pulses.forEach(function (p) { try { p.osc.stop(); } catch (error) {} p.osc.disconnect(); p.gain.disconnect(); });
    pulses.clear();
  }
  function failed(message) { failure = message || T.audio_failure; state(); }
  function click() {
    if (!AudioClass || !enabled || muted || fxVolume === 0) return;
    var stamp = win.performance.now(); if (stamp - lastClick < 100) return;
    lastClick = stamp; var effectId = ++lastEffect, epoch = fxEpoch;
    function effectFailed(error) {
      if (epoch !== fxEpoch || effectId !== lastEffect || pending || playing) return;
      if (error?.message === engineError) retireContext();
      if (!failure) failed(error?.name === "NotAllowedError" ? blockedError : engineError);
    }
    try {
      if (ctx?.state === "closed" && playing) {
        stopMusic(false, true);
        startMusic(false, false);
      }
      var available = ready();
      epoch = fxEpoch;
      Promise.resolve(available).then(function () {
        if (epoch !== fxEpoch || effectId !== lastEffect || win.performance.now() - stamp > 250 ||
            !enabled || muted || fxVolume === 0 || ctx?.state !== "running") return;
        var osc = ctx.createOscillator(), gain = ctx.createGain(), now = ctx.currentTime, dur = cfg.duration_ms / 1000;
        var pulse = {osc: osc, gain: gain};
        osc.type = cfg.waveform; osc.frequency.setValueAtTime(cfg.frequency_hz, now);
        gain.gain.setValueAtTime(0.0001, now); gain.gain.linearRampToValueAtTime(1, now + 0.004);
        gain.gain.exponentialRampToValueAtTime(0.0001, now + dur);
        osc.connect(gain); gain.connect(effects); pulses.add(pulse);
        osc.onended = function () { osc.disconnect(); gain.disconnect(); pulses.delete(pulse); };
        osc.start(now); osc.stop(now + dur);
      }).catch(effectFailed);
    } catch (error) { effectFailed(error); }
  }
  function clearWarmStandby() {
    if (!warmStandby) return;
    try {
      warmStandby.media.onloadedmetadata = warmStandby.media.onerror = null;
      warmStandby.media.pause();
      warmStandby.media.removeAttribute("src");
      warmStandby.media.load();
    } catch (error) {}
    warmStandby = null;
  }
  function dispose(g) {
    if (!g) return; g.stopped = true; win.clearInterval(g.timer);
    if (g.abortCtrl) {
      try { g.abortCtrl.abort(); } catch (error) {}
      g.abortCtrl = null;
    }
    if (g.media) {
      try {
        g.media.onloadedmetadata = g.media.ondurationchange = g.media.onended = g.media.onerror = null;
        g.media.pause();
        g.media.removeAttribute("src");
        g.media.load();
      } catch (error) {}
      g.media = null;
    }
    if (g.objUrl && win.URL && win.URL.revokeObjectURL) {
      try { win.URL.revokeObjectURL(g.objUrl); } catch (error) {}
      g.objUrl = "";
    }
    g.ms = null;
    g.sources.forEach(function (source) { try { source.onended = null; source.stop(); } catch (error) {} });
    g.nodes.forEach(function (n) { try { n.disconnect(); } catch (error) {} });
    g.sources.clear(); g.nodes.clear();
  }
  function clearPendingTimer() {
    if (startupTimer !== null) win.clearTimeout(startupTimer);
    startupTimer = null;
    if (pendingVisualTimer !== null && win.clearTimeout) {
      win.clearTimeout(pendingVisualTimer);
      pendingVisualTimer = null;
    }
  }
  function clearNextPrewarm() {
    if (nextPrewarmTimer !== null && win.clearTimeout) {
      win.clearTimeout(nextPrewarmTimer);
      nextPrewarmTimer = null;
    }
  }
  function stopMusic(reset, preserveFallback) {
    cancelRecovery();
    if (pending && resumeRequest) { stopEffects(); resumeRequest.cancel(); }
    if (!preserveFallback) fallbackEligible = false;
    if (group) offset = position();
    if (reset) drag = null;
    if (reset) offset = 0;
    musicEpoch++; pending = false; pendingVisual = false; playing = false;
    clearPendingTimer();
    clearNextPrewarm();
    dispose(loadingGroup); loadingGroup = null;
    if (!reset && !preserveFallback && group && group.media && !group.stopped && !muted && bgVolume > 0) {
      try { group.media.pause(); } catch (error) {}
      dispose(pausedGroup);
      pausedGroup = group;
      group = null;
      state();
      return;
    }
    dispose(pausedGroup); pausedGroup = null;
    dispose(group); group = null; state();
  }
  function nextAutoScene() {
    if (tracks.length < 2 || playMode === "single" ||
        (playMode === "sequence" && scene === tracks.at(-1)?.id)) return scene;
    if (playMode === "shuffle") {
      var others = tracks.filter(function (t) { return t.id !== scene; });
      return others[Math.floor(Math.random() * others.length)].id;
    }
    var index = tracks.findIndex(function (track) { return track.id === scene; });
    return tracks[(index + 1) % tracks.length].id;
  }
  function advanceAfterEnd(endedGroup) {
    if (!group || group !== endedGroup || endedGroup.stopped || !playing) return;
    if (playMode === "sequence" && scene === tracks.at(-1)?.id) {
      stopMusic(true); scene = tracks[0].id; remember(); state(); return;
    }
    endedGroup.stopped = true;
    var nextId = nextAutoScene();
    if (nextId === scene) {
      stopMusic(true);
      startMusic(false, false);
    } else {
      chooseScene(nextId);
    }
  }
  function soundscape(buffer, trackId) {
    var g = {nodes: new Set(), sources: new Set(), timer: null, stopped: false, bufferSource: null};
    function own(n) { g.nodes.add(n); return n; }
    var bus = own(ctx.createGain()); bus.gain.setValueAtTime(0, ctx.currentTime);
    bus.gain.linearRampToValueAtTime(1, ctx.currentTime + 0.18);
    if (buffer) {
      bus.connect(ambience);
    } else {
      var spec0 = synthSpecs[trackId] || synthSpecs.afternoon;
      var toneFilter = own(ctx.createBiquadFilter());
      toneFilter.type = "lowpass"; toneFilter.frequency.setValueAtTime(spec0.filterHz || 2000, ctx.currentTime);
      bus.connect(toneFilter); toneFilter.connect(ambience);
    }
    function tone(frequency, when, length, amount, wave, attack) {
      var osc = own(ctx.createOscillator()), envelope = own(ctx.createGain());
      var atk = attack || 0.025;
      osc.type = wave || "sine"; osc.frequency.setValueAtTime(frequency, when);
      envelope.gain.setValueAtTime(0.0001, when);
      envelope.gain.exponentialRampToValueAtTime(Math.max(0.0002, amount), when + atk);
      envelope.gain.exponentialRampToValueAtTime(0.0001, when + Math.max(atk + 0.02, length));
      osc.connect(envelope); envelope.connect(bus); g.sources.add(osc);
      osc.onended = function () { osc.disconnect(); envelope.disconnect(); g.sources.delete(osc); g.nodes.delete(osc); g.nodes.delete(envelope); };
      osc.start(when); osc.stop(when + length + 0.04);
    }
    var noiseBuffer = null;
    function brush(when, length, amount, cutoff) {
      if (!ctx.createBuffer) return;
      if (!noiseBuffer) {
        var sr = ctx.sampleRate || 44100, len = Math.max(64, Math.floor(sr * 0.08));
        noiseBuffer = ctx.createBuffer(1, len, sr);
        var ch = noiseBuffer.getChannelData(0);
        for (var i = 0; i < len; i++) ch[i] = (Math.random() * 2 - 1) * Math.exp(-i / (len * 0.35));
      }
      var src = own(ctx.createBufferSource()), flt = own(ctx.createBiquadFilter()), env = own(ctx.createGain());
      src.buffer = noiseBuffer; flt.type = "highpass"; flt.frequency.setValueAtTime(cutoff || 4200, when);
      env.gain.setValueAtTime(0.0001, when);
      env.gain.exponentialRampToValueAtTime(Math.max(0.0002, amount), when + 0.006);
      env.gain.exponentialRampToValueAtTime(0.0001, when + length);
      src.connect(flt); flt.connect(env); env.connect(bus); g.sources.add(src);
      src.onended = function () { src.disconnect(); flt.disconnect(); env.disconnect(); g.sources.delete(src); g.nodes.delete(src); g.nodes.delete(flt); g.nodes.delete(env); };
      src.start(when); src.stop(when + length + 0.02);
    }
    function hz(midi) { return 440 * Math.pow(2, (midi - 69) / 12); }
    var spec = synthSpecs[trackId] || synthSpecs.afternoon;
    g.length = buffer ? buffer.duration : spec.length;
    g.offset = offset % g.length;
    g.started = ctx.currentTime;
    var stepSec = (60 / spec.bpm) / spec.stepDiv;
    var step = Math.ceil(g.offset / stepSec), horizon = 3.2;
    var next = g.started + 0.05 + step * stepSec - g.offset;
    var jazzChords = [
      [55,58,62,65,69],[48,52,55,58,62],[53,57,60,64,67],[50,53,57,60,64],
      [55,58,62,65,69],[48,52,55,58,64],[57,60,64,67],[50,54,57,60,63],
      [58,62,65,69],[58,61,65,68],[57,60,64,67],[50,54,57,60,64],
      [55,58,62,65,69],[48,52,55,58,62],[53,57,60,64,67],[48,55,58,62,64]
    ];
    var jazzBass = [
      [43,46,50,49],[48,47,45,44],[41,45,48,47],[50,48,45,44],
      [43,46,50,48],[48,46,45,43],[45,48,52,51],[50,48,46,45],
      [46,50,53,52],[46,49,53,51],[45,48,52,50],[50,46,45,44],
      [43,46,50,51],[48,46,45,43],[41,45,48,45],[48,46,45,43]
    ];
    var jazzLead = [
      74,0,77,0,76,74,72,0, 70,0,72,74,0,72,69,0,
      72,0,76,77,0,74,72,69, 67,0,69,72,0,0,69,0,
      74,0,77,79,0,77,74,0, 72,74,76,0,79,0,77,76,
      74,0,72,69,0,72,74,0, 72,0,69,67,65,0,0,0
    ];
    var nocturneChords = [
      [50,57,61,66],[54,57,61,64],[47,54,57,62],[55,59,62,66],
      [52,55,59,64],[57,62,64,69],[50,57,61,66],[57,61,64,67],
      [55,59,62,66],[54,57,61,66],[47,54,59,62],[52,55,59,64],
      [55,59,64,67],[57,61,64,69],[50,57,62,66],[50,57,61,66]
    ];
    var nocturneLead = [
      74,0,0,78,0,76, 73,0,0,71,0,0, 74,0,0,76,0,78, 79,0,0,78,0,74,
      76,0,0,74,0,73, 74,0,0,76,0,0, 78,0,0,74,0,73, 71,0,0,69,0,0
    ];
    var sunnyChords = [
      [48,55,59,64],[45,52,55,60],[50,53,57,60,64],[55,59,62,65,69],
      [52,55,59,62],[45,52,55,61],[50,53,57,60],[55,60,62,65],
      [53,57,60,64],[55,59,62,65],[52,55,59,64],[45,52,55,60],
      [50,53,57,62],[55,59,62,67],[48,55,59,64],[55,59,62,65]
    ];
    var sunnyLead = [
      72,0,76,79,0,76,74,72, 76,0,79,81,0,79,76,0,
      74,0,77,79,0,77,74,72, 74,76,79,0,76,0,0,0,
      77,0,79,81,0,79,76,72, 74,0,76,79,0,76,74,0,
      72,0,74,76,0,79,76,74, 72,0,0,76,72,0,0,0
    ];
    var afternoonChords = [[53,57,60,65],[50,53,57,62],[46,53,58,62],[48,55,60,64]];
    var afternoonMelody = [69,72,74,72,69,67,65,67,69,65,62,65,67,69,72,69];
    function schedule() {
      if (g.stopped || ctx.state !== "running") return;
      var elapsed = g.offset + ctx.currentTime - g.started;
      if (elapsed >= g.length) {
        if (repeatTrack()) {
          g.offset = 0; g.started = ctx.currentTime; step = 0; next = ctx.currentTime + 0.05;
        } else {
          advanceAfterEnd(g); return;
        }
      }
      if (next < ctx.currentTime) next = ctx.currentTime + 0.04;
      var stopAt = g.started + (g.length - g.offset) - 0.12;
      var limit = (repeatTrack()) ? ctx.currentTime + horizon : Math.min(ctx.currentTime + horizon, stopAt);
      while (next < limit) {
        if (trackId === "velvet_jazz") {
          var swing = (step % 2 === 1) ? stepSec * 0.28 : 0;
          var t = next + swing, bar = Math.floor(step / 8) % jazzChords.length, inBar = step % 8;
          var jc = jazzChords[bar];
          if (inBar === 0 || inBar === 3 || inBar === 6) {
            jc.forEach(function (m, idx) {
              tone(hz(m), t + idx * 0.014, inBar === 0 ? 1.5 : 0.95, 0.11, "sine", 0.018);
              tone(hz(m + 12), t + idx * 0.014, 0.28, 0.024, "triangle", 0.008);
            });
          }
          if (inBar % 2 === 0) {
            var bm = jazzBass[bar][inBar / 2];
            tone(hz(bm), t, 0.56, 0.24, "triangle", 0.015);
          }
          var jl = jazzLead[step % jazzLead.length];
          if (jl) {
            tone(hz(jl), t + 0.02, 0.62, 0.14, "sine", 0.02);
            tone(hz(jl + 12), t + 0.02, 0.18, 0.025, "sine", 0.01);
          }
          if (inBar === 0 || inBar === 2 || inBar === 3 || inBar === 4 || inBar === 6 || inBar === 7) {
            brush(t, 0.055, inBar === 2 || inBar === 6 ? 0.045 : 0.024, 5200);
          }
        } else if (trackId === "graceful_nocturne") {
          var nBar = Math.floor(step / 6) % nocturneChords.length, nPos = step % 6;
          var nc = nocturneChords[nBar];
          var arpIdx = [0, 1, 2, 3, 2, 1][nPos];
          tone(hz(nc[arpIdx]), next, 2.3, nPos === 0 ? 0.2 : 0.14, "triangle", 0.045);
          if (nPos === 0) {
            tone(hz(nc[0] - 12), next, 3.4, 0.18, "sine", 0.08);
            tone(hz(nc[2]), next + 0.06, 3.2, 0.065, "sine", 0.25);
            tone(hz(nc[3]), next + 0.08, 3.0, 0.055, "sine", 0.25);
          }
          var nl = nocturneLead[step % nocturneLead.length];
          if (nl) tone(hz(nl), next + 0.03, 1.9, 0.16, "sine", 0.04);
        } else if (trackId === "sunny_stroll") {
          var sBar = Math.floor(step / 8) % sunnyChords.length, sPos = step % 8;
          var sc = sunnyChords[sBar];
          if (sPos === 0 || sPos === 3 || sPos === 6) {
            sc.forEach(function (m, idx) {
              tone(hz(m), next + idx * 0.01, 0.55, 0.11, "triangle", 0.01);
            });
          }
          if (sPos === 0 || sPos === 4 || sPos === 6) {
            var bassNote = sPos === 4 ? sc[0] - 5 : sc[0] - 12;
            tone(hz(bassNote), next, 0.36, 0.21, "sine", 0.012);
          }
          var sl = sunnyLead[step % sunnyLead.length];
          if (sl) {
            tone(hz(sl), next, 0.34, 0.17, "triangle", 0.008);
            tone(hz(sl + 12), next, 0.11, 0.035, "sine", 0.006);
          }
          if (sPos % 2 === 1) brush(next, 0.038, 0.022, 6500);
        } else {
          var chord = afternoonChords[Math.floor(step / 8) % afternoonChords.length];
          tone(hz(chord[step % 4]), next, 2.7, 0.29, "triangle");
          if (step % 2 === 0) tone(hz(afternoonMelody[Math.floor(step / 2) % afternoonMelody.length]), next + 0.1, 1.8, 0.2);
          if (step % 8 === 0) tone(hz(chord[0] - 12), next, 4.5, 0.22);
        }
        next += stepSec; step++;
      }
    }
    try {
      if (buffer) {
        var source = own(ctx.createBufferSource()); source.buffer = buffer;
        source.loop = repeatTrack();
        source.connect(bus); g.sources.add(source); g.buffer = buffer; g.bufferSource = source;
        durations[scene] = buffer.duration;
        source.onended = function () { advanceAfterEnd(g); };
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
      var rec;
      if (selected.audio_url) {
        rec = readRecording(selected.audio_url).then(decode);
      } else {
        var binary = win.atob(selected.audio_base64), bytes = new Uint8Array(binary.length);
        for (var i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
        rec = decode(bytes.buffer);
      }
      var pendingRecording = rec.catch(function (error) {
        if (decoded[selected.id] === pendingRecording) delete decoded[selected.id];
        throw error;
      });
      decoded[selected.id] = pendingRecording;
    }
    return decoded[selected.id];
  }
  function stripLeadingId3(u8) {
    if (!u8 || u8.byteLength < 10) return u8;
    if (u8[0] === 0x49 && u8[1] === 0x44 && u8[2] === 0x33 &&
        u8[6] < 128 && u8[7] < 128 && u8[8] < 128 && u8[9] < 128) {
      var id3End = 10 + ((u8[6] << 21) | (u8[7] << 14) | (u8[8] << 7) | u8[9]) + (u8[3] === 4 && (u8[5] & 0x10) ? 10 : 0);
      if (id3End > 0 && id3End < u8.byteLength) return u8.subarray(id3End);
    }
    return u8;
  }
  function parseTotalSize(resp, fallbackLen) {
    var cr = resp.headers && resp.headers.get ? resp.headers.get("Content-Range") : "";
    var match = cr && /\/(\d+)$/.exec(cr);
    if (match) return Number(match[1]) || 0;
    if (resp.status === 200) {
      var cl = resp.headers && resp.headers.get ? Number(resp.headers.get("Content-Length") || 0) : 0;
      return cl || fallbackLen || 0;
    }
    return 0;
  }
  function storeHeadCache(url, entry) {
    if (headCache.has(url)) headCache.delete(url);
    else if (headCache.size >= 8) {
      var oldest = headCache.keys().next().value;
      if (oldest) headCache.delete(oldest);
    }
    headCache.set(url, entry);
  }
  function mseSupported() {
    try {
      return !!(typeof win.Audio === "function" && typeof win.MediaSource === "function" &&
        typeof streamRecording === "function" && win.URL && typeof win.URL.createObjectURL === "function" &&
        win.MediaSource.isTypeSupported("audio/mpeg"));
    } catch (error) { return false; }
  }
  function canStream(selected) {
    return !!(selected && selected.audio_url && typeof win.Audio === "function" && ctx && typeof ctx.createMediaElementSource === "function");
  }
  function canMse(selected) {
    return !!(canStream(selected) && mseSupported() && (!selected.mime || selected.mime === "audio/mpeg"));
  }
  function prewarmNative(track) {
    if (!track || !track.audio_url || typeof win.Audio !== "function") return;
    if (warmStandby && warmStandby.url === track.audio_url) return;
    clearWarmStandby();
    try {
      var m = new win.Audio();
      m.preload = "auto";
      m.src = track.audio_url;
      m.onloadedmetadata = function () {
        var d = Number(m.duration);
        if (Number.isFinite(d) && d > 0) {
          durations[track.id] = d;
          if (track.id === scene) showPosition();
        }
      };
      m.onerror = function () { if (warmStandby && warmStandby.media === m) clearWarmStandby(); };
      warmStandby = {url: track.audio_url, id: track.id, media: m};
    } catch (error) {}
  }
  function prewarmTrack(track) {
    if (!track || !track.audio_url) return;
    if (Number(track.duration) > 0 && !durations[track.id]) durations[track.id] = Number(track.duration);
    if ((!track.mime || track.mime === "audio/mpeg") && mseSupported()) {
      if (headCache.has(track.audio_url) || headPending.has(track.audio_url)) return;
      var req = streamRecording(track.audio_url, {range: "bytes=0-65535"})
        .then(function (resp) {
          if (!resp.ok) return null;
          var ct = (resp.headers.get("Content-Type") || "").split(";")[0].trim().toLowerCase();
          var xDur = Number(resp.headers.get("X-Audio-Duration") || 0);
          if (xDur > 0) {
            durations[track.id] = xDur;
            if (track.id === scene) showPosition();
          }
          if (ct && ct !== "audio/mpeg") {
            track.mime = ct;
            prewarmNative(track);
            return null;
          }
          return resp.arrayBuffer().then(function (ab) {
            var bytes = new Uint8Array(ab);
            if (!bytes.byteLength) return null;
            var totalSize = parseTotalSize(resp, bytes.byteLength);
            var complete = resp.status === 200 || (totalSize > 0 && bytes.byteLength >= totalSize);
            var entry = {bytes: bytes, totalSize: totalSize, duration: xDur || Number(track.duration) || 0, complete: complete};
            storeHeadCache(track.audio_url, entry);
            return entry;
          });
        })
        .catch(function () { return null; })
        .finally(function () { if (headPending.get(track.audio_url) === req) headPending.delete(track.audio_url); });
      headPending.set(track.audio_url, req);
      return;
    }
    prewarmNative(track);
  }
  function scheduleNextPrewarm() {
    clearNextPrewarm();
    if (!playing || !win.setTimeout || tracks.length < 2) return;
    nextPrewarmTimer = win.setTimeout(function () {
      nextPrewarmTimer = null;
      if (!playing) return;
      var nextId = nextAutoScene();
      if (nextId && nextId !== scene) prewarmTrack(tracks.find(function (t) { return t.id === nextId; }));
    }, 1200);
  }
  function mseSoundscape(selected, epoch, fromInteraction) {
    return new Promise(function (resolve, rejectPromise) {
      var g = {
        nodes: new Set(), sources: new Set(), timer: null, stopped: false, bufferSource: null,
        media: null, srcNode: null, ctx: ctx, trackId: selected.id, audioUrl: selected.audio_url,
        ms: null, objUrl: "", abortCtrl: null, finishedStream: false, totalSize: 0, seekTo: null,
        length: durations[selected.id] || Number(selected.duration) || 0, offset: offset, started: ctx.currentTime
      };
      var settled = false;
      function done(ok, val) { if (settled) return; settled = true; ok ? resolve(val) : rejectPromise(val); }
      function own(n) { g.nodes.add(n); return n; }
      try {
        var ms = new win.MediaSource();
        var objUrl = win.URL.createObjectURL(ms);
        var media = new win.Audio();
        media.preload = "auto";
        media.loop = repeatTrack();
        media.src = objUrl;
        g.ms = ms; g.objUrl = objUrl; g.media = media;
        var bus = own(ctx.createGain());
        bus.gain.setValueAtTime(1, ctx.currentTime);
        bus.connect(ambience);
        g.srcNode = own(ctx.createMediaElementSource(media));
        g.srcNode.connect(bus);
        media.onended = function () { advanceAfterEnd(g); };
        media.onerror = function () {
          if (g.stopped) return;
          if (!settled) {
            dispose(g);
            done(false, Object.assign(new Error("mse audio error"), {fallbackNative: true}));
          } else if (group === g) {
            stopMusic(true, true);
            failed(streamError);
          }
        };
        dispose(loadingGroup);
        loadingGroup = g;
        var sb = null, streamRun = 0;
        function waitIdle() {
          if (!sb || !sb.updating) return Promise.resolve();
          return new Promise(function (res) { sb.addEventListener("updateend", res, {once: true}); });
        }
        function appendBytes(u8, isStreamStart) {
          if (g.stopped || !sb || ms.readyState !== "open") return Promise.resolve(false);
          var chunk = isStreamStart ? stripLeadingId3(u8) : u8;
          if (!chunk || !chunk.byteLength) return Promise.resolve(true);
          return waitIdle().then(function () {
            if (g.stopped || !sb || ms.readyState !== "open") return false;
            return new Promise(function (res, rej) {
              sb.addEventListener("updateend", function () { res(true); }, {once: true});
              sb.addEventListener("error", function () { rej(new Error("sourcebuffer append failed")); }, {once: true});
              sb.appendBuffer(chunk);
            });
          });
        }
        function bufferedCovers(timeSec) {
          try {
            for (var i = 0; i < media.buffered.length; i++) {
              if (media.buffered.start(i) <= timeSec + 0.05 && media.buffered.end(i) >= timeSec + 0.08) return true;
            }
          } catch (error) {}
          return false;
        }
        function syncDuration(candidate) {
          var d = Number(candidate);
          if (Number.isFinite(d) && d > 0) {
            g.length = d;
            durations[selected.id] = d;
            try { if (ms.readyState === "open" && sb && !sb.updating && !g.finishedStream) ms.duration = d; } catch (error) {}
            showPosition();
          }
        }
        // On a trusted gesture ask for playback now. The pump continues independently
        // while Edge waits for enough bytes to resolve the play promise.
        var eagerPlay = fromInteraction && !g.offset;
        function requestPlay() {
          Promise.resolve(media.play()).then(function () {
            if (g.stopped || epoch !== musicEpoch || !pending) {
              dispose(g); done(false, new Error("canceled")); return;
            }
            done(true, g);
          }, function (error) {
            if (g.stopped) return;
            dispose(g); done(false, error);
          });
        }
        async function pump(byteStart, timeOffset, initialPlay) {
          var run = ++streamRun;
          if (g.abortCtrl) { try { g.abortCtrl.abort(); } catch (error) {} }
          var ctrl = new win.AbortController();
          g.abortCtrl = ctrl;
          var startedPlay = !initialPlay || eagerPlay;
          function startIfReady(force) {
            if (startedPlay || g.stopped || run !== streamRun) return;
            if (!force && !bufferedCovers(timeOffset)) return;
            startedPlay = true;
            if (timeOffset > 0) { try { media.currentTime = timeOffset; } catch (error) {} }
            requestPlay();
          }
          try {
            var nextByte = byteStart;
            if (byteStart === 0) {
              var cached = headCache.get(selected.audio_url);
              if (!cached && headPending.has(selected.audio_url)) {
                await headPending.get(selected.audio_url);
                cached = headCache.get(selected.audio_url);
              }
              if (g.stopped || run !== streamRun) return;
              if (cached) {
                if (cached.totalSize > 0) g.totalSize = cached.totalSize;
                if (cached.duration > 0) syncDuration(cached.duration);
                await appendBytes(cached.bytes, true);
                if (g.stopped || run !== streamRun) return;
                startIfReady(true);
                if (g.stopped || run !== streamRun) return;
                if (cached.complete) {
                  await waitIdle();
                  if (!g.stopped && run === streamRun && ms.readyState === "open") {
                    try { ms.endOfStream(); } catch (error) {}
                    g.finishedStream = true;
                    syncDuration(media.duration);
                  }
                  return;
                }
                nextByte = cached.bytes.byteLength;
              }
            }
            var opts = {signal: ctrl.signal};
            if (nextByte > 0) opts.range = "bytes=" + nextByte + "-";
            var resp = await streamRecording(selected.audio_url, opts);
            if (!resp.ok) throw new Error("audio http " + resp.status);
            var ct = (resp.headers.get("Content-Type") || "").split(";")[0].trim().toLowerCase();
            if (ct && ct !== "audio/mpeg") {
              selected.mime = ct;
              throw Object.assign(new Error("non-mpeg"), {fallbackNative: true});
            }
            var xDur = Number(resp.headers.get("X-Audio-Duration") || 0);
            if (xDur > 0) syncDuration(xDur);
            var total = parseTotalSize(resp, 0);
            if (total > 0) g.totalSize = total;
            if (!resp.body || !resp.body.getReader) {
              var whole = new Uint8Array(await resp.arrayBuffer());
              if (g.stopped || run !== streamRun) return;
              await appendBytes(whole, nextByte === 0);
              startIfReady(true);
              await waitIdle();
              if (!g.stopped && run === streamRun && ms.readyState === "open") {
                try { ms.endOfStream(); } catch (error) {}
                g.finishedStream = true;
                syncDuration(media.duration);
              }
              return;
            }
            var reader = resp.body.getReader();
            var isFirst = (nextByte === 0);
            var collectHead = (nextByte === 0 && !headCache.has(selected.audio_url));
            var headParts = [], headLen = 0;
            while (true) {
              var step = await reader.read();
              if (step.done || g.stopped || run !== streamRun) break;
              var val = step.value;
              if (!val || !val.byteLength) continue;
              if (collectHead && headLen < 65536) {
                var take = Math.min(val.byteLength, 65536 - headLen);
                headParts.push(val.slice(0, take));
                headLen += take;
                if (headLen >= 65536) {
                  collectHead = false;
                  var merged = new Uint8Array(headLen), pos = 0;
                  headParts.forEach(function (part) { merged.set(part, pos); pos += part.byteLength; });
                  storeHeadCache(selected.audio_url, {bytes: merged, totalSize: g.totalSize, duration: g.length, complete: g.totalSize > 0 && headLen >= g.totalSize});
                }
              }
              await appendBytes(val, isFirst);
              isFirst = false;
              if (g.stopped || run !== streamRun) break;
              if (!startedPlay) startIfReady(false);
              else if (!initialPlay && media.paused && playing && group === g && bufferedCovers(timeOffset)) {
                media.play().catch(function () {});
              }
            }
            if (collectHead && headLen > 0 && !g.stopped && run === streamRun) {
              var fullMerged = new Uint8Array(headLen), fpos = 0;
              headParts.forEach(function (part) { fullMerged.set(part, fpos); fpos += part.byteLength; });
              storeHeadCache(selected.audio_url, {bytes: fullMerged, totalSize: g.totalSize || headLen, duration: g.length, complete: true});
            }
            if (!g.stopped && run === streamRun) {
              await waitIdle();
              if (!g.stopped && run === streamRun && ms.readyState === "open") {
                try { ms.endOfStream(); } catch (error) {}
                g.finishedStream = true;
                syncDuration(media.duration);
              }
              if (!startedPlay) startIfReady(true);
              else if (!initialPlay && media.paused && playing && group === g) media.play().catch(function () {});
            }
          } catch (err) {
            if (g.stopped || run !== streamRun) return;
            if (!settled) {
              if (loadingGroup === g) loadingGroup = null;
              dispose(g);
              done(false, err);
            } else if (group === g) {
              stopMusic(false, true); failed(streamError);
            }
          }
        }
        g.seekTo = function (target) {
          if (g.stopped || !sb) return;
          if (g.finishedStream || bufferedCovers(target)) {
            try { media.currentTime = target; } catch (error) {}
            return;
          }
          if (!(g.totalSize > 0 && g.length > 0)) {
            try { media.currentTime = target; } catch (error) {}
            return;
          }
          var targetRun = ++streamRun;
          if (g.abortCtrl) { try { g.abortCtrl.abort(); } catch (error) {} }
          waitIdle().then(function () {
            if (g.stopped || targetRun !== streamRun || ms.readyState !== "open") return;
            try { sb.abort(); } catch (error) {}
            return waitIdle().then(function () {
              if (g.stopped || targetRun !== streamRun || ms.readyState !== "open") return;
              var clearPromise = Promise.resolve();
              if (media.buffered.length) {
                clearPromise = new Promise(function (res) {
                  sb.addEventListener("updateend", res, {once: true});
                  try { sb.remove(0, Infinity); } catch (error) { res(); }
                });
              }
              return clearPromise.then(function () {
                if (g.stopped || targetRun !== streamRun || ms.readyState !== "open") return;
                g.finishedStream = false;
                try { sb.timestampOffset = target; } catch (error) {}
                try { media.currentTime = target; } catch (error) {}
                var bytePos = Math.max(0, Math.min(g.totalSize - 4096, Math.floor((target / g.length) * g.totalSize)));
                pump(bytePos, target, false);
              });
            });
          }).catch(function () {});
        };
        ms.addEventListener("sourceopen", function () {
          if (g.stopped) return;
          try {
            sb = ms.addSourceBuffer("audio/mpeg");
            if (g.length > 0 && Number.isFinite(g.length)) {
              try { ms.duration = g.length; } catch (error) {}
            }
            if (g.offset > 0.5 && g.length > 0 && headCache.has(selected.audio_url) && headCache.get(selected.audio_url).totalSize > 0) {
              g.totalSize = headCache.get(selected.audio_url).totalSize;
              try { sb.timestampOffset = g.offset; } catch (error) {}
              var startByte = Math.max(0, Math.min(g.totalSize - 4096, Math.floor((g.offset / g.length) * g.totalSize)));
              pump(startByte, g.offset, true);
            } else {
              pump(0, 0, true);
            }
          } catch (error) {
            if (loadingGroup === g) loadingGroup = null;
            dispose(g);
            done(false, Object.assign(error, {fallbackNative: true}));
          }
        }, {once: true});
        if (eagerPlay) requestPlay();
      } catch (error) {
        if (loadingGroup === g) loadingGroup = null;
        dispose(g);
        done(false, Object.assign(error, {fallbackNative: true}));
      }
    });
  }
  function streamSoundscape(selected, epoch) {
    return new Promise(function (resolve, rejectPromise) {
      var g = {
        nodes: new Set(), sources: new Set(), timer: null, stopped: false, bufferSource: null,
        media: null, srcNode: null, ctx: ctx, trackId: selected.id, audioUrl: selected.audio_url,
        length: durations[selected.id] || Number(selected.duration) || 0, offset: offset, started: ctx.currentTime
      };
      var settled = false;
      function done(ok, val) { if (settled) return; settled = true; ok ? resolve(val) : rejectPromise(val); }
      function own(n) { g.nodes.add(n); return n; }
      try {
        var media;
        if (warmStandby && warmStandby.url === selected.audio_url && warmStandby.media) {
          media = warmStandby.media;
          warmStandby = null;
        } else {
          media = new win.Audio();
          media.preload = "auto";
          media.src = selected.audio_url;
        }
        media.loop = repeatTrack();
        g.media = media;
        var bus = own(ctx.createGain());
        bus.gain.setValueAtTime(1, ctx.currentTime);
        bus.connect(ambience);
        g.srcNode = own(ctx.createMediaElementSource(media));
        g.srcNode.connect(bus);
        var appliedOffset = false;
        function syncMeta() {
          if (g.stopped || !g.media) return;
          var d = Number(media.duration);
          if (Number.isFinite(d) && d > 0) {
            g.length = d;
            durations[selected.id] = d;
            if (!appliedOffset && g.offset > 0 && g.offset < d - 0.05) {
              appliedOffset = true;
              try { media.currentTime = g.offset; } catch (error) {}
            }
            showPosition();
          }
        }
        media.onloadedmetadata = syncMeta;
        media.ondurationchange = syncMeta;
        media.onended = function () { advanceAfterEnd(g); };
        media.onerror = function () {
          if (g.stopped) return;
          if (!settled) {
            dispose(g);
            done(false, new Error("audio stream error"));
          } else if (group === g) {
            stopMusic(true, true);
            failed(streamError);
          }
        };
        dispose(loadingGroup);
        loadingGroup = g;
        syncMeta();
        var playReq = media.play();
        Promise.resolve(playReq).then(function () {
          if (g.stopped || epoch !== musicEpoch || !pending) { dispose(g); done(false, new Error("canceled")); return; }
          syncMeta();
          done(true, g);
        }).catch(function (err) {
          if (loadingGroup === g) loadingGroup = null;
          dispose(g);
          done(false, err);
        });
      } catch (error) {
        if (loadingGroup === g) loadingGroup = null;
        dispose(g);
        done(false, error);
      }
    });
  }
  function startMusic(unmute, automatic, fromInteraction) {
    var selected = tracks.find(function (s) { return s.id === scene; });
    if (!selected) return;
    fallbackEligible = false;
    var epoch = ++musicEpoch; pending = true; failure = false;
    var stage = "context";
    var streamingPath = !!(selected.audio_url && typeof win.Audio === "function");
    clearPendingTimer();
    function deadline(ms, expire) {
      if (startupTimer !== null) win.clearTimeout(startupTimer);
      if (win.setTimeout) startupTimer = win.setTimeout(function () {
        startupTimer = null;
        if (pending && epoch === musicEpoch) expire();
      }, ms);
    }
    function loadTimeout() {
      delete decoded[selected.id];
      reject(new Error(streamError));
    }
    // Keep loadingGroup cancellable until both parts of the shared output are ready.
    function activateStream(g) {
      return output.then(function () {
        if (loadingGroup === g) loadingGroup = null;
        activate(g);
      });
    }
    function startStream() {
      if (canMse(selected)) {
        stage = "mse";
        deadline(5000, function () {
          dispose(loadingGroup); loadingGroup = null;
          nativePlayback().catch(reject);
        });
        return mseSoundscape(selected, epoch, fromInteraction).then(function (g) {
          if (stage === "mse") return activateStream(g);
          dispose(g);
        }, function (err) {
          if (epoch !== musicEpoch || !pending || stage !== "mse") return;
          if (err && err.name !== "NotAllowedError") return nativePlayback();
          throw err;
        });
      }
      return nativePlayback();
    }
    function nativePlayback() {
      stage = "native";
      deadline(10000, loadTimeout);
      return streamSoundscape(selected, epoch).then(activateStream);
    }
    if (streamingPath && win.setTimeout) {
      pendingVisual = false;
      pendingVisualTimer = win.setTimeout(function () {
        pendingVisualTimer = null;
        if (pending && epoch === musicEpoch) { pendingVisual = true; state(); }
      }, 220);
    } else {
      pendingVisual = true;
    }
    state();
    function activate(nextGroup) {
      if (epoch !== musicEpoch || !pending || nextGroup.stopped) { dispose(nextGroup); return; }
      if (ctx.state !== "running" || (automatic && (muted || bgVolume === 0))) { dispose(nextGroup); reject(); return; }
      clearPendingTimer();
      var old = group; group = nextGroup;
      if (old && old !== nextGroup) dispose(old);
      pending = false; pendingVisual = false; playing = true; if (unmute) muted = false;
      levels(); remember(); state();
      scheduleNextPrewarm();
    }
    function reject(error) {
      if (epoch !== musicEpoch || !pending) return;
      var denied = error?.name === "NotAllowedError";
      var deviceFailed = error?.message === engineError || error?.name === "InvalidStateError";
      var blocked = denied || deviceFailed || (!error && ctx?.state !== "running");
      stopMusic(false, true);
      if (deviceFailed || (stage === "context" && error && !denied)) retireContext();
      // Only policy/device failures can retry. Never replay a canceled or corrupt track.
      fallbackEligible = !!((automatic || fromInteraction) && blocked && autoPlay &&
        bg.play_on_first_interaction && !muted && bgVolume > 0);
      if (fallbackEligible) { prewarmTrack(selected); state(); }
      if (denied) failed(blockedError);
      else if (deviceFailed) failed(engineError);
      else if (stage !== "context" && streamingPath) failed(streamError);
      else if (!automatic && !fromInteraction) failed();
    }
    try {
      var output = ready(automatic);
      if (fromInteraction && canStream(selected)) {
        // Neither resume() nor media.play() may wait for a network or decoder callback.
        output.catch(reject);
        startStream().catch(reject);
        return;
      }
      output.then(function () {
        if (epoch !== musicEpoch || !pending) return;
        if (ctx.state !== "running") { reject(); return; }
        stage = "recording";
        deadline(12000, loadTimeout);
        // Instant resume from warm paused element of the same track.
        if (pausedGroup && pausedGroup.trackId === selected.id && pausedGroup.audioUrl === selected.audio_url &&
            pausedGroup.ctx === ctx && !pausedGroup.stopped && pausedGroup.media) {
          if (automatic && (muted || bgVolume === 0)) { reject(); return; }
          var resumed = pausedGroup; pausedGroup = null;
          loadingGroup = resumed;
          resumed.media.loop = repeatTrack();
          if (Math.abs((Number(resumed.media.currentTime) || 0) - offset) > 0.25) {
            if (typeof resumed.seekTo === "function") resumed.seekTo(offset);
            else { try { resumed.media.currentTime = offset; } catch (error) {} }
          }
          return Promise.resolve(resumed.media.play()).then(function () {
            if (loadingGroup === resumed) loadingGroup = null;
            activate(resumed);
          }, function (err) {
            dispose(resumed);
            throw err;
          });
        }
        dispose(pausedGroup); pausedGroup = null;
        if (canStream(selected)) {
          if (automatic && (muted || bgVolume === 0)) { reject(); return; }
          return startStream();
        }
        return recording(selected).then(function (buffer) {
          if (epoch !== musicEpoch || !pending) return;
          if (ctx.state !== "running" || (automatic && (muted || bgVolume === 0))) { reject(); return; }
          activate(soundscape(buffer, selected.id));
        });
      }).catch(reject);
    } catch (error) { reject(error); }
  }
  function chooseScene(next) {
    if (scene === next) return;
    var resume = playing || pending;
    delete decoded[scene];
    stopMusic(true); scene = next; failure = false; remember();
    if (resume) startMusic(false, false);
    else {
      state();
      prewarmTrack(tracks.find(function (t) { return t.id === scene; }));
    }
  }
  function stepScene(direction) {
    if (tracks.length < 2) return;
    var index = tracks.findIndex(function (track) { return track.id === scene; });
    chooseScene(tracks[(index + direction + tracks.length) % tracks.length].id);
  }
  function renderPlaylist() {
    var container = el("audio-scenes");
    if (container.replaceChildren) container.replaceChildren();
    else container.innerHTML = "";
    tracks.forEach(function (s) {
      var label = doc.createElement("label"), radio = doc.createElement("input"), text = doc.createElement("span"), name = doc.createElement("strong"), note = doc.createElement("small");
      label.className = "audio-scene";
      radio.className = "sr"; radio.type = "radio"; radio.name = "audio-scene"; radio.id = "audio-scene-" + s.id; radio.value = s.id;
      name.textContent = s.name; note.textContent = s.description;
      text.appendChild(name); if (s.description) text.appendChild(note);
      label.appendChild(radio); label.appendChild(text); container.appendChild(label);
      radio.addEventListener("change", function () { chooseScene(s.id); });
      if (label.addEventListener && s.audio_url) {
        label.addEventListener("pointerenter", function () { prewarmTrack(s); });
        label.addEventListener("pointerdown", function () { prewarmTrack(s); });
      }
    });
    el("audio-playlist").hidden = !tracks.length;
  }
  function syncCatalog(nextTracks, nextDefaults) {
    if (nextDefaults && typeof nextDefaults === "object") {
      if (typeof nextDefaults.background_volume === "number") bg.volume = nextDefaults.background_volume / 100;
      if (typeof nextDefaults.effects_volume === "number") cfg.gain = cfg.max_gain * nextDefaults.effects_volume / 100;
      var newRev = Number(nextDefaults.revision || 0);
      if (newRev <= defaultsRev && !nextTracks) return;
      if (newRev > defaultsRev) {
        if (!userMode && modeOrder.includes(nextDefaults.mode)) {
          playMode = nextDefaults.mode;
          if (group?.media) group.media.loop = repeatTrack();
          if (group?.bufferSource) group.bufferSource.loop = repeatTrack();
        }
        var wasAuto = autoPlay;
        if (!userAuto && typeof nextDefaults.autoplay === "boolean") autoPlay = nextDefaults.autoplay;
        if (!autoPlay) fallbackEligible = false;
        var enableNow = autoPlay && !wasAuto;
        bg.autoplay = autoPlay;
        defaultsRev = newRev;
        if (!userVolume) {
          if (typeof nextDefaults.background_volume === "number") bgVolume = nextDefaults.background_volume;
          if (typeof nextDefaults.effects_volume === "number") fxVolume = nextDefaults.effects_volume;
          levels();
        }
      }
    }
    if (Array.isArray(nextTracks)) {
      var prevCurrent = tracks.find(function (t) { return t.id === scene; });
      tracks = nextTracks.map(function (t) {
        var merged = Object.assign({}, builtinById.get(t.id), t);
        if (Number(merged.duration) > 0) durations[merged.id] = Number(merged.duration);
        return merged;
      });
      bg.scenes = tracks;
      if (tracks.length) bg.default_scene = tracks[0].id;
      var activeUrls = new Set(tracks.map(function (t) { return t.audio_url; }).filter(Boolean));
      Array.from(headCache.keys()).forEach(function (u) { if (!activeUrls.has(u)) headCache.delete(u); });
      if (warmStandby && !activeUrls.has(warmStandby.url)) clearWarmStandby();
      renderPlaylist();
      var nextCurrent = tracks.find(function (t) { return t.id === scene; });
      var urlChanged = !!(prevCurrent && nextCurrent && prevCurrent.audio_url !== nextCurrent.audio_url);
      if (!nextCurrent) {
        var wasRunning = playing || pending;
        stopMusic(true);
        scene = tracks[0]?.id || "";
        if (wasRunning && scene) startMusic(false, false);
      } else if (urlChanged) {
        var wasPlaying = playing || pending;
        delete decoded[scene];
        stopMusic(true);
        if (wasPlaying) startMusic(false, false);
      } else {
        if (group && group.bufferSource) group.bufferSource.loop = repeatTrack();
        if (group && group.media) group.media.loop = repeatTrack();
        if (playing) scheduleNextPrewarm();
      }
    }
    remember();
    state();
    if (enableNow && !manualPlayback && !playing && !pending && !muted && bgVolume > 0 && AudioClass) startMusic(false, true);
    if (!playing && !pending) prewarmTrack(tracks.find(function (t) { return t.id === scene; }));
  }
  renderPlaylist();
  function panelState() {
    button.setAttribute("aria-expanded",String(!panel.hidden));
  }
  function closePanel(restore) { panel.hidden = true; panelState(); if (restore) button.focus({preventScroll:true}); }
  button.setAttribute("aria-label", T.audio_title); button.setAttribute("aria-controls", "audio-panel"); button.setAttribute("aria-expanded", "false");
  function interaction(event) {
    if (!event?.isTrusted || !fallbackEligible || playing || pending || muted || bgVolume === 0 ||
        doc.hidden || win.navigator?.userActivation?.isActive === false) return;
    startMusic(false, false, true);
  }
  function togglePanel(event) {
    interaction(event);
    panel.hidden = !panel.hidden;
    showPosition();
    panelState();
    if (!panel.hidden) {
      prewarmTrack(tracks.find(function (t) { return t.id === scene; }));
      if (tracks.length > 1) prewarmTrack(tracks.find(function (t) { return t.id === nextAutoScene(); }));
      if (mseSupported() && win.setTimeout) {
        var others = tracks.filter(function (t) { return t.id !== scene && t.audio_url && (!t.mime || t.mime === "audio/mpeg"); }).slice(0, 6);
        others.forEach(function (t, idx) {
          win.setTimeout(function () { if (!panel.hidden) prewarmTrack(t); }, 180 * (idx + 1));
        });
      }
    }
  }
  panelState();
  button.addEventListener("click",togglePanel);
  el("audio-close").addEventListener("click", function () { closePanel(true); });
  doc.addEventListener("click", function (e) { if (!panel.hidden && !panel.contains(e.target) && !button.contains(e.target)) closePanel(false); });
  doc.addEventListener("keydown", function (e) { if (e.key === "Escape" && !panel.hidden) { closePanel(true); e.preventDefault(); } });
  el("music-play").addEventListener("click", function () {
    manualPlayback = true;
    if (playing || pending) { stopMusic(); return; }
    if (resumeRequest || (ctx && !["running", "suspended"].includes(ctx.state))) retireContext();
    startMusic(true, false);
  });
  el("music-prev").addEventListener("click", function () { stepScene(-1); });
  el("music-next").addEventListener("click", function () { stepScene(1); });
  modeBtn.addEventListener("click", function () {
    userMode = true;
    playMode = modeOrder[(modeOrder.indexOf(playMode) + 1) % modeOrder.length];
    if (group && group.bufferSource) group.bufferSource.loop = repeatTrack();
    if (group && group.media) group.media.loop = repeatTrack();
    if (playing) scheduleNextPrewarm();
    remember(); state();
  });
  el("audio-mute").addEventListener("click", function () { fallbackEligible = false; muted = !muted; if (muted) { stopEffects(); if (pending) stopMusic(true); } levels(); remember(); state(); });
  el("effects-enabled").addEventListener("change", function () { enabled = this.checked; if (!enabled) stopEffects(); levels(); remember(); state(); });
  ["effects", "background"].forEach(function (kind) {
    el(kind + "-volume").addEventListener("input", function () {
      var value = Number(this.value); if (!validVolume(value)) return;
      userVolume = true;
      if (kind === "effects") { fxVolume = value; if (value === 0) stopEffects(); } else { bgVolume = value; if (value === 0) { fallbackEligible = false; if (pending) stopMusic(true); } }
      levels(); remember(); state();
    });
  });
  doc.addEventListener("visibilitychange", checkOutput);
  win.addEventListener("pageshow", checkOutput);
  win.navigator?.mediaDevices?.addEventListener?.("devicechange", checkOutput);
  win.addEventListener("pagehide", function () {
    if (bootPrewarmTimer !== null && win.clearTimeout) { win.clearTimeout(bootPrewarmTimer); bootPrewarmTimer = null; }
    clearWarmStandby();
    stopMusic(true);
    stopEffects();
  });
  remember(); state();
  if (autoPlay && AudioClass && !muted && bgVolume > 0) startMusic(false, true);
  else if (win.setTimeout) {
    bootPrewarmTimer = win.setTimeout(function () {
      bootPrewarmTimer = null;
      if (!playing && !pending) prewarmTrack(tracks.find(function (t) { return t.id === scene; }));
    }, 80);
  }
  return {click: click, interaction: interaction, stop: function () { clearWarmStandby(); stopMusic(true); stopEffects(); }, syncCatalog: syncCatalog};
}
