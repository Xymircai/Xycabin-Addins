# 01-Excel 与 Word 实时联动演示舞台

| 字段 | 说明 |
| :--- | :--- |
| 功能域 | `01-Hub首页与演示` |
| 定位 | FinAxis Hub 首屏「利润简表.xlsx × 年度报告.docx」双窗实时计算与 SVG 联动追踪舞台 |
| 开发者预览 | [01-Excel与Word实时联动演示舞台.html](./01-Excel与Word实时联动演示舞台.html) |
| 关联生产源码 | `C-03-Website·Xycabin/AC-Original Code/src/site_template.html`（`#welcome-view`、`#live-demo`）、`site_style.css`（`.stage`、`.win.sheet`、`.win.doc`、`.overlay`）、`site_app.js`（`updateDemo`、`installDemoPlayback`、`drawDemo`） |
| 核心边界 | 纯前端离线模拟联动，不读写本机 Office 文档；窗口缩放通过 `ResizeObserver` 重算 SVG 坐标；`prefers-reduced-motion: reduce` 自动停用自动轮播与闪烁动画 |

## 一、设计令牌与视觉规范

1. **双产品语意色彩**：表格窗口（Excel-Iterate）以 `--excel: #178553` / `--excel-soft: #e2f3ea` 标识选中框、滑块、输入态与同步状态圆点；文档窗口（WordUpdater）以 `--word: #2f5bd3` / `--word-soft: #e8eefc` 标识 `.linked` 高亮字段与流动连接线；追踪引用箭头与前置依赖格使用 `--amber: #d98b16` / `--amber-soft: #fbf0dc`；毛利合计行使用 `--coral: #d9513b` 绘制会计双下划线（`.total::after`）。
2. **双窗层叠布局**：`#demo-stage` 采用纵向 Flex 流式排版，`.win.sheet` 宽 `94%` 且底部留出 `24px` 缓冲，`.win.doc` 宽 `78%`、右对齐并以 `margin-top: -16px` 轻叠于表格窗口下方；宽屏与窄屏（`<= 680px` 调整为 `100%` / `90%`）均不发生文字遮挡。
3. **SVG 动态叠加层**：`#demo-overlay` 以 `position: absolute; inset: 0; pointer-events: none; z-index: 3; overflow: visible` 覆盖两窗，`viewBox` 与舞台实际像素宽高 1:1 绑定，保证曲线粗细与节点半径在任意缩放下无拉伸畸变。
4. **深浅主题适配**：通过 `:root[data-theme="dark"]` 统一切换表面层级（`#0f131b` / `#161b25` / `#1d2430`）与高对比度语义色（`--word: #82a2ff`、`--excel: #4cc38a`、`--amber: #f2b65a`），固定右上角「切换主题」按钮即时生效。

## 二、交互状态机与生产避坑要点

1. **数据联动与范围钳位**：营业收入编辑框（`#demo-revenue`）与滑块（`#rev-range`）共用 `updateDemo(rawValue, source)`，输入范围钳位至 `[0, 99999]` 并四舍五入；毛利 `profit = demoRevenue - 350`，较上年增幅 `growth = (profit - 180) / 180 * 100`，`growth >= 0` 显示「增长」否则显示「下降」。输入源为 `"number"` 时不回写数字框自身，避免光标跳动。
2. **引用追踪与单元格切换**：点击 B3 时公式栏切为 `B3 / 350` 且 `#trace-lines` 透明隐藏（常量单元格无引用来源）；点击 B4 恢复 `B4 / =B2-B3` 与两段二次贝塞尔引用曲线。`#demo-trace` 开关同步控制 `aria-pressed`、依赖底色 `.dep` 与 `#trace-lines` 可见性。
3. **链接暂停与恢复**：关闭 `#demo-link` 后表格端毛利照常重算，但文档内 3 处 `.linked` 数值冻结在上一次同步值，状态栏切为「链接已暂停 · 文档保留上次同步结果」并置为琥珀色提示点；重新开启链接或点击「播放演示」时立即恢复同步并重绘流动连线。
4. **SVG 折线宽窄自适应**：`drawDemo()` 计算 `gap = docRect.left - bounds.left`。当 `gap > 45`（宽屏错位）时，从表格底部向左下延伸再经圆角 `q0,16 16,16` 水平接入文档左缘；当 `gap <= 45`（窄屏上下贴合）时，改用垂直三次贝塞尔曲线直连两窗，避免圆角反转折断。
5. **用户接管优先于自动轮播**：在 `#live-demo` 捕获阶段监听 `focusin / pointerdown / input / click`，一旦用户操作除「播放/暂停」外的任何控件即立刻停止 `setInterval` 轮播，绝不覆盖用户正在编辑的数字；页面进入后台（`document.hidden`）或开启减少动态效果时自动挂起定时器。

## 三、可复现完整代码

```css
:root {
  --bg: #f5f6f8;
  --surface: #ffffff;
  --surface-2: #eef0f4;
  --ink: #1b2130;
  --ink-2: #3a4253;
  --muted: #6a7385;
  --line: #e2e5eb;
  --line-2: #cfd4dd;
  --word: #2f5bd3;
  --word-soft: #e8eefc;
  --excel: #178553;
  --excel-soft: #e2f3ea;
  --amber: #d98b16;
  --amber-soft: #fbf0dc;
  --coral: #d9513b;
  --shadow: 0 1px 2px rgba(27, 33, 48, .06), 0 12px 32px -12px rgba(27, 33, 48, .18);
  --shadow-lg: 0 2px 4px rgba(27, 33, 48, .05), 0 28px 56px -22px rgba(27, 33, 48, .24);
  --font: Inter, "Segoe UI", "PingFang SC", "Microsoft YaHei", system-ui, sans-serif;
}
:root[data-theme="dark"] {
  --bg: #0f131b;
  --surface: #161b25;
  --surface-2: #1d2430;
  --ink: #e8ecf3;
  --ink-2: #c3cad6;
  --muted: #98a2b3;
  --line: #262e3d;
  --line-2: #354055;
  --word: #82a2ff;
  --word-soft: #1c2747;
  --excel: #4cc38a;
  --excel-soft: #15301f;
  --amber: #f2b65a;
  --amber-soft: #3a2c14;
  --coral: #f07a62;
}
.num { font-variant-numeric: tabular-nums; }
.stage { position: relative; width: 100%; }
.stage-inner { position: relative; display: flex; flex-direction: column; min-width: 0; }
.win { position: relative; z-index: 1; background: var(--surface); border: 1px solid var(--line); border-radius: 14px; box-shadow: var(--shadow-lg); overflow: hidden; }
.win.sheet { width: 94%; padding-bottom: 24px; }
.win.doc { width: 78%; margin-top: -16px; align-self: flex-end; z-index: 2; }
.win-bar { display: flex; align-items: center; gap: 8px; height: 38px; padding: 0 12px; border-bottom: 1px solid var(--line); font-size: 12px; color: var(--muted); }
.win-bar .lights { display: flex; gap: 5px; }
.win-bar .lights i { width: 8px; height: 8px; border-radius: 50%; background: var(--line-2); }
.win-bar b { color: var(--ink); font-weight: 600; }
.win-bar .app { margin-left: auto; font-size: 11px; font-weight: 600; padding: 2px 8px; border-radius: 6px; }
.win.sheet .app { color: var(--excel); background: var(--excel-soft); }
.win.doc .app { color: var(--word); background: var(--word-soft); }
.fxbar { display: flex; align-items: center; gap: 10px; height: 34px; padding: 0 14px; border-bottom: 1px solid var(--line); font-size: 13px; }
.fxbar .ref { width: 38px; color: var(--muted); font-weight: 600; }
.fxbar .fx { color: var(--muted); font-style: italic; font-family: Georgia, serif; }
.cells { display: grid; grid-template-columns: 32px 1.3fr 1fr 1fr; font-size: 14px; }
.cells > * { min-height: 38px; display: flex; align-items: center; padding: 6px 10px; border-right: 1px solid var(--line); border-bottom: 1px solid var(--line); position: relative; }
.cells .ax { background: var(--surface-2); color: var(--muted); font-size: 12px; justify-content: center; padding: 0; }
.cells .r { justify-content: flex-end; }
.cells .b { font-weight: 650; }
.cells .cell { background: var(--surface); border-top: 0; border-left: 0; text-align: right; justify-content: flex-end; cursor: cell; }
.cells .cell.dep { background: var(--amber-soft); }
.cells .cell.sel { box-shadow: inset 0 0 0 2px var(--excel); z-index: 1; }
.cells .cell input { width: 100%; border: 0; padding: 0; background: transparent; text-align: right; color: var(--excel); font-weight: 700; outline: 0; }
.cells .total::after { content: ""; position: absolute; left: 0; right: 0; bottom: 2px; height: 5px; border-top: 1.5px solid var(--coral); border-bottom: 1.5px solid var(--coral); }
.sheet-foot { display: flex; align-items: center; gap: 12px; padding: 11px 14px; font-size: 12px; color: var(--muted); }
.sheet-foot input[type="range"] { flex: 1; accent-color: var(--excel); }
.doc-body { padding: 16px 20px 18px; font-size: 15px; line-height: 1.9; }
.linked { display: inline-block; padding: 0 6px; border-radius: 5px; background: var(--word-soft); color: var(--word); font-weight: 700; }
.linked.flash { animation: linked-flash .9s ease-out; }
@keyframes linked-flash { 0% { background: var(--amber); color: #fff; } 100% { background: var(--word-soft); color: var(--word); } }
.doc-status { display: flex; align-items: center; gap: 8px; font-size: 12px; color: var(--muted); }
.doc-status i { width: 7px; height: 7px; border-radius: 50%; background: var(--excel); box-shadow: 0 0 0 3px var(--excel-soft); }
.doc-status.is-paused i { background: var(--amber); box-shadow: 0 0 0 3px var(--amber-soft); }
.overlay { position: absolute; inset: 0; width: 100%; height: 100%; pointer-events: none; z-index: 3; overflow: visible; }
.overlay path { fill: none; stroke-linecap: round; }
.overlay .trace { stroke: var(--amber); stroke-width: 2; }
.overlay .tip { fill: var(--amber); }
.overlay .link { stroke: var(--word); stroke-width: 1.8; stroke-dasharray: 5 6; animation: link-dash 1.2s linear infinite; }
.overlay .knob { fill: var(--surface); stroke: var(--word); stroke-width: 2; }
@keyframes link-dash { to { stroke-dashoffset: -22; } }
.stage-legend { display: flex; align-items: center; flex-wrap: wrap; gap: 8px; margin-top: 14px; }
.chip { display: inline-flex; align-items: center; gap: 7px; min-height: 34px; padding: 5px 12px; border-radius: 999px; border: 1px solid var(--line); background: var(--surface); color: var(--ink); font-size: 12px; }
.chip[aria-pressed="false"] { opacity: .52; }
#demo-reset { margin-inline-start: auto; }
@media (prefers-reduced-motion: reduce) { *, *::before, *::after { animation: none !important; transition: none !important; } }
```

```html
<div id="live-demo" class="stage" aria-label="表格与文档联动演示">
  <div id="demo-stage" class="stage-inner">
    <div class="win sheet">
      <div class="win-bar">
        <span class="lights"><i></i><i></i><i></i></span>
        <b>利润简表.xlsx</b>
        <span class="app">Excel-Iterate</span>
      </div>
      <div class="fxbar">
        <span id="demo-ref" class="ref">B4</span>
        <span class="fx">fx</span>
        <code id="demo-formula">=B2-B3</code>
      </div>
      <div class="cells num">
        <div class="ax"></div><div class="ax">A</div><div class="ax">B</div><div class="ax">C</div>
        <div class="ax">1</div><div class="b">项目</div><div class="r b">本年</div><div class="r b">上年</div>
        <div class="ax">2</div><div>营业收入</div>
        <div id="demo-b2" class="cell r dep"><input id="demo-revenue" type="number" min="0" max="99999" step="10" value="560" aria-label="本年营业收入（万元）"></div>
        <div class="r">500</div>
        <div class="ax">3</div><div>营业成本</div>
        <button id="demo-b3" class="cell r dep" type="button">350</button>
        <div class="r">320</div>
        <div class="ax">4</div><div class="b total">毛利</div>
        <button id="demo-b4" class="cell r total b sel" type="button">210</button>
        <div class="r total">180</div>
      </div>
      <div class="sheet-foot">
        <label for="rev-range">拖动调整营业收入</label>
        <input id="rev-range" type="range" min="300" max="900" step="10" value="560">
      </div>
    </div>

    <div class="win doc">
      <div class="win-bar">
        <span class="lights"><i></i><i></i><i></i></span>
        <b>年度报告.docx</b>
        <span class="app">WordUpdater</span>
      </div>
      <div class="doc-body">
        <strong class="report-heading">经营情况</strong>
        <p>本年公司实现营业收入 <span id="demo-doc-revenue" class="linked num">560</span> 万元，毛利 <span id="demo-doc-profit" class="linked num">210</span> 万元，较上年<span id="demo-direction">增长</span> <span id="demo-doc-growth" class="linked num">16.7%</span>。</p>
        <div id="demo-status-bar" class="doc-status" role="status"><i aria-hidden="true"></i><span id="demo-status">3 处数据链接到利润简表，已同步</span></div>
      </div>
    </div>

    <svg id="demo-overlay" class="overlay" aria-hidden="true">
      <g id="trace-lines">
        <path id="trace-one" class="trace"></path>
        <path id="trace-two" class="trace"></path>
        <circle id="trace-origin-one" class="tip" r="3"></circle>
        <circle id="trace-origin-two" class="tip" r="3"></circle>
        <path id="trace-tip" class="tip"></path>
      </g>
      <g id="link-lines">
        <path id="doc-link" class="link"></path>
        <circle id="link-start" class="knob" r="4"></circle>
        <circle id="link-end" class="knob" r="4"></circle>
      </g>
    </svg>
  </div>

  <div class="stage-legend">
    <button id="demo-trace" class="chip" type="button" aria-pressed="true">追踪引用</button>
    <button id="demo-link" class="chip" type="button" aria-pressed="true">链接到文档</button>
    <button id="demo-play" class="chip" type="button" aria-pressed="true">暂停演示</button>
    <button id="demo-reset" class="chip" type="button">重置演示</button>
  </div>
</div>
```

```javascript
const $ = id => document.getElementById(id);
const reduceMotion = window.matchMedia("(prefers-reduced-motion: reduce)");
const COST = 350, LAST_PROFIT = 180;
const defaultRevenue = Number($("demo-revenue").defaultValue);
let demoRevenue = defaultRevenue, traceEnabled = true, linkEnabled = true, selectedCell = "B4";

const money = v => v.toLocaleString("zh-CN", { maximumFractionDigits: 0 });

function flashSynced() {
  if (reduceMotion.matches) return;
  $("demo-stage").querySelectorAll(".linked, #demo-b4").forEach(el => {
    el.classList.remove("flash");
    void el.offsetWidth;
    el.classList.add("flash");
  });
}

function drawDemo() {
  const stage = $("demo-stage"), bounds = stage.getBoundingClientRect();
  if (!bounds.width) return;
  $("demo-overlay").setAttribute("viewBox", `0 0 ${bounds.width} ${bounds.height}`);
  const pt = (id, rx, ry) => {
    const r = $(id).getBoundingClientRect();
    return { x: r.left - bounds.left + r.width * rx, y: r.top - bounds.top + r.height * ry };
  };
  const a = pt("demo-b2", 0.09, 0.5), b = pt("demo-b3", 0.09, 0.5), c = pt("demo-b4", 0.12, 0.5);
  const sheet = stage.querySelector(".win.sheet").getBoundingClientRect();
  const doc = stage.querySelector(".win.doc").getBoundingClientRect();
  const gap = doc.left - bounds.left, wide = gap > 45;
  const start = wide ? { x: gap * 0.38, y: sheet.bottom - bounds.top - 4 } : { x: bounds.width * 0.31, y: sheet.bottom - bounds.top };
  const end = wide ? { x: gap + 1, y: doc.top - bounds.top + doc.height * 0.46 } : { x: bounds.width * 0.66, y: doc.top - bounds.top };

  $("trace-lines").style.opacity = traceEnabled && selectedCell === "B4" ? "1" : "0";
  $("link-lines").style.opacity = linkEnabled ? "1" : "0";
  $("trace-one").setAttribute("d", `M${a.x},${a.y} Q${a.x - 25},${c.y} ${c.x},${c.y}`);
  $("trace-two").setAttribute("d", `M${b.x},${b.y} Q${b.x - 15},${c.y} ${c.x},${c.y}`);
  $("trace-tip").setAttribute("d", `M${c.x},${c.y} l-8,-5 v10 z`);
  [["trace-origin-one", a], ["trace-origin-two", b], ["link-start", start], ["link-end", end]].forEach(([id, p]) => {
    $(id).setAttribute("cx", String(p.x));
    $(id).setAttribute("cy", String(p.y));
  });
  $("doc-link").setAttribute("d", wide
    ? `M${start.x},${start.y} V${end.y - 16} q0,16 16,16 H${end.x}`
    : `M${start.x},${start.y} C${start.x},${end.y} ${end.x},${start.y} ${end.x},${end.y}`);
}

function updateDemo(raw, source, flash = true) {
  const n = Number(raw);
  if (!Number.isFinite(n) || raw === "") return;
  demoRevenue = Math.round(Math.max(0, Math.min(99999, n)));
  const profit = demoRevenue - COST, growth = ((profit - LAST_PROFIT) / LAST_PROFIT) * 100;
  if (source !== "number") $("demo-revenue").value = String(demoRevenue);
  $("rev-range").value = String(Math.max(300, Math.min(900, demoRevenue)));
  $("demo-b4").textContent = money(profit);
  $("demo-status-bar").classList.toggle("is-paused", !linkEnabled);
  if (linkEnabled) {
    $("demo-doc-revenue").textContent = money(demoRevenue);
    $("demo-doc-profit").textContent = money(profit);
    $("demo-doc-growth").textContent = `${Math.abs(growth).toFixed(1)}%`;
    $("demo-direction").textContent = growth >= 0 ? "增长" : "下降";
    $("demo-status").textContent = "3 处数据链接到利润简表，已同步";
    if (flash) flashSynced();
  } else {
    $("demo-status").textContent = "链接已暂停 · 文档保留上次同步结果";
  }
  requestAnimationFrame(drawDemo);
}

function selectCell(isCost) {
  selectedCell = isCost ? "B3" : "B4";
  $("demo-ref").textContent = selectedCell;
  $("demo-formula").textContent = isCost ? "350" : "=B2-B3";
  $("demo-b3").classList.toggle("sel", isCost);
  $("demo-b4").classList.toggle("sel", !isCost);
  $("demo-b2").classList.toggle("dep", !isCost && traceEnabled);
  $("demo-b3").classList.toggle("dep", !isCost && traceEnabled);
  drawDemo();
}

$("demo-revenue").addEventListener("input", e => updateDemo(e.target.value, "number"));
$("rev-range").addEventListener("input", e => updateDemo(e.target.value, "range"));
$("demo-trace").addEventListener("click", e => {
  traceEnabled = !traceEnabled;
  e.currentTarget.setAttribute("aria-pressed", String(traceEnabled));
  selectCell(selectedCell === "B3");
});
$("demo-link").addEventListener("click", e => {
  linkEnabled = !linkEnabled;
  e.currentTarget.setAttribute("aria-pressed", String(linkEnabled));
  updateDemo(demoRevenue, "toggle", linkEnabled);
});
$("demo-b3").addEventListener("click", () => selectCell(true));
$("demo-b4").addEventListener("click", () => selectCell(false));
$("demo-reset").addEventListener("click", () => {
  traceEnabled = linkEnabled = true;
  $("demo-trace").setAttribute("aria-pressed", "true");
  $("demo-link").setAttribute("aria-pressed", "true");
  updateDemo(defaultRevenue, "reset", true);
  selectCell(false);
});

const samples = [640, 720, 510, 590, 680, defaultRevenue];
let playing = !reduceMotion.matches, idx = 0, timer = null;
const playBtn = $("demo-play");
function syncPlayback() {
  clearInterval(timer);
  const running = playing && !document.hidden;
  playBtn.setAttribute("aria-pressed", String(playing));
  playBtn.textContent = playing ? "暂停演示" : "播放演示";
  if (running) timer = setInterval(() => updateDemo(samples[idx++ % samples.length], "auto", true), 3600);
}
["focusin", "pointerdown", "input", "click"].forEach(ev => {
  $("live-demo").addEventListener(ev, e => {
    if (playing && e.target !== playBtn && e.target.closest("input, button, label")) {
      playing = false;
      syncPlayback();
    }
  }, true);
});
playBtn.addEventListener("click", () => {
  playing = !playing;
  if (playing && !linkEnabled) {
    linkEnabled = true;
    $("demo-link").setAttribute("aria-pressed", "true");
    updateDemo(demoRevenue, "resume", true);
  }
  syncPlayback();
});
if (window.ResizeObserver) new ResizeObserver(() => requestAnimationFrame(drawDemo)).observe($("demo-stage"));
updateDemo(defaultRevenue, "init", false);
syncPlayback();
```
