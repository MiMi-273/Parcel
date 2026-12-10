// build.js が parcel-scriptlab.yaml から生成したファイル。直接は編集しないこと。
Office.onReady(function () {
// nw: 縮尺固定で使う元の幅 (ファイルは画素数、スライドの図形は pt×4/3)
                                                                                
// titleSize / bodySize: このページだけの文字サイズ (未指定なら設定欄の値)
// counts: {} ごとの画像の枚数 (未指定なら均等に割り振る)
// fixScale: 画像どうしの縮尺をそろえる (元の大きさの比を保つ)
                                                                                                                                                                     
                                                           
                                                                                                                         

let GAP = 6;             // 画像どうしの間隔 (pt)。設定欄の値で cfg() が更新する
let TGAP = 0;            // 文字と図形の間隔 (pt)。同上
const TEXT_PAD = 4;      // 高さの見積もりにだけ持たせる少しの余裕
// テキストボックスの内部の余白 (左・上・下, pt)。タイトルと本文で別々に設定でき、cfg() が更新する
                                               
let TPAD      = { l: 0, t: 0, b: 0 };
let BPAD      = { l: 0, t: 0, b: 0 };
const MAX_PX = 2400;     // これより大きい画像は縮小してから挿入
const pages         = [];
let nextId = 1;

const $ = (id        ) => document.getElementById(id)       ;
$("generate").onclick = () => generate(true).catch(showError);
$("gen-all").onclick = () => generate(false).catch(showError);

// 設定欄の値はこのブラウザに保存し、次回 Run したときにも既定値として使う
const SETTINGS_KEY = "autoLayoutSlides.settings";   // 旧名のまま (変えると保存済みの既定値が消えるため)
const SETTING_IDS = ["ratio", "titleSize", "bodySize", "font", "margin", "gap", "textGap",
  "tPadL", "tPadT", "tPadB", "bPadL", "bPadT", "bPadB",
  "e1B", "e1I", "e1U", "e1C", "e1Col", "e2B", "e2I", "e2U", "e2C", "e2Col"];
// チェックボックスは checked、それ以外は value を保存する
const isCheck = (el                  ) => el.type === "checkbox";
function loadSettings() {
  try {
    const saved = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}");
    SETTING_IDS.forEach((id) => {
      if (saved[id] === undefined) return;
      if (isCheck($(id))) $(id).checked = saved[id] === true || saved[id] === "true"; else $(id).value = saved[id];
    });
  } catch (e) { /* 保存値が壊れていれば初期値のまま */ }
}
function saveSettings() {
  const v                       = {};
  SETTING_IDS.forEach((id) => (v[id] = isCheck($(id)) ? $(id).checked : $(id).value));
  try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(v)); } catch (e) { /* 保存できない環境 */ }
}
loadSettings();
SETTING_IDS.forEach((id) => ($(id).onchange = () => { saveSettings(); applyEmphasisCss(); renderPages(); }));

// 強調 ({文字} = 1, {{文字}} = 2) の見た目。チェックした項目だけを、元の書式に足す
                                                                                             
function emphasis(level        )           {
  const k = "e" + (level >= 2 ? 2 : 1);
  return { bold: $(k + "B").checked, italic: $(k + "I").checked, underline: $(k + "U").checked, color: $(k + "C").checked ? $(k + "Col").value : null };
}
function applyEmphasisCss() {
  let el = document.getElementById("em-style");
  if (!el) { el = document.createElement("style"); el.id = "em-style"; document.head.appendChild(el); }
  el.textContent = [1, 2].map((lv) => {
    const e = emphasis(lv);
    return `.em${lv}{${e.bold ? "font-weight:bold;" : ""}${e.italic ? "font-style:italic;" : ""}${e.underline ? "text-decoration:underline;" : ""}${e.color ? `color:${e.color};` : ""}}`;
  }).join("\n");
}
applyEmphasisCss();

function setStatus(msg        , isError = false) {
  $("status").textContent = msg;
  $("status").className = isError ? "error" : "";
}
function showError(e     ) { console.error(e); setStatus(String(e && e.message ? e.message : e), true); }

// PowerPoint の外 (ブラウザで直接開いたときなど) では requirements が無い
const inPowerPoint = !!(Office.context && Office.context.requirements);
if (!inPowerPoint) {
  setStatus("プレビューのみ");
} else if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.5")) {
  setStatus("PowerPointApi 1.5 未対応", true);
}

function cfg() {
  const W = $("ratio").value === "4:3" ? 720 : 960;
  const gap = Number($("gap").value);
  GAP = isFinite(gap) && gap >= 0 ? gap : 6;
  const tgap = Number($("textGap").value);
  TGAP = isFinite(tgap) && tgap >= 0 ? tgap : 0;
  const num = (id        ) => { const v = Number($(id).value); return isFinite(v) && v >= 0 ? v : 0; };
  TPAD = { l: num("tPadL"), t: num("tPadT"), b: num("tPadB") };
  BPAD = { l: num("bPadL"), t: num("bPadT"), b: num("bPadB") };
  const margin = Number($("margin").value);
  return {
    W, H: 540,
    titleSize: Number($("titleSize").value) || 28,
    bodySize: Number($("bodySize").value) || 18,
    font: ($("font").value || "").trim(),
    margin: isFinite(margin) && margin >= 0 ? margin : 20,
  };
}

// 文字サイズ (ページに指定があればそれ、なければ設定欄の値)
function sizesOf(p      ) {
  const c = cfg();
  return { titleSize: p.titleSize || c.titleSize, bodySize: p.bodySize || c.bodySize };
}

// ===== レイアウト計算 =====

// 本文 (記法つき) の必要な高さの概算 (全角=1文字, 半角=0.55文字)。{文字,10} の大きさも数える
function textHeight(text        , w        , size        )         {
  const { plain, runs, paras } = parseMarkup(text);
  const lineW = Math.max(1, Math.floor((w - BPAD.l - TEXT_PAD) / size)) * size;
  let h = 0;
  for (const p of paras) {
    let len = 0, top = size;
    for (let i = p.start; i < p.start + p.length; i++) {
      const r = runs.find((q) => q.size && i >= q.start && i < q.start + q.length);
      const sz = r ? r.size : size;
      if (sz > top) top = sz;
      len += (/[\x00-\x7F]/.test(plain[i]) ? 0.55 : 1) * sz;
    }
    h += Math.max(1, Math.ceil(len / lineW)) * top * 1.35;
  }
  return h + TEXT_PAD + BPAD.t + BPAD.b;
}

// 記法の中で一番大きい文字サイズ (タイトルの高さに使う)
function maxRunSize(text        , size        )         {
  return parseMarkup(text).runs.reduce((m, r) => Math.max(m, r.size || 0), size);
}

// ===== 記法 =====
// {文字}   → 強調1 (既定は太字)
// {{文字}} → 強調2 (既定は太字・赤)。見た目は設定欄で変えられる
// 末尾に「,数字」を付けると文字サイズ (pt) の指定。このときは括弧の数が1つずれる:
//   {文字,10} → 10pt   {{文字,10}} → 強調1 + 10pt   {{{文字,10}}} → 強調2 + 10pt
// 行頭の「- 」「・」「• 」→ 行頭記号、「1. 」「1) 」→ 段落番号
// 行頭の字下げ (Tab / 全角スペース / 半角スペース2つ) 1つごとに 1 段下げる
// {} だけの行 → 画像を入れる位置
// level: 0 = 強調なし (サイズだけ), 1 = 強調1, 2 = 強調2
                                                                           
const SIZE_RE = /^(.*?)\s*[,，]\s*(\d+(?:\.\d+)?)\s*$/;
                                                                                                 
const IMAGE_MARK = "{}";
const BULLET_RE = /^([ \t　]*)(?:([-•]|\d+[.)．）])[ \t　]+|(・)[ \t　]*)/;

function indentOf(s        )         {
  let n = 0, spaces = 0;
  for (const ch of s) {
    if (ch === " ") { if (++spaces === 2) { n++; spaces = 0; } }
    else { n++; spaces = 0; }   // Tab / 全角スペース
  }
  return n;
}

function parseMarkup(text        )                                                {
  const re = /\{\{\{([^{}\n]+?)\}\}\}|\{\{([^{}\n]+?)\}\}|\{([^{}\n]+?)\}/g;
  let plain = "";
  const runs        = [];
  const paras         = [];
  text.split("\n").forEach((raw, li) => {
    if (li > 0) plain += "\n";
    let line = raw, kind               = "none", level = 0;
    const b = BULLET_RE.exec(line);
    if (b) {
      kind = b[2] && /\d/.test(b[2]) ? "number" : "bullet";
      level = indentOf(b[1]);
      line = line.substring(b[0].length);
    }
    const pStart = plain.length;
    let last = 0, m                        ;
    re.lastIndex = 0;
    while ((m = re.exec(line))) {
      plain += line.substring(last, m.index);
      const braces = m[1] !== undefined ? 3 : m[2] !== undefined ? 2 : 1;
      let inner = m[1] !== undefined ? m[1] : m[2] !== undefined ? m[2] : m[3];
      const sm = SIZE_RE.exec(inner);
      const size = sm ? Number(sm[2]) : 0;
      if (sm && sm[1] && size >= 1 && size <= 400) {
        inner = sm[1];
        runs.push({ start: plain.length, length: inner.length, level: braces - 1, size });
      } else {
        runs.push({ start: plain.length, length: inner.length, level: braces >= 2 ? 2 : 1 });
      }
      plain += inner;
      last = re.lastIndex;
    }
    plain += line.substring(last);
    paras.push({ start: pStart, length: plain.length - pStart, kind, level });
  });
  return { plain, runs, paras };
}

function escapeHtml(s        )         {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// プレビュー用 HTML: 段落ごとに行頭記号・字下げ・強調を付ける
function markupHtml(text        , W        )         {
  const { plain, runs, paras } = parseMarkup(text);
  const counters           = [];
  return paras.map((p) => {
    let html = "", pos = p.start;
    const end = p.start + p.length;
    for (const r of runs) {
      if (r.start < p.start || r.start >= end) continue;
      html += escapeHtml(plain.substring(pos, r.start));
      const cls = r.level ? ` class="em${r.level}"` : "";
      const st = r.size ? ` style="font-size:${(r.size / W) * 100}cqw"` : "";
      html += `<span${cls}${st}>${escapeHtml(plain.substr(r.start, r.length))}</span>`;
      pos = r.start + r.length;
    }
    html += escapeHtml(plain.substring(pos, end)) || "&nbsp;";
    if (p.kind === "number") { counters[p.level] = (counters[p.level] || 0) + 1; counters.length = p.level + 1; }
    else counters.length = 0;
    const mark = p.kind === "bullet" ? "•" : p.kind === "number" ? counters[p.level] + "." : "";
    const indent = p.level * 1.5 + (mark ? 1.2 : 0);
    return `<div class="para" style="padding-left:${indent}em">${mark ? `<span class="mark">${mark}</span>` : ""}${html}</div>`;
  }).join("");
}

// n 枚を順番どおりに何段かに分ける分け方 (n<=8 は全通り, それより多いときは均等割りのみ)
function compositions(n        )             {
  const out             = [];
  if (n > 8) {
    for (let r = 1; r <= n; r++) {
      const base = Math.floor(n / r), rem = n % r;
      out.push(Array.from({ length: r }, (_, i) => base + (i < rem ? 1 : 0)));
    }
    return out;
  }
  const rec = (rest        , acc          ) => {
    if (rest === 0) { out.push(acc.slice()); return; }
    for (let k = 1; k <= rest; k++) { acc.push(k); rec(rest - k, acc); acc.pop(); }
  };
  rec(n, []);
  return out;
}

// 段ごとに高さをそろえ、縦横比を保ったまま枠いっぱいに並べる (vertical=true なら列で並べる)
// nat (縮尺固定のとき): 各画像の元の幅。全部を同じ倍率で縮め、元の大きさの比を保つ
function arrange(aspects          , box      , sizes          , vertical         , nat                  )                {
  const a = vertical ? aspects.map((x) => 1 / x) : aspects;
  const W = vertical ? box.h : box.w;
  const H = vertical ? box.w : box.h;
  if (nat) return arrangeFixed(a, nat.map((v, i) => (vertical ? v / aspects[i] : v)), box, sizes, vertical, W, H);
  const rows                                   = [];
  let idx = 0;
  for (const k of sizes) {
    const items           = [];
    for (let j = 0; j < k; j++) items.push(idx + j);
    const sumA = items.reduce((s, i) => s + a[i], 0);
    const h = (W - GAP * (k - 1)) / sumA;
    if (h <= 0) return null;
    rows.push({ items, h });
    idx += k;
  }
  const availH = H - GAP * (rows.length - 1);
  if (availH <= 0) return null;
  const totalH = rows.reduce((s, r) => s + r.h, 0);
  const s = Math.min(1, availH / totalH);
  let y = (H - (totalH * s + GAP * (rows.length - 1))) / 2;
  const rects         = new Array(aspects.length);
  for (const r of rows) {
    const h = r.h * s;
    const rowW = r.items.reduce((acc, i) => acc + a[i] * h, 0) + GAP * (r.items.length - 1);
    let x = (W - rowW) / 2;
    for (const i of r.items) {
      const w = a[i] * h;
      rects[i] = vertical
        ? { x: box.x + y, y: box.y + x, w: h, h: w }
        : { x: box.x + x, y: box.y + y, w, h };
      x += w + GAP;
    }
    y += h + GAP;
  }
  return rects;
}

// 縮尺固定の並べ方: 段の中では上下中央、倍率は全画像で共通 (段の幅と全体の高さの両方に収まる最大)
// a / nw は並べる向きに直した縦横比と元の幅
function arrangeFixed(a          , nw          , box      , sizes          , vertical         , W        , H        )                {
  const rows             = [];
  let idx = 0;
  for (const k of sizes) { rows.push(Array.from({ length: k }, (_, j) => idx + j)); idx += k; }
  const rowH = rows.map((items) => Math.max(...items.map((i) => nw[i] / a[i])));
  const sumH = rowH.reduce((s, v) => s + v, 0);
  let k = (H - GAP * (rows.length - 1)) / sumH;
  for (const items of rows) k = Math.min(k, (W - GAP * (items.length - 1)) / items.reduce((s, i) => s + nw[i], 0));
  if (!(k > 0)) return null;
  const rects         = new Array(a.length);
  let y = (H - (sumH * k + GAP * (rows.length - 1))) / 2;
  rows.forEach((items, ri) => {
    const rh = rowH[ri] * k;
    let x = (W - (items.reduce((s, i) => s + nw[i] * k, 0) + GAP * (items.length - 1))) / 2;
    for (const i of items) {
      const w = nw[i] * k, h = w / a[i], yy = y + (rh - h) / 2;
      rects[i] = vertical ? { x: box.x + yy, y: box.y + x, w: h, h: w } : { x: box.x + x, y: box.y + yy, w, h };
      x += w + GAP;
    }
    y += rh + GAP;
  });
  return rects;
}

function arrangeLabel(sizes          , vertical         )         {
  if (sizes.length === 1 && sizes[0] === 1) return "1枚";
  if (sizes.length === 1) return vertical ? "縦並び" : "横並び";
  if (sizes.every((k) => k === 1)) return vertical ? "横並び" : "縦並び";
  return vertical ? `${sizes.length}列(${sizes.join("/")})` : `${sizes.length}段(${sizes.join("/")})`;
}

                                                           

// 枠の中での画像の並べ方を全部試し、点数順に返す (refSize: 割合を計る基準の面積)
// 点数はほぼ画像の合計面積。大きさのそろい具合は同じくらいの面積どうしの決め手にだけ使う
function arrangements(aspects          , box      , refSize        , nat                  )        {
  const out        = [];
  if (box.w < 40 || box.h < 40) return out;
  const n = aspects.length;
  for (const sizes of compositions(n)) {
    for (const vertical of [false, true]) {
      if (n === 1 && vertical) continue;
      const rects = arrange(aspects, box, sizes, vertical, nat);
      if (!rects) continue;
      const areas = rects.map((r) => r.w * r.h);
      const coverage = areas.reduce((s, v) => s + v, 0) / refSize;   // 画像が占める割合
      const balance = Math.min(...areas) / Math.max(...areas);        // 画像サイズのそろい具合
      out.push({ rects, score: nat ? coverage : coverage * (0.92 + 0.08 * balance), label: arrangeLabel(sizes, vertical) });
    }
  }
  out.sort((x, y) => y.score - x.score);
  return out;
}

// 本文を「文章」と「画像の位置 ({} だけの行)」に分ける
                                              
                                             
                            

function splitBody(body        )        {
  const segs        = [];
  let buf           = [];
  const flush = () => {
    const t = buf.join("\n").replace(/^(\s*\n)+/, "").replace(/(\n\s*)+$/, "");
    if (t.trim()) segs.push({ kind: "text", text: t });
    buf = [];
  };
  for (const line of body.split("\n")) {
    if (line.trim() === IMAGE_MARK) { flush(); segs.push({ kind: "img", count: 0 }); }
    else buf.push(line);
  }
  flush();
  return segs;
}

// 画像全体の点数: 占める面積が大きいほど高い
// {} が複数あるときは、1か所だけ極端に小さくならないよう、そろい具合も少し見る (縮尺固定なら面積だけ)
function scoreRects(rects        , refSize        , fixed = false)         {
  const areas = rects.map((r) => r.w * r.h);
  const coverage = areas.reduce((s, v) => s + v, 0) / refSize;
  const balance = Math.min(...areas) / Math.max(...areas);
  return fixed ? coverage : coverage * Math.pow(balance, 0.25);
}

// 縮尺固定で {} が複数あるとき、ブロックごとの倍率を一番小さいものにそろえる (左右は中央、上は 0 基準)
function unifyScale(chosen       , natGroups                   , cx        )           {
  if (!natGroups) return chosen.map((a) => a.rects);
  const ks = chosen.map((a, i) => a.rects[0].w / natGroups[i][0]);
  const kmin = Math.min(...ks);
  return chosen.map((a, i) => {
    const f = kmin / ks[i];
    return a.rects.map((q) => ({ x: cx + (q.x - cx) * f, y: q.y * f, w: q.w * f, h: q.h * f }));
  });
}

// {} が複数あるとき、画像用の高さの配分案 (3か所までは 1/8 刻みで全通り)
function splitWeights(counts          )             {
  const k = counts.length;
  if (k === 1) return [[1]];
  const n = counts.reduce((s, v) => s + v, 0);
  if (k > 3) return [counts.map((c) => c / n)];
  const S = 8, out             = [];
  const rec = (left        , acc          ) => {
    if (acc.length === k - 1) { out.push(acc.concat(left).map((v) => v / S)); return; }
    for (let v = 1; v <= left - (k - 1 - acc.length); v++) rec(left - v, acc.concat(v));
  };
  rec(S, []);
  return out;
}

// 本文中の {} の位置に画像を入れ、文章と画像を上から順に積む
function flowCandidates(p      , segs       , titleR             , area      , bodySize        )         {
  const n = p.images.length;
  const slots = segs.filter((s) => s.kind === "img")            ;
  // 画像を {} に順番に割り振る (割り切れないときは前の {} に多く)
  if (p.counts && p.counts.length === slots.length) slots.forEach((s, i) => (s.count = p.counts[i]));
  else slots.forEach((s, i) => (s.count = Math.floor(n / slots.length) + (i < n % slots.length ? 1 : 0)));
  const items = segs.filter((s) => s.kind === "text" || s.count > 0);
  const texts = items.filter((s) => s.kind === "text")             ;
  const blocks = items.filter((s) => s.kind === "img")            ;

  // 文章の高さを先に確保し、残りを画像に回す (足りなければ文章側を詰めて減点)
  const need = texts.map((t) => textHeight(t.text, area.w, bodySize));
  const gaps = TGAP * (items.length - 1);
  const textTotal = need.reduce((s, v) => s + v, 0);
  const room = area.h - gaps - 60 * blocks.length;
  const tScale = textTotal > room ? Math.max(0.2, room / textTotal) : 1;
  const imgTotal = area.h - gaps - textTotal * tScale;

  const aspects = p.images.map((im) => im.w / im.h);
  const refSize = area.w * area.h;
  const nat = natOf(p);
  const groups             = [];
  const natGroups                    = nat ? [] : null;
  let start = 0;
  for (const b of blocks) {
    groups.push(aspects.slice(start, start + b.count));
    if (natGroups) natGroups.push(nat.slice(start, start + b.count));
    start += b.count;
  }
  const cx = area.x + area.w / 2;

  // 画像に回す高さを {} ごとにどう配分するかを試し、全体の点数が最も高いものを使う
  let blockArrs                 = null;
  let bestScore = -Infinity;
  for (const w of splitWeights(blocks.map((b) => b.count))) {
    const arrs = groups.map((g, i) => arrangements(g, { x: area.x, y: 0, w: area.w, h: imgTotal * w[i] }, refSize, natGroups && natGroups[i]));
    if (arrs.some((a) => a.length === 0)) continue;
    const s = scoreRects(([]          ).concat(...unifyScale(arrs.map((a) => a[0]), natGroups, cx)), refSize, !!nat);
    if (s > bestScore) { bestScore = s; blockArrs = arrs; }
  }
  if (!blockArrs) return [];

  const out         = [];
  const maxRank = Math.min(12, Math.max(...blockArrs.map((a) => a.length)));
  for (let r = 0; r < maxRank; r++) {
    const bodies                                 = [];
    const images         = [];
    const labels           = [];
    // 1) 各要素の高さを決める (画像は上下の余白を詰めた高さ)
                                                                             
    const placed          = [];
    const chosen = blockArrs.map((arrs) => arrs[Math.min(r, arrs.length - 1)]);
    const scaled = unifyScale(chosen, natGroups, cx);
    let ti = 0, bi = 0;
    for (const s of items) {
      if (s.kind === "text") {
        placed.push({ h: need[ti++] * tScale, text: s.text });
      } else {
        const rects = scaled[bi];
        const minY = Math.min(...rects.map((q) => q.y));
        const maxY = Math.max(...rects.map((q) => q.y + q.h));
        placed.push({ h: maxY - minY, rects, minY });
        labels.push(chosen[bi++].label);
      }
    }
    // 2) 文章と画像を「文字と図形の間隔」で詰めて上から積む (余りは下に残す)
    const gap = TGAP;
    let y = area.y;
    for (const q of placed) {
      if (q.text !== undefined) bodies.push({ rect: { x: area.x, y, w: area.w, h: q.h }, text: q.text });
      else for (const im of q.rects) images.push({ x: im.x, y: im.y - q.minY + y, w: im.w, h: im.h });
      y += q.h + gap;
    }
    out.push({ label: "本文に挿入: " + labels.join("・"), title: titleR, bodies, images, score: scoreRects(images, refSize, !!nat) - (1 - tScale) * 0.8 });
  }
  out.sort((x, y) => y.score - x.score);
  const seen                           = {};
  return out.filter((c) => (seen[c.label] ? false : (seen[c.label] = true)));
}

// 縮尺固定なら各画像の元の幅、そうでなければ null
function natOf(p      )                  {
  return p.fixScale && p.images.length > 1 ? p.images.map((im) => im.nw || im.w) : null;
}

const TITLE_TOP = (0.4 / 2.54) * 72;   // タイトルの縦位置 0.4 cm (pt に換算)

// 候補レイアウトを全部作って点数順に並べる
function candidates(p      )         {
  const { W, H, margin } = cfg();
  const { titleSize, bodySize } = sizesOf(p);
  const M = margin;
  let top = Math.round(M * 0.7);
  let titleR              = null;
  if (p.title.trim()) {
    const th = maxRunSize(p.title, titleSize) * 1.3 + TEXT_PAD + TPAD.t + TPAD.b;
    titleR = { x: M, y: TITLE_TOP, w: W - 2 * M, h: th };
    top = TITLE_TOP + th + TGAP;
  }
  const area       = { x: M, y: top, w: W - 2 * M, h: H - top - M };
  const n = p.images.length;
  const segs = splitBody(p.body);

  // 本文に {} の行があれば、その位置に画像を入れる
  if (n > 0 && segs.some((s) => s.kind === "img")) {
    const flow = flowCandidates(p, segs, titleR, area, bodySize);
    if (flow.length) return flow;
  }

  const body = (segs.filter((s) => s.kind === "text")             ).map((s) => s.text).join("\n");
  const hasBody = !!body.trim();

  if (n === 0) {
    return [{ label: hasBody ? "テキストのみ" : "タイトルのみ", title: titleR, bodies: hasBody ? [{ rect: area, text: body }] : [], images: [], score: 1 }];
  }

  // 本文と画像の領域の分け方
                                                           
                                                                             
  const splits          = [];
  if (!hasBody) {
    splits.push({ side: "none", body: null, img: area, penalty: 0 });
  } else {
    const need = textHeight(body, area.w, bodySize);
    const bh = Math.max(bodySize * 1.35 + TEXT_PAD + BPAD.t + BPAD.b, Math.min(need, area.h * 0.45));
    const pen = need > bh ? (need - bh) / need : 0;
    const rest = area.h - bh - TGAP;
    splits.push({ side: "top", body: { x: area.x, y: area.y, w: area.w, h: bh }, img: { x: area.x, y: area.y + bh + TGAP, w: area.w, h: rest }, penalty: pen });
    splits.push({ side: "bottom", body: { x: area.x, y: area.y + area.h - bh, w: area.w, h: bh }, img: { x: area.x, y: area.y, w: area.w, h: rest }, penalty: pen + 0.01 });
    // 本文を横に置く幅: 5% 刻み + 本文がちょうど収まる一番狭い幅 (画像の面積を最大にしやすい)
    const fracs = [0.15, 0.2, 0.25, 0.3, 0.35, 0.4, 0.45, 0.5, 0.55, 0.6];
    for (let f = 0.1; f <= 0.7; f += 0.01) {
      if (textHeight(body, area.w * f, bodySize) <= area.h) { fracs.push(f); break; }
    }
    for (const frac of fracs) {
      const bw = Math.round(area.w * frac);
      const iw = area.w - bw - TGAP;
      splits.push({ side: "left", body: { x: area.x, y: area.y, w: bw, h: area.h }, img: { x: area.x + bw + TGAP, y: area.y, w: iw, h: area.h }, penalty: 0 });
      splits.push({ side: "right", body: { x: area.x + area.w - bw, y: area.y, w: bw, h: area.h }, img: { x: area.x, y: area.y, w: iw, h: area.h }, penalty: 0.01 });
    }
  }

  // 画像を本文にぴったり寄せ、余った幅は本文に回す
  const fit = (sp       , rects        )                                                                       => {
    if (sp.side === "none") return { body: null, rects, penalty: 0, label: "" };
    const bx = Math.min(...rects.map((r) => r.x)), by = Math.min(...rects.map((r) => r.y));
    const bw = Math.max(...rects.map((r) => r.x + r.w)) - bx, bh = Math.max(...rects.map((r) => r.y + r.h)) - by;
    let dx = 0, dy = 0, b = { ...sp.body };
    if (sp.side === "top") dy = b.y + b.h + TGAP - by;
    else if (sp.side === "bottom") { dy = area.y - by; b.y = area.y + bh + TGAP; }
    else if (sp.side === "left") { dx = area.x + area.w - bw - bx; b.w = area.w - bw - TGAP; }
    else { dx = area.x - bx; b.x = area.x + bw + TGAP; b.w = area.w - bw - TGAP; }
    const moved = rects.map((r) => ({ x: r.x + dx, y: r.y + dy, w: r.w, h: r.h }));
    let penalty = sp.penalty;
    if (sp.side === "left" || sp.side === "right") {
      const need = textHeight(body, b.w, bodySize);
      penalty += need > area.h ? (need - area.h) / need : 0;
    }
    const name = { top: "本文上", bottom: "本文下", left: "本文左", right: "本文右" }[sp.side];
    const label = sp.side === "left" || sp.side === "right" ? `${name}${Math.round((b.w / area.w) * 100)}%` : name;
    return { body: b, rects: moved, penalty, label };
  };

  const aspects = p.images.map((im) => im.w / im.h);
  const areaSize = area.w * area.h;
  const nat = natOf(p);
  const out         = [];
  for (const sp of splits) {
    for (const a of arrangements(aspects, sp.img, areaSize, nat)) {
      const f = fit(sp, a.rects);
      const label = [f.label, a.label].filter((s) => s).join(" + ");
      out.push({ label, title: titleR, bodies: f.body ? [{ rect: f.body, text: body }] : [], images: f.rects, score: a.score - f.penalty * 0.8 });
    }
  }
  out.sort((x, y) => y.score - x.score);
  const seen                           = {};
  return out.filter((c) => (seen[c.label] ? false : (seen[c.label] = true))).slice(0, 12);
}

// ===== 画面 =====

// ページは複数持てるが、画面には選択中の1ページだけを出す (上のタブで切り替え)
let cur = 0;
const isEmpty = (p      ) => !p.title.trim() && !p.body.trim() && !p.images.length;
// 縮尺固定の on/off は最後に選んだものを新しいページの既定にする
const FIX_KEY = "parcel.fixScale";
const lastFix = () => { try { return localStorage.getItem(FIX_KEY) === "1"; } catch (e) { return false; } };
const newPage = ()       => ({ id: nextId++, title: "", body: "", images: [], choice: 0, fixScale: lastFix() });

function addPage() {
  pages.splice(cur + 1, 0, newPage());
  cur = pages.length === 1 ? 0 : cur + 1;
  renderPages();
}

// ページの操作 (タブのボタン・ページ操作のボタンから呼ぶ)
function pageAction(a        , i         ) {
  if (a === "go") cur = i;
  else if (a === "add") return addPage();
  else if (a === "dup") {
    const p = pages[cur];
    pages.splice(cur + 1, 0, { ...p, id: nextId++, images: p.images.slice() });
    cur++;
  } else if (a === "back" && cur > 0) {
    pages.splice(cur - 1, 0, pages.splice(cur, 1)[0]);
    cur--;
  } else if (a === "fwd" && cur < pages.length - 1) {
    pages.splice(cur + 1, 0, pages.splice(cur, 1)[0]);
    cur++;
  } else if (a === "del") {
    if (pages.length === 1) pages[0] = newPage();   // 最後の1ページは空にするだけ
    else { pages.splice(cur, 1); cur = Math.min(cur, pages.length - 1); }
  }
  renderPages();
}

function renderTabs() {
  const bar = $("tabs")               ;
  bar.innerHTML = pages.map((p, i) =>
    `<button class="tab${i === cur ? " on" : ""}${isEmpty(p) ? " empty" : ""}" data-p="${i}" title="${escapeHtml(p.title || "（タイトルなし）")}">${i + 1}</button>`
  ).join("") + `<button class="tab add" data-pa="add" title="ページを追加">＋</button>`;
  
  $("gen-all").textContent = `全 ${pages.length} ページ`;
  ($("back")                     ).disabled = cur === 0;
  ($("fwd")                     ).disabled = cur === pages.length - 1;
}

function renderPages() {
  if (cur >= pages.length) cur = pages.length - 1;
  const list = $("pages")               ;
  list.innerHTML = "";
  list.appendChild(buildCard(pages[cur], cur));
  renderTabs();
}

$("tabs").onclick = (e            ) => {
  const el = (e.target               ).closest("button");
  if (!el) return;
  if (el.hasAttribute("data-p")) pageAction("go", Number(el.getAttribute("data-p")));
  else pageAction(el.getAttribute("data-pa"));
};
$("page-tools").onclick = (e            ) => {
  const el = (e.target               ).closest("button");
  if (el && el.getAttribute("data-pa")) pageAction(el.getAttribute("data-pa"));
};

function buildCard(p      , idx        )              {
  const card = document.createElement("div");
  card.className = "card";
  card.innerHTML = `
    <input class="title" placeholder="タイトル">
    <textarea class="body" rows="4" placeholder="本文"></textarea>
    <div class="drop">
      <div class="thumbs"></div>
      <div class="img-tools">
        <label title="画像どうしの大きさの比を元のまま保つ"><input type="checkbox" data-a="fix">縮尺固定</label>
        <button data-a="clear" title="このページの画像をすべて外す">全削除</button>
      </div>
      <span class="drop-hint">＋ 画像</span>
      <input type="file" accept="image/*" multiple style="display:none">
    </div>
    <div class="preview"></div>
    <div class="pv-head"><button class="nav" data-a="prev" title="前の配置候補">‹</button><span class="pv-label"></span><button class="nav" data-a="next" title="次の配置候補">›</button></div>`;

  const title = card.querySelector(".title")                    ;
  const body = card.querySelector(".body")                       ;
  title.value = p.title;
  body.value = p.body;

  title.oninput = () => { p.title = title.value; p.choice = 0; updatePreview(p, card); };
  body.oninput = () => { p.body = body.value; p.choice = 0; updatePreview(p, card); };
  // Tab キーで字下げ (フォーカス移動の代わりにタブ文字を入れる)
  body.onkeydown = (e) => {
    if (e.key !== "Tab" || e.shiftKey) return;
    e.preventDefault();
    const s = body.selectionStart, t = body.selectionEnd;
    body.value = body.value.substring(0, s) + "\t" + body.value.substring(t);
    body.selectionStart = body.selectionEnd = s + 1;
    p.body = body.value; p.choice = 0; updatePreview(p, card);
  };

  const drop = card.querySelector(".drop")               ;
  const file = drop.querySelector("input")                    ;
  const addAndRefresh = async (files        ) => {
    try {
      await addFiles(p, files);
    } catch (e) { showError(e); }
    renderThumbs(p, card);
    updatePreview(p, card);
  };
  // 画像の一覧は枠の中に出す。一覧のボタンを押したときはファイル選択を開かない
  drop.onclick = (e) => {
    const t = e.target               ;
    if (t !== file && !t.closest(".thumb") && !t.closest(".img-tools")) file.click();
  };
  file.onchange = async () => { await addAndRefresh(Array.from(file.files || [])); file.value = ""; };
  drop.ondragover = (e) => { e.preventDefault(); drop.classList.add("over"); };
  drop.ondragleave = () => drop.classList.remove("over");
  drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove("over"); addAndRefresh(Array.from(e.dataTransfer.files)); };
  card.addEventListener("paste", (e                ) => {
    const files = Array.from(e.clipboardData.items)
      .filter((it) => it.kind === "file" && it.type.indexOf("image/") === 0)
      .map((it) => it.getAsFile());
    if (files.length) { e.preventDefault(); addAndRefresh(files); }
  });

  card.addEventListener("click", (e) => {
    const el = e.target               ;
    const a = el.getAttribute("data-a");
    if (!a) return;
    if (a === "prev" || a === "next") {
      const n = candidates(p).length;
      p.choice = (p.choice + (a === "next" ? 1 : n - 1)) % n;
      updatePreview(p, card);
    } else if (a === "fix") {
      p.fixScale = (el                    ).checked;
      try { localStorage.setItem(FIX_KEY, p.fixScale ? "1" : "0"); } catch (err) { /* 保存できない環境 */ }
      p.choice = 0;
      updatePreview(p, card);
    } else if (a === "rm" || a === "left" || a === "clear") {
      const k = Number(el.getAttribute("data-i"));
      if (a === "clear") p.images = [];
      else if (a === "rm") p.images.splice(k, 1);
      else if (k > 0) p.images.splice(k - 1, 0, p.images.splice(k, 1)[0]);
      p.choice = 0;
      renderThumbs(p, card);
      updatePreview(p, card);
    }
  });

  renderThumbs(p, card);
  updatePreview(p, card);
  return card;
}

function renderThumbs(p      , card             ) {
  const tools = card.querySelector(".img-tools")               ;
  tools.hidden = !p.images.length;
  (tools.querySelector("input")                    ).checked = !!p.fixScale;
  const box = card.querySelector(".thumbs")               ;
  box.innerHTML = "";
  p.images.forEach((im, i) => {
    const t = document.createElement("div");
    t.className = "thumb";
    t.title = `${im.name} (${im.w}×${im.h})`;
    t.style.backgroundImage = `url(${im.dataUrl})`;
    t.innerHTML = `<button data-a="left" data-i="${i}" title="前へ">‹</button><button data-a="rm" data-i="${i}" title="外す">×</button>`;
    box.appendChild(t);
  });
}

function updatePreview(p      , card             ) {
  drawPreview(p, card.querySelector(".preview")               , card.querySelector(".pv-label")               );
  renderTabs();   // タブの「空のページ」表示を更新
}

// 選んでいる配置候補をプレビュー枠に描く
function drawPreview(p      , pv             , labelEl             ) {
  const { W, H } = cfg();
  const { titleSize, bodySize } = sizesOf(p);
  const cands = candidates(p);
  if (p.choice >= cands.length) p.choice = 0;
  const c = cands[p.choice];
  labelEl.textContent = cands.length > 1 ? `${p.choice + 1} / ${cands.length}` : "";
  pv.style.paddingTop = (H / W) * 100 + "%";
  pv.innerHTML = "";
  const put = (r      , cls        ) => {
    const d = document.createElement("div");
    d.className = "box " + cls;
    d.style.left = (r.x / W) * 100 + "%";
    d.style.top = (r.y / H) * 100 + "%";
    d.style.width = (r.w / W) * 100 + "%";
    d.style.height = (r.h / H) * 100 + "%";
    pv.appendChild(d);
    return d;
  };
  // 内部の余白 (左・上・下) をプレビューにも反映
  const padCss = (q     ) => [q.t, 0, q.b, q.l].map((v) => (v / W) * 100 + "cqw").join(" ");
  if (c.title) {
    const d = put(c.title, "t");
    d.innerHTML = markupHtml(p.title, W);
    d.style.fontSize = (titleSize / W) * 100 + "cqw";
    d.style.padding = padCss(TPAD);
  }
  c.bodies.forEach((b) => {
    const d = put(b.rect, "b");
    d.style.padding = padCss(BPAD);
    d.innerHTML = markupHtml(b.text, W);
    d.style.fontSize = (bodySize / W) * 100 + "cqw";
  });
  c.images.forEach((r, i) => {
    const d = put(r, "i");
    if (p.images[i].dataUrl) d.style.backgroundImage = `url(${p.images[i].dataUrl})`;
    else d.textContent = String(i + 1);   // 画像を取得できないときは番号だけ出す
  });
}

// ===== 画像の読み込み =====

async function addFiles(p      , files        ) {
  for (const f of files) {
    if (!f || f.type.indexOf("image/") !== 0) continue;
    p.images.push(await loadImage(f));
  }
  p.choice = 0;
}

async function loadImage(f      )               {
  const dataUrl = await new Promise        ((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result          );
    r.onerror = () => rej(r.error);
    r.readAsDataURL(f);
  });
  const el = await new Promise                  ((res, rej) => {
    const i = new Image();
    i.onload = () => res(i);
    i.onerror = () => rej(new Error(`${f.name} を画像として読み込めません`));
    i.src = dataUrl;
  });
  let w = el.naturalWidth || 800, h = el.naturalHeight || 600, url = dataUrl;
  const nw = w;   // 縮小する前の幅 (縮尺固定に使う)
  const plain = f.type === "image/png" || f.type === "image/jpeg";
  // PNG/JPEG 以外は PNG に変換、大きすぎる画像は縮小
  if (!plain || Math.max(w, h) > MAX_PX) {
    const s = Math.min(1, MAX_PX / Math.max(w, h));
    const cv = document.createElement("canvas");
    cv.width = Math.round(w * s);
    cv.height = Math.round(h * s);
    cv.getContext("2d").drawImage(el, 0, 0, cv.width, cv.height);
    url = f.type === "image/jpeg" ? cv.toDataURL("image/jpeg", 0.92) : cv.toDataURL("image/png");
    w = cv.width;
    h = cv.height;
  }
  return { name: f.name || "貼り付け画像", dataUrl: url, w, h, nw };
}

// ===== PowerPoint への出力 =====

async function findBlankLayout(context                           )                         {
  try {
    const layouts = context.presentation.slideMasters.getItemAt(0).layouts;
    layouts.load("items/id,items/name");
    await context.sync();
    const hit = layouts.items.find((l) => /白紙|blank/i.test(l.name));
    return hit ? hit.id : null;
  } catch (e) { return null; }
}

function styleText(shape                  , size        , bold         , font        , name        , pad     ) {
  shape.name = name;
  const tf = shape.textFrame;
  tf.wordWrap = true;
  // 内部の余白: 左・上・下は設定値、右は 0
  tf.leftMargin = pad.l;
  tf.rightMargin = 0;
  tf.topMargin = pad.t;
  tf.bottomMargin = pad.b;
  tf.verticalAlignment = "Top"       ;
  tf.autoSizeSetting = "AutoSizeNone"       ;
  tf.textRange.font.size = size;
  tf.textRange.font.bold = bold;
  if (font) tf.textRange.font.name = font;
}

// 記法を外した文字でテキストボックスを作り、強調と行頭記号を付ける
                                                         
function addMarkedText(slide                  , text        , r      , size        , bold         , font        , name        , pad     )         {
  const { plain, runs, paras } = parseMarkup(text);
  const shape = slide.shapes.addTextBox(plain, { left: r.x, top: r.y, width: r.w, height: r.h });
  styleText(shape, size, bold, font, name, pad);
  const tr = shape.textFrame.textRange;
  for (const run of runs) {
    const f = tr.getSubstring(run.start, run.length).font;
    if (run.size) f.size = run.size;
    if (!run.level) continue;
    const e = emphasis(run.level);
    if (e.bold) f.bold = true;
    if (e.italic) f.italic = true;
    if (e.underline) (f       ).underline = "Single";
    if (e.color) f.color = e.color;
  }
  // 行頭記号の表示 (PowerPointApi 1.4)
  for (const p of paras) {
    if (p.kind !== "none" && p.length > 0) tr.getSubstring(p.start, p.length).paragraphFormat.bulletFormat.visible = true;
  }
  return { shape, paras };
}

// 段落番号と字下げ (PowerPointApi 1.10)。失敗しても行頭記号までは残す
async function applyListDetails(context                           , placed          )                   {
  const targets = placed.filter((pl) => pl.paras.some((p) => p.length > 0 && (p.kind === "number" || p.level > 0)));
  if (!targets.length) return true;
  if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.10")) return false;
  try {
    for (const pl of targets) {
      const tr = pl.shape.textFrame.textRange;
      for (const p of pl.paras) {
        if (p.length === 0) continue;
        const pf = tr.getSubstring(p.start, p.length).paragraphFormat;
        if (p.kind === "number") (pf.bulletFormat       ).type = "Numbered";
        if (p.level > 0) (pf       ).indentLevel = p.level + 1;   // 1 = 最上位の段
      }
    }
    await context.sync();
    return true;
  } catch (e) {
    console.warn(e);
    return false;
  }
}

function insertImage(img     , r      )                {
  const b64 = img.dataUrl.substring(img.dataUrl.indexOf(",") + 1);
  return new Promise((res, rej) => {
    Office.context.document.setSelectedDataAsync(
      b64,
      { coercionType: Office.CoercionType.Image, imageLeft: r.x, imageTop: r.y, imageWidth: r.w, imageHeight: r.h }       ,
      (ar) => (ar.status === Office.AsyncResultStatus.Succeeded ? res() : rej(new Error(ar.error.message)))
    );
  });
}

// onlyCurrent: true = 表示中のページだけ, false = 全ページ (空のページは飛ばす)
async function generate(onlyCurrent         ) {
  const targets = (onlyCurrent ? [pages[cur]] : pages).filter((p) => !isEmpty(p));
  if (!targets.length) { setStatus("入力がありません", true); return; }
  if (!inPowerPoint) { setStatus("PowerPoint の中でのみ生成できます", true); return; }
  const { font } = cfg();
  $("generate").disabled = $("gen-all").disabled = true;
  let listOk = true;
  try {
    await PowerPoint.run(async (context) => {
      const layoutId = await findBlankLayout(context);
      for (let n = 0; n < targets.length; n++) {
        const p = targets[n];
        setStatus(`生成中 ${n + 1} / ${targets.length}`);
        const c = candidates(p)[p.choice] || candidates(p)[0];
        const { titleSize, bodySize } = sizesOf(p);

        context.presentation.slides.add(layoutId ? { layoutId } : undefined);
        await context.sync();
        const slides = context.presentation.slides;
        slides.load("items/id");
        await context.sync();
        const slide = slides.items[slides.items.length - 1];

        const placed           = [];
        if (c.title) placed.push(addMarkedText(slide, p.title, c.title, titleSize, true, font, "Parcel Title", TPAD));
        c.bodies.forEach((b) => placed.push(addMarkedText(slide, b.text, b.rect, bodySize, false, font, "Parcel Body", BPAD)));
        await context.sync();
        if (!(await applyListDetails(context, placed))) listOk = false;

        for (let i = 0; i < c.images.length; i++) {
          // 毎回スライドを選択し直し、直前の画像が選択されたままにならないようにする
          (context.presentation       ).setSelectedSlides([slide.id]);
          await context.sync();
          await insertImage(p.images[i], c.images[i]);
        }
      }
    });
    setStatus(`✓ ${targets.length} 枚` +
      (listOk ? "" : "（段落番号・字下げは未対応）"));
  } finally {
    $("generate").disabled = $("gen-all").disabled = false;
  }
}

// ===== PowerPoint から届く画像 (COM アドイン版のみ) =====
// スライド上の写真・図形・グループを右クリック →「Parcel のページに追加」で、表示中のページの画像に加える。
// office-bridge.js が受け取ったものを __parcelInbox にためて parcelOnEvent を呼ぶ。
// w / h: スライド上の大きさ (pt)。縮尺固定では、この大きさの比を保つ
async function receiveImages(list                                                          ) {
  const p = pages[cur];
  for (const it of list) {
    const bin = atob(it.data), a = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) a[i] = bin.charCodeAt(i);
    const img = await loadImage(new File([a], it.name || "スライドの画像", { type: "image/png" }));
    if (it.w > 0) img.nw = (it.w * 4) / 3;
    p.images.push(img);
  }
  p.choice = 0;
  renderPages();
  setStatus(`✓ 画像 ${list.length}`);
}
const w = window       ;
w.parcelOnEvent = (m     ) => { if (m && m.event === "addImages") receiveImages(m.images || []).catch(showError); };
if (Array.isArray(w.__parcelInbox)) while (w.__parcelInbox.length) w.parcelOnEvent(w.__parcelInbox.shift());

// ===== リボンの表示 (COM アドイン版のみ) =====
// チェックを外したタブ・［ホーム］のグループを PowerPoint のリボンから隠す。設定はアドイン側に保存される
                                                                                    
const host = w.parcelHost;
async function renderRibbon() {
  const list           = await host.call({ op: "uiList" });
  const sec = (kind        , head        ) => {
    const items = list.filter((i) => i.kind === kind);
    return items.length ? `<div class="rb-head">${head}</div><div class="rb-grid">` +
      items.map((i) => `<label class="rb"><input type="checkbox" data-id="${i.id}"${i.hidden ? "" : " checked"}>${escapeHtml(i.label)}</label>`).join("") + "</div>" : "";
  };
  $("ribbon-list").innerHTML = sec("tab", "タブ") + sec("group", "ホーム");
}
if (host) {
  $("ribbon-panel").hidden = false;
  renderRibbon().catch(showError);
  $("ribbon-list").onchange = () => {
    const ids = Array.from($("ribbon-list").querySelectorAll("input:not(:checked)")).map((e     ) => e.getAttribute("data-id"));
    host.call({ op: "uiSetHidden", ids }).catch(showError);
  };
  $("ribbon-all").onclick = () => host.call({ op: "uiSetHidden", ids: [] }).then(renderRibbon).catch(showError);
}
addPage();
});
