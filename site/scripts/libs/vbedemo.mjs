/**
 * `::::vbedemo` センチネル（sentinels.mjs から呼ばれる）。VBE（Visual Basic Editor）の画面の動きを 1 手ずつ見せる。
 * はじめて VBE を触る節で、「どこを押すと何が出てくるか」を本物に近い見た目で伝えるためのもの。
 *
 *   ::::vbedemo[キャプション]{code="FirstMacro" macro="Hello" book="Book1"}
 *   open:
 *     VBE は Excel とは別のウィンドウで開きます。
 *   insert:
 *     左の「標準モジュール」の下に Module1 ができ、右に白いコードの画面が開きます。
 *   type:
 *   run: こんにちは、VBA！
 *   ::::
 *
 * 手順の行（行頭から書く。書いた順に進む）:
 *   open:          … Excel の「開発」→「Visual Basic」で VBE を開く
 *   insert:        … VBE の「挿入」→「標準モジュール」で Module1 を作る
 *   type:          … Module1 にコードを書く（code ／ macro のコードが入る）
 *   run: <文言>    … ツールバーの ▶（Windows は F5）で実行し、MsgBox の小窓に <文言> を出す（省略すると小窓を出さない）
 *   手順の下に字下げして書いた行は、その手順の説明（`式` はコードの書体になる）。
 *
 * 書かなかった手順は、それより後の手順を書いていれば「もう済んでいる」ものとして描き（run だけ書けば、
 * VBE が開いてコードも書いてある状態から始まる）、後の手順も無ければ「まだ起きない」ものとして描く。
 *
 * 属性:
 *   code  … example/vba/<code>.bas を描く（type を使うとき必須）
 *   macro … その Sub だけを切り出す（省略するとファイル全体）
 *   book  … ブックの名前（既定は Book1）
 *   src / stage … 別レクチャーのコード、stages/<stage>/ のコードを使う（sheets.mjs の codeDirFor）
 *
 * 各要素に data-vfrom（その手順から出す）／ data-vuntil（その手順の前まで出す）を付け、
 * site/src/scripts/vbe-client.js が手順に合わせて出し分ける。装飾は debug.css の VBE と site/src/styles/vbe.css。
 */

import path from 'node:path';
import {
  escapeHtml, extractVba, extractGas, inlineHtml, codeDirFor, readCode, sheetHtml, excelRibbonHtml,
  browserHtml, gasEditorHtml, findGasFile, dialogHtml, gasNameOf,
} from './sheets.mjs';

export const VBEDEMO_OPEN_RE = /^::::(vbedemo|gasdemo)(?:\[([^\]]*)\])?(?:\{([^}]*)\})?\s*$/;
const CLOSE_RE = /^::::\s*$/;
const ACTION_RE = /^(new|dev|open|insert|type|run)\s*:\s*(.*)$/;

const ACTIONS = {
  new: { label: '空白のブック', title: '「ファイル」→「新規」→「空白のブック」で新しいブックを作る' },
  dev: { label: '「開発」タブ', title: 'リボンの「開発」タブを押す' },
  open: { label: 'Visual Basic', title: '「Visual Basic」で VBE を開く（Windows は Alt + F11、Mac は Option + F11 でも開く）' },
  insert: { label: '標準モジュール', title: '「挿入」→「標準モジュール」で Module1 を作る（Mac は画面いちばん上のメニューバーの「挿入」）' },
  type: { label: 'コードを書く', title: 'Module1 のコードの画面に書く' },
  run: { label: '▶ 実行', title: 'ツールバーの ▶ で実行する（Windows は F5 でも同じ）' },
};
const GAS_ACTIONS = {
  open: { label: 'Apps Script', title: 'メニューの「拡張機能」→「Apps Script」で、エディタを新しいタブで開く' },
  type: { label: 'コードを書く', title: '「コード.gs」の function myFunction() { } を消して、コードを書く' },
  run: { label: '▶ 実行', title: '関数を選んで「▶ 実行」。結果（小窓）はスプレッドシートのタブに出る' },
};

const VBA_KEYWORDS = new Set(
  ('Option Explicit Sub End Function Dim As Long Integer String Double Date Boolean Variant Worksheet Range ' +
    'For To Step Next If Then Else ElseIf Each In Set Nothing True False Do Loop While Wend Until With Exit ' +
    'Const Private Public And Or Not Call ByVal ByRef Debug Print Stop')
    .split(' '),
);
const VBA_TOKEN_RE = /("(?:[^"]|"")*")|('.*$)|\b([A-Za-z_]\w*)\b/g;

export function highlightVba(line) {
  let out = '';
  let last = 0;
  for (const m of line.matchAll(VBA_TOKEN_RE)) {
    let cls = null;
    if (m[1]) cls = 'string';
    else if (m[2]) cls = 'comment';
    else cls = VBA_KEYWORDS.has(m[3]) ? 'keyword' : null;
    if (!cls) continue;
    out += escapeHtml(line.slice(last, m.index));
    out += `<span class="ddemo__tok--${cls}">${escapeHtml(m[0])}</span>`;
    last = m.index + m[0].length;
  }
  return out + escapeHtml(line.slice(last));
}

function parseSteps(lines, where) {
  const steps = [];
  for (const raw of lines) {
    if (!raw.trim()) continue;
    if (!/^\s/.test(raw)) {
      const a = raw.trim().match(ACTION_RE);
      if (!a) {
        console.warn(`[vbedemo] cannot read "${raw.trim()}" in ${where}`);
        continue;
      }
      steps.push({ action: a[1], arg: a[2].trim(), notes: [] });
    } else if (steps.length) {
      steps.at(-1).notes.push(raw.trim());
    }
  }
  return steps;
}

/** 手順の番号を引く関数を作る。書かなかった手順は、後の手順が書いてあれば 0（済んでいる）、無ければ 9999（起きない）。 */
function stepIndex(steps, order) {
  const listed = (a) => steps.some((s) => s.action === a);
  return (a) => {
    const i = steps.findIndex((s) => s.action === a);
    if (i !== -1) return i + 1;
    return order.slice(order.indexOf(a) + 1).some(listed) ? 0 : 9999;
  };
}

const show = (from, until) => (from ? ` data-vfrom="${from}"` : '') + (until !== undefined ? ` data-vuntil="${until}"` : '');

/** 手順の案内・説明・操作ボタンと、外側の figure（::::vbedemo と ::::gasdemo で共通）。 */
function frame({ steps, actions, stage, caption, data, sheets = false }) {
  const plan = steps.map((s) => s.action);
  const guide =
    `<ol class="sheetdemo__guide fdemo__steps vdemo__steps" aria-label="手順">` +
    steps.map((s, k) => `<li data-vstep="${k + 1}"><button type="button" class="fdemo__goto" title="${escapeHtml(actions[s.action].title)}">${escapeHtml(actions[s.action].label)}</button></li>`).join('') +
    `</ol>`;
  const explain =
    `<div class="fdemo__explain" aria-live="polite">` +
    `<div class="vdemo__say" data-vstep="0"><p class="fdemo__say-title">「次へ ▶」か、光っているところを押して進めます</p></div>` +
    steps
      .map(
        (s, k) =>
          `<div class="vdemo__say" data-vstep="${k + 1}" hidden><p class="fdemo__say-title">${escapeHtml(actions[s.action].title)}</p>` +
          s.notes.map((n) => `<p class="fdemo__say-note">${inlineHtml(n)}</p>`).join('') +
          `</div>`,
      )
      .join('') +
    `</div>`;
  const bar =
    `<div class="sheetdemo__bar">` +
    `<button type="button" class="fdemo__prev vdemo__prev" disabled>◀ 前へ</button>` +
    `<button type="button" class="fdemo__next vdemo__next">次へ ▶</button>` +
    `<button type="button" class="vdemo__reset">↺ 最初から</button>` +
    `<span class="sheetdemo__note">ブラウザ上での再現です</span>` +
    `<button type="button" class="sheetdemo__fullscreen" aria-pressed="false">⛶ 全画面</button>` +
    `</div>`;
  const cap = caption ? `<figcaption class="sheetdemo__caption">${escapeHtml(caption)}</figcaption>` : '';
  const extra = Object.entries(data).map(([k, v]) => ` data-${k}="${escapeHtml(String(v))}"`).join('');
  return (
    `<figure class="sheetdemo vdemo${sheets ? ' is-sheets' : ''} not-content" data-vsteps="${steps.length}" data-vstep="0" data-vplan="${escapeHtml(JSON.stringify(plan))}"${extra}>` +
    bar +
    guide +
    explain +
    `<div class="vdemo__stage">${stage}</div>` +
    cap +
    `</figure>`
  );
}

export async function buildVbeDemo({ caption, attrs, lines, lectureAbsDir, where }) {
  const steps = parseSteps(lines, where);
  if (!steps.length) return null;
  const at = stepIndex(steps, ['new', 'dev', 'open', 'insert', 'type', 'run']);
  const nw = at('new');
  const dev = at('dev');
  const open = at('open');
  const insert = at('insert');
  const type = at('type');
  const run = at('run');
  const book = escapeHtml(attrs.book || 'Book1');

  let codeLines = [];
  if (attrs.code) {
    const dir = codeDirFor(attrs, lectureAbsDir);
    const src = dir && /^[\w-]+$/.test(attrs.code) ? await readCode(path.join(dir, 'vba', `${attrs.code}.bas`)) : null;
    const body = src && attrs.macro ? extractVba(src, attrs.macro) : src;
    if (body == null) console.warn(`[vbedemo] code not found: ${attrs.code} ${attrs.macro || ''} (${where})`);
    else codeLines = body.replace(/\s+$/, '').split('\n');
  }
  const msg = steps.find((s) => s.action === 'run')?.arg || '';

  // Excel の画面（VBE を開く前）。::::sheetdemo と同じ部品（リボン・数式バー・列と行の見出し・シートの見出し）で描く。
  let excel = '';
  if (open) {
    const ribbon = excelRibbonHtml({ vb: true, macro: false, devGuide: false, backstage: nw > 0, backstageAttrs: nw > 0 ? show(0, nw) : '' });
    const { html, error } = await sheetHtml({ range: 'A1:H10' }, lectureAbsDir, new Map(), { allowBlank: true, ribbon });
    if (error) console.warn(`[vbedemo] ${error} (${where})`);
    excel = `<div class="vdemo__excel"${show(0, open)}>${html || ''}</div>`;
  }

  const menus = ['ファイル', '編集', '表示', '挿入', '書式', 'デバッグ', '実行', 'ツール', 'アドイン', 'ウィンドウ', 'ヘルプ']
    .map((t) =>
      t === '挿入'
        ? `<span class="vdemo__menu-wrap"><button type="button" class="vdemo__menu" data-act="insert">挿入</button>` +
          `<span class="vdemo__dropdown" data-vstep-only="${insert - 1}" aria-hidden="true"><span>ユーザー フォーム</span><span class="is-target">標準モジュール</span><span>クラス モジュール</span><span>ファイル…</span></span></span>`
        : `<span>${t}</span>`,
    )
    .join('');

  const tree =
    `<ul class="vdemo__tree">` +
    `<li class="vdemo__node vdemo__node--project">VBAProject (${book})` +
    `<ul><li class="vdemo__node vdemo__node--folder">Microsoft Excel オブジェクト` +
    `<ul><li class="vdemo__node vdemo__node--sheet">Sheet1 (Sheet1)</li><li class="vdemo__node vdemo__node--sheet">ThisWorkbook</li></ul></li>` +
    `<li class="vdemo__node vdemo__node--folder"${show(insert)}>標準モジュール` +
    `<ul><li class="vdemo__node vdemo__node--module is-selected">Module1</li></ul></li>` +
    `</ul></li></ul>`;

  const line = (attr, html) => `<div class="ddemo__line"${attr}><span class="ddemo__gutter" aria-hidden="true"></span><span class="ddemo__text">${html || ' '}</span></div>`;
  const code =
    `<div class="ddemo__code vdemo__code" data-act="type" tabindex="0" role="region" aria-label="Module1 のコード">` +
    // 「変数の宣言を強制する」がオンなら、新しいモジュールの 1 行目に自動で入る行
    line(show(insert), highlightVba('Option Explicit')) +
    line(show(insert), '') +
    codeLines
      .filter((l, i) => !(i < 2 && /^(Option Explicit)?\s*$/.test(l)))
      .map((l) => line(show(type), highlightVba(l)))
      .join('') +
    `<div class="ddemo__line vdemo__caret"${show(0, type)}><span class="ddemo__gutter" aria-hidden="true"></span><span class="ddemo__text"> </span></div>` +
    `</div>`;

  const msgbox = msg
    ? `<div class="vdemo__dialog"${show(run)}><div class="vdemo__dialog-box" role="dialog" aria-label="Microsoft Excel">` +
      `<div class="vdemo__dialog-title">Microsoft Excel</div><p class="vdemo__dialog-text">${escapeHtml(msg)}</p>` +
      `<div class="vdemo__dialog-actions"><button type="button" class="vdemo__dialog-ok">OK</button></div></div></div>`
    : '';

  const vbe =
    `<div class="ddemo__app ddemo__vbe vdemo__vbe"${show(open)}>` +
    `<div class="ddemo__vbe-title">Microsoft Visual Basic for Applications - ${book}<span${show(insert)}> - [Module1 (コード)]</span></div>` +
    `<div class="ddemo__vbe-menu">${menus}</div>` +
    `<div class="ddemo__vbe-toolbar">` +
    `<button type="button" class="ddemo__tool" data-act="run" title="Sub/ユーザー フォームの実行 (F5)"><span class="ddemo__icon ddemo__icon--run" aria-hidden="true">▶</span>実行</button>` +
    `<span class="ddemo__tool is-disabled" aria-hidden="true"><span class="ddemo__icon">❚❚</span>中断</span>` +
    `<span class="ddemo__tool is-disabled" aria-hidden="true"><span class="ddemo__icon">■</span>リセット</span>` +
    `</div>` +
    `<div class="vdemo__body">` +
    `<div class="vdemo__project"><div class="ddemo__panel-title">プロジェクト - VBAProject</div>${tree}</div>` +
    `<div class="vdemo__right">` +
    `<div class="vdemo__empty"${show(0, insert)}></div>` +
    `<div class="ddemo__vbe-window vdemo__window"${show(insert)}>` +
    `<div class="ddemo__vbe-wintitle">${book} - Module1 (コード)</div>` +
    `<div class="ddemo__vbe-procs" aria-hidden="true"><span>(General)</span><span>${escapeHtml(attrs.macro && codeLines.length ? attrs.macro : '(Declarations)')}</span></div>` +
    code +
    `</div></div></div>` +
    msgbox +
    `</div>`;

  return frame({ steps, actions: ACTIONS, stage: excel + vbe, caption, data: { vdev: dev } });
}

/**
 * `::::gasdemo` … スプレッドシートの「拡張機能」→「Apps Script」から、エディタで書いて実行するまで。
 * ::::sheetdemo と同じ部品（メニューバー・シート・ブラウザの 2 つのタブ・Apps Script エディタ）で描く。
 *   ::::gasdemo[キャプション]{code="FirstMacro" macro="Hello"}
 *   open:
 *   type:
 *   run: こんにちは、Apps Script！
 *   ::::
 */
export async function buildGasDemo({ caption, attrs, lines, lectureAbsDir, where }) {
  const steps = parseSteps(lines, where).filter((s) => {
    if (GAS_ACTIONS[s.action]) return true;
    console.warn(`[gasdemo] "${s.action}:" is not a gasdemo step (${where})`);
    return false;
  });
  if (!steps.length) return null;
  const at = stepIndex(steps, ['open', 'type', 'run']);
  const open = at('open');
  const type = at('type');
  const run = at('run');
  const msg = steps.find((s) => s.action === 'run')?.arg || '';

  let gas = null;
  if (attrs.code || attrs.macro) {
    const fn = gasNameOf(attrs.macro || '');
    const found = await findGasFile(codeDirFor(attrs, lectureAbsDir), fn);
    const body = found ? extractGas(found.src, fn) : null;
    if (body == null) console.warn(`[gasdemo] function ${fn} not found (${where})`);
    else gas = { file: 'コード.gs', src: body.replace(/\s+$/, '') };
  }
  let editor = gasEditorHtml(gas ?? { file: 'コード.gs', src: '' }, [], { excel: [], sheets: [] });
  // 書く前は、新しいプロジェクトに最初から入っている myFunction を出しておく。
  editor = editor.replace(/<div class="gbrowser__code-line"/g, `<div class="gbrowser__code-line"${show(type)}`);
  const first = ['function myFunction() {', '  ', '}']
    .map((l, i) => `<div class="gbrowser__code-line"${show(0, type)}><span class="gbrowser__code-no">${i + 1}</span><span class="gbrowser__code-text">${escapeHtml(l)}</span></div>`)
    .join('');
  editor = editor.replace(/(<div class="gbrowser__code"[^>]*>)/, `$1${first}`);
  editor = editor.replace('class="sheetdemo__gas-run gbrowser__btn"', 'class="sheetdemo__gas-run gbrowser__btn" data-act="run"');

  const { html, error } = await sheetHtml({ range: 'A1:H10' }, lectureAbsDir, new Map(), { allowBlank: true, menubar: true });
  if (error) console.warn(`[gasdemo] ${error} (${where})`);
  const dialog = msg ? dialogHtml({ sheets: msg }).replace('<div class="sheetdemo__dialog" hidden>', `<div class="sheetdemo__dialog"${show(run)}>`) : '';
  const stage = `<div class="sheetdemo__stage">${html || ''}${dialog}</div>`;
  let browser = browserHtml(editor, stage, '無題のスプレッドシート');
  // エディタのタブは、開くまでは無い。
  browser = browser.replace(/(<button type="button" class="gbrowser__tab[^"]*" data-pane="editor")/, `$1${show(open)}`);
  return frame({ steps, actions: GAS_ACTIONS, stage: `<div class="vdemo__gas">${browser}</div>`, caption, data: { vopen: open, vrun: run }, sheets: true });
}

/** 本文中の `::::vbedemo` 〜 `::::` を展開する。 */
export async function expandVbeSentinels(body, { lectureAbsDir, where, parseAttrs }) {
  if (!/^::::(vbedemo|gasdemo)\b/m.test(body)) return body;
  const lines = body.split('\n');
  const out = [];
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(VBEDEMO_OPEN_RE);
    if (!m) {
      out.push(lines[i]);
      continue;
    }
    const inner = [];
    let j = i + 1;
    while (j < lines.length && !CLOSE_RE.test(lines[j])) inner.push(lines[j++]);
    i = j;
    const build = m[1] === 'gasdemo' ? buildGasDemo : buildVbeDemo;
    const block = await build({ caption: m[2]?.trim(), attrs: parseAttrs(m[3]), lines: inner, lectureAbsDir, where });
    if (block) out.push(block);
  }
  return out.join('\n');
}
