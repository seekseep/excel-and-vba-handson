/**
 * 「前の節と比べて何が変わったか」を本文に出すセンチネル。sentinels.mjs から呼ばれる。
 *
 *   ::diff{file="api/src/main.ts"}
 *     … 先頭に「`api/src/main.ts` を変更する」の見出し（前の節に無ければ「作成する」、
 *       この節で消していれば「削除する」）を付け、直前の見出しより 1 つ深くする。
 *       続けて、前の節（libs/lectures.mjs の previousProjectLecture）の同じファイルと比べた差分を、
 *       `:::code{filepath=... offset=... newOffset=...}` ＋ 差分のコードブロックに展開する。
 *       前の節に無いファイルは全行が `+`、この節で消したファイルは全行が `-` になる。
 *       変更箇所が離れていれば、塊（hunk）ごとにブロックを分ける。
 *   ::diff[説明]{file="..."}            … 最初のブロックの上に「どこに書くか」の説明を出す。
 *   ::diff{file="..." from="<sec>/<lec>"}  … 比べる相手の節を指定する（既定は直前の節）。
 *   ::diff{file="..." fromFile="..."}   … 前の節でのファイル名が違うとき（移動・改名）。
 *   ::diff{file="..." base="generated"} … この節の generated/<file>（本文のコマンド（nest g・npm install など）が
 *       作った・書き換えた直後のファイル）と比べる。コマンドのあとに手で書く分だけが差分になる。
 *   ::diff{file="..." by="command"}    … 本文のコマンドが作った・書き換えた結果を見せるだけの差分。
 *       見出しを「`...` が作られる／が変わる／が消える」にして、手で書く手順と見分けられるようにする。
 *   ::diff{file="..." context="5"}      … 変更の前後に何行出すか（既定 3）。
 *   ::diff{file="stages/b/vba/X.bas" from="." fromFile="stages/a/vba/X.bas"} … 同じ節の途中の段階どうしを比べる。
 *   ::diff{file="..." title="Module1"}  … ヘッダに出す名前（既定は file）。学習者が書く場所の名前にする。
 *   ::diff{file="..." ignoreSpace="true"} … 字下げだけが変わった行は差分にしない（くり返しで囲んだときなど）。
 *   ::diff{file="..." heading="none"}   … 「…を変更する」の見出しを付けない。
 *
 *   ::tree
 *     … この節を終えたときのプロジェクトのディレクトリツリー。前の節と比べて
 *       追加したファイルを緑（ins）、変更したファイルを強調（mark）で示し、行末に印を付ける。
 *       消したファイルは末尾にまとめて出す。
 *   ::tree{from="<sec>/<lec>"}          … 比べる相手の節を指定する。
 *   ::tree[見出し]                      … エディタのヘッダの文言（既定は `<sec>-<lec>`）。この教材では、本文から
 *       「この節の完成コード」の名前で指しているので、その名前を付ける。
 *   この教材ではコードの ZIP を配らない代わりに、ヘッダに節を終えた状態のブック（Excel）と
 *   スプレッドシート（「コピーを作成」）のボタンを付ける（bookUrl / sheetUrl。sentinels.mjs が渡す。
 *   本文と図が「完成コードの欄のボタン」として指している）。
 *
 * 本文にコードを二重に書かないための仕掛け。サンプルを直せば本文の差分も自動で追従する。
 */

import { readFile } from 'node:fs/promises';
import path from 'node:path';

import { structuredPatch } from 'diff';

import { lsProjectFiles } from './git.mjs';
import { previousProjectLecture } from './lectures.mjs';
import { isTreeHidden, zipRootFor } from './naming.mjs';
import { ROOT } from './paths.mjs';
import { bookSheetNames, escapeHtml } from './sheets.mjs';
import { highlightVba } from './vbedemo.mjs';

const LANG_BY_EXT = new Map([
  ['.ts', 'ts'],
  ['.tsx', 'tsx'],
  ['.js', 'js'],
  ['.mjs', 'js'],
  ['.cjs', 'js'],
  ['.json', 'json'],
  ['.yaml', 'yaml'],
  ['.yml', 'yaml'],
  ['.md', 'md'],
  ['.css', 'css'],
  ['.html', 'html'],
  ['.sh', 'sh'],
  // Office マクロ系（example/vba/*.bas・example/gas/*.gs）。sentinels.mjs の CODE_EXT と同じ
  ['.bas', 'vb'],
  ['.gs', 'js'],
]);

const LANG_BY_NAME = new Map([
  ['Containerfile', 'dockerfile'],
  ['Dockerfile', 'dockerfile'],
  ['.containerignore', 'text'],
  ['.dockerignore', 'text'],
  ['.gitignore', 'text'],
]);

function langOf(file) {
  const base = path.posix.basename(file);
  if (LANG_BY_NAME.has(base)) return LANG_BY_NAME.get(base);
  if (base.startsWith('.env')) return 'ini';
  return LANG_BY_EXT.get(path.posix.extname(base).toLowerCase()) ?? 'text';
}

async function readOrNull(abs) {
  try {
    return await readFile(abs, 'utf8');
  } catch (e) {
    if (e.code === 'ENOENT') return null;
    throw e;
  }
}

/** 中身に ``` を含むときは、それより長いフェンスで囲む。 */
function fenceFor(lines) {
  let longest = 2;
  for (const line of lines) {
    const m = line.match(/`{3,}/g);
    if (m) for (const run of m) longest = Math.max(longest, run.length);
  }
  return '`'.repeat(longest + 1);
}

/** `<sec>/<lec>` か `sections/<sec>/<lec>` を `sections/<sec>/<lec>` にそろえる。 */
function normalizeLectureRef(ref) {
  const s = String(ref).trim().replace(/^\/+|\/+$/g, '');
  return s.startsWith('sections/') ? s : `sections/${s}`;
}

function baseLectureOf(lectureRel, from) {
  if (from === 'none') return null;
  if (from === '.') return lectureRel;
  return from ? normalizeLectureRef(from) : previousProjectLecture(lectureRel);
}

/** ::diff を展開した Markdown を返す。展開できなければ null（呼び出し側が警告する）。 */
export async function buildDiffBlock({ lectureRel, attrs, label, where, headingLevel = 3 }) {
  const file = String(attrs.file ?? '').trim();
  if (!file || file.split('/').some((seg) => seg === '..')) {
    console.warn(`[sentinels] ::diff needs file="<path>" in ${where} (skipped)`);
    return null;
  }
  const baseRel = baseLectureOf(lectureRel, attrs.from);
  const current = await readOrNull(path.join(ROOT, ...lectureRel.split('/'), ...file.split('/')));
  const previous =
    attrs.base === 'generated'
      ? await readOrNull(path.join(ROOT, ...lectureRel.split('/'), 'generated', ...file.split('/')))
      : baseRel
        ? await readOrNull(path.join(ROOT, ...baseRel.split('/'), ...String(attrs.fromFile ?? file).split('/')))
        : null;
  if (current === null && previous === null) {
    console.warn(`[sentinels] ::diff file not found: ${file} in ${where} (skipped)`);
    return null;
  }
  if (current === previous) {
    console.warn(`[sentinels] ::diff no changes in ${file} (${where}, skipped)`);
    return null;
  }

  const context = /^\d+$/.test(String(attrs.context ?? '')) ? Number(attrs.context) : 3;
  const patch = structuredPatch(file, file, previous ?? '', current ?? '', '', '', { context, ignoreWhitespace: attrs.ignoreSpace === 'true' });
  const lang = langOf(file);
  // 書く場所の名前（filepath の代わりにヘッダへ出す。Module1・コード.gs など）。
  const title = String(attrs.title ?? file).replace(/"/g, '');
  const blocks = [];
  // 字下げを無視して比べたときは、diff が行の前後の空白を落とすので、元のファイルの行に戻す
  // （残る行・足す行は新しいファイル、消す行は古いファイルから取る）。
  const oldLines = (previous ?? '').split('\n');
  const newLines = (current ?? '').split('\n');
  const restore = (hunk, lines) => {
    if (attrs.ignoreSpace !== 'true') return lines;
    let o = hunk.oldStart - 1;
    let n = hunk.newStart - 1;
    return lines.map((l) => {
      if (l[0] === '-') return '-' + oldLines[o++];
      if (l[0] === '+') return '+' + newLines[n++];
      o++;
      return ' ' + newLines[n++];
    });
  };
  patch.hunks.forEach((hunk, i) => {
    const lines = restore(hunk, hunk.lines.filter((l) => !l.startsWith('\\')));
    const fence = fenceFor(lines);
    const note = i === 0 && label ? `[${label}]` : '';
    // 追加だけの塊は oldStart が 0 になる。行番号は 1 から数えるのでそろえる。
    const offset = Math.max(1, hunk.oldStart);
    const newOffset = Math.max(1, hunk.newStart);
    blocks.push(
      [
        `:::code${note}{filepath="${title}" offset=${offset} newOffset=${newOffset}}`,
        fence + lang,
        ...lines,
        fence,
        ':::',
      ].join('\n'),
    );
  });
  const byCommand = attrs.by === 'command';
  const action =
    previous === null
      ? byCommand ? 'が作られる' : 'を作成する'
      : current === null
        ? byCommand ? 'が消える' : 'を削除する'
        : byCommand ? 'が変わる' : 'を変更する';
  if (attrs.heading === 'none') return blocks.join('\n\n');
  const heading = `${'#'.repeat(headingLevel)} \`${file}\` ${action}`;
  return [heading, ...blocks].join('\n\n');
}

/** レクチャー相対のプロジェクトファイル一覧（ツリーに出すものだけ）。 */
async function projectFiles(lectureRel) {
  const files = await lsProjectFiles(ROOT, lectureRel);
  return files.map((f) => path.posix.relative(lectureRel, f)).filter((rel) => !isTreeHidden(rel));
}

/** パスの一覧から木構造を作る。 */
function toTree(files) {
  const root = new Map();
  for (const rel of files) {
    let node = root;
    for (const seg of rel.split('/')) {
      if (!node.has(seg)) node.set(seg, new Map());
      node = node.get(seg);
    }
  }
  return root;
}

/** ディレクトリを先に、それぞれ名前順で並べる（エディタのエクスプローラーと同じ）。 */
function sortedEntries(node) {
  return [...node.entries()].sort(([a, an], [b, bn]) => {
    const ad = an.size > 0;
    const bd = bn.size > 0;
    if (ad !== bd) return ad ? -1 : 1;
    return a.localeCompare(b);
  });
}

/** 連続する行番号を `{1-3,7}` の形にまとめる（Expressive Code の ins 用）。 */
function ranges(lines) {
  const parts = [];
  for (let i = 0; i < lines.length; i++) {
    let j = i;
    while (j + 1 < lines.length && lines[j + 1] === lines[j] + 1) j++;
    parts.push(i === j ? `${lines[i]}` : `${lines[i]}-${lines[j]}`);
    i = j;
  }
  return `{${parts.join(',')}}`;
}

/** 前の内容から、今の内容で足した行（1 始まり）を返す。 */
function addedLines(before, after) {
  const patch = structuredPatch('a', 'b', before, after, '', '', { context: 0 });
  const out = [];
  for (const hunk of patch.hunks) {
    let line = hunk.newStart;
    for (const l of hunk.lines) {
      if (l.startsWith('+')) out.push(line++);
      else if (!l.startsWith('-')) line++;
    }
  }
  return out;
}

// コードの中に ``` があってもフェンスが閉じないよう、中身より長いフェンスを使う
function fenceForText(text) {
  const longest = Math.max(2, ...[...text.matchAll(/`+/g)].map((m) => m[0].length));
  return '`'.repeat(longest + 1);
}

// 中身をエディタに出さないファイル（長すぎる・文字ではない）
const PLACEHOLDER_NAMES = new Set(['package-lock.json', 'pnpm-lock.yaml']);
const BINARY_EXT = new Set(['.ico', '.png', '.jpg', '.jpeg', '.gif', '.webp', '.zip', '.woff', '.woff2']);

function displayText(rel, buf) {
  const base = path.posix.basename(rel);
  if (PLACEHOLDER_NAMES.has(base)) return { text: '（npm install が書き出すファイルです。長いので、ここでは中身を省いています。ZIP には入っています）', lang: 'text' };
  if (BINARY_EXT.has(path.posix.extname(rel).toLowerCase()) || buf.includes(0)) {
    return { text: '（画像などの、文字ではないファイルです。ZIP には入っています）', lang: 'text' };
  }
  return { text: buf.toString('utf8').replace(/\n+$/, ''), lang: langOf(rel) };
}

/**
 * ::tree を展開した Markdown を返す。
 * この節を終えたときのプロジェクトを、エディタ（`::::editor{tree="true"}`、remark-editor.mjs）で見せる。
 * 左のツリーでファイルを選ぶと、右に中身が出る。前の節と比べて足したファイルには「作成」、
 * 変えたファイルには「変更」の印が付き、変えたファイルでは足した行に色が付く。
 */
const VBA_FILE_RE = /^(?:example\/)?vba\/[^/]+\.bas$/;

/**
 * Office マクロ系で、VBA のモジュールを VBE の見た目で見せる HTML（Excel を選んでいるときだけ出す）。
 * 左はプロジェクト（VBAProject / Microsoft Excel オブジェクト / 標準モジュール）、右はコード ウィンドウ。
 * モジュールの行は `.editor__file`、コード ウィンドウは `.editor__pane` なので、切り替えと全画面は editor-client.js がそのまま行う。
 */
function vbeTreeHtml({ title, modules, open, bookName, sheetNames, bookHref }) {
  const name = escapeHtml(bookName || 'Book1.xlsm');
  const sheets = (sheetNames.length ? sheetNames : ['Sheet1'])
    .map((n, i) => `<li class="vdemo__node vdemo__node--sheet">Sheet${i + 1} (${escapeHtml(n)})</li>`)
    .join('');
  const badge = (st) => (st ? `<span class="file-badge file-badge--${st}">${st === 'added' ? '作成' : '変更'}</span>` : '');
  const nodes = modules
    .map(
      (m) =>
        `<li><button type="button" class="editor__file vtree__module vdemo__node vdemo__node--module${m.rel === open ? ' is-active' : ''}" data-file="${escapeHtml(m.rel)}" title="${escapeHtml(m.rel)}">` +
        `<span class="vtree__name">${escapeHtml(m.name)}</span>${badge(m.status)}</button></li>`,
    )
    .join('');
  const tree =
    `<ul class="vdemo__tree"><li class="vdemo__node vdemo__node--project">VBAProject (${name})` +
    `<ul><li class="vdemo__node vdemo__node--folder">Microsoft Excel オブジェクト<ul>${sheets}<li class="vdemo__node vdemo__node--sheet">ThisWorkbook</li></ul></li>` +
    `<li class="vdemo__node vdemo__node--folder">標準モジュール<ul>${nodes}</ul></li></ul></li></ul>`;
  const panes = modules
    .map((m) => {
      const added = new Set(m.marks);
      const lines = m.text
        .split('\n')
        .map(
          (l, i) =>
            `<div class="ddemo__line${added.has(i + 1) ? ' is-added' : ''}"><span class="ddemo__gutter" aria-hidden="true"></span><span class="ddemo__text">${highlightVba(l) || ' '}</span></div>`,
        )
        .join('');
      return (
        `<div class="editor__pane ddemo__vbe-window vdemo__window vtree__window${m.rel === open ? ' is-active' : ''}" data-file="${escapeHtml(m.rel)}">` +
        `<div class="ddemo__vbe-wintitle">${name} - ${escapeHtml(m.name)} (コード)</div>` +
        `<div class="ddemo__vbe-procs" aria-hidden="true"><span>(General)</span><span>(Declarations)</span></div>` +
        `<div class="ddemo__code vdemo__code" role="region" aria-label="${escapeHtml(m.name)} のコード">${lines}</div></div>`
      );
    })
    .join('');
  const menus = ['ファイル', '編集', '表示', '挿入', '書式', 'デバッグ', '実行', 'ツール', 'アドイン', 'ウィンドウ', 'ヘルプ'].map((t) => `<span>${t}</span>`).join('');
  const download = bookHref
    ? `<a class="download-button" href="${escapeHtml(bookHref)}" download><span class="download-button__icon" aria-hidden="true"></span><span class="download-button__label">完成ブックをダウンロード</span></a>`
    : '';
  const fullscreen =
    `<button type="button" class="editor__fullscreen" aria-pressed="false" title="全画面で開く">` +
    `<span class="editor__fullscreen-icon" aria-hidden="true"></span><span class="editor__fullscreen-label">全画面</span></button>`;
  return (
    `<section class="editor editor--vbe not-content">` +
    `<div class="editor__header"><span class="editor__title">${escapeHtml(title)}</span><span class="editor__actions">${download}${fullscreen}</span></div>` +
    `<div class="ddemo__app ddemo__vbe vtree__vbe">` +
    `<div class="ddemo__vbe-title">Microsoft Visual Basic for Applications - ${name}</div>` +
    `<div class="ddemo__vbe-menu">${menus}</div>` +
    `<div class="vdemo__body vtree__body">` +
    `<div class="vdemo__project"><div class="ddemo__panel-title">プロジェクト - VBAProject</div>${tree}</div>` +
    `<div class="vdemo__right">${panes}</div>` +
    `</div></div></section>`
  );
}

export async function buildTreeBlock({ lectureRel, sec, lec, attrs, label = '', bookUrl = null, sheetUrl = null, book = null }) {
  const files = await projectFiles(lectureRel);
  if (files.length === 0) return null;
  const baseRel = baseLectureOf(lectureRel, attrs.from);
  const baseFiles = baseRel ? new Set(await projectFiles(baseRel)) : new Set();
  const read = (lecRel, rel) => readFile(path.join(ROOT, ...lecRel.split('/'), ...rel.split('/')));

  // エディタのファイル一覧と同じ並び（フォルダが先、同じフォルダの中は名前順）
  const sortKey = (rel) => rel.split('/').map((seg, i, all) => (i < all.length - 1 ? `0${seg}` : `1${seg}`)).join('/');
  const rels = files.slice().sort((a, b) => sortKey(a).localeCompare(sortKey(b)));

  const blocks = [];
  const status = new Map();
  const modules = [];
  for (const rel of rels) {
    const cur = await read(lectureRel, rel);
    const { text, lang } = displayText(rel, cur);
    const meta = [`data-file="${rel}"`];
    if (!baseFiles.has(rel)) {
      status.set(rel, 'added');
      if (baseRel) meta.push('data-status="added"');
    } else {
      const prev = await read(baseRel, rel);
      if (!cur.equals(prev)) {
        status.set(rel, 'changed');
        meta.push('data-status="changed"');
        // 中身を省いたファイル（ロックファイル・画像）には行の印を付けない
        const omitted = PLACEHOLDER_NAMES.has(path.posix.basename(rel)) || BINARY_EXT.has(path.posix.extname(rel).toLowerCase());
        if (!omitted) {
          const marks = addedLines(prev.toString('utf8'), cur.toString('utf8'));
          // 全部の行が新しいときは印を付けない（全体が緑になって読みにくい）
          if (marks.length && marks.length < text.split('\n').length) meta.push(`ins=${ranges(marks)}`);
        }
      }
    }
    if (VBA_FILE_RE.test(rel)) {
      const st = status.get(rel);
      const marks = st === 'changed' ? addedLines((await read(baseRel, rel)).toString('utf8'), cur.toString('utf8')) : [];
      modules.push({ rel, name: path.posix.basename(rel, '.bas'), text, status: baseRel ? st : undefined, marks: marks.length < text.split('\n').length ? marks : [] });
      continue;
    }
    const fence = fenceForText(text);
    blocks.push(`${fence}${lang} ${meta.join(' ')}`, text, fence);
  }

  // 最初に開くのは、この節で足した（なければ変えた）ファイル。設定ファイル（. で始まる）とロックファイルは後回し
  const order = (rel) => (status.get(rel) === 'added' ? 0 : status.get(rel) === 'changed' ? 1 : 2);
  const minor = (rel) => {
    const base = path.posix.basename(rel);
    return base.startsWith('.') || PLACEHOLDER_NAMES.has(base) || rel.endsWith('.d.ts') ? 1 : 0;
  };
  const pick = (list) => (baseRel ? list.filter((rel) => order(rel) < 2).sort((a, b) => minor(a) - minor(b) || order(a) - order(b))[0] : undefined);
  const otherRels = rels.filter((rel) => !VBA_FILE_RE.test(rel));
  const open = pick(otherRels);

  const title = label || zipRootFor(sec, lec);
  const buttons = `${bookUrl ? ` book="${bookUrl}"` : ''}${sheetUrl ? ` sheet="${sheetUrl}"` : ''}`;
  const editor = blocks.length ? [`::::editor{title="${title}" tree="true"${buttons}${open ? ` open="${open}"` : ''}}`, ...blocks, '::::'] : [];

  const currentSet = new Set(files);
  const removed = [...baseFiles].filter((rel) => !currentSet.has(rel)).sort();
  if (modules.length === 0) {
    if (removed.length > 0) editor.push('', 'この節で削除したファイル: ' + removed.map((rel) => `\`${rel}\``).join('、'));
    return editor.join('\n');
  }

  // VBA のモジュールがあるとき: Excel を選んでいれば VBE の見た目、スプレッドシートなら残りのファイルをエディタで見せる。
  const openModule = modules.find((m) => m.status === 'added')?.rel || modules.find((m) => m.status === 'changed')?.rel || modules[0].rel;
  const sheetNames = book ? await bookSheetNames(path.join(ROOT, ...book.src.split('/'))) : [];
  const vbe = vbeTreeHtml({ title, modules, open: openModule, bookName: book?.name, sheetNames, bookHref: bookUrl });
  const out = [`<div class="platform-only--excel">${vbe}</div>`];
  const removedVba = removed.filter((rel) => VBA_FILE_RE.test(rel)).map((rel) => `<code>${escapeHtml(path.posix.basename(rel, '.bas'))}</code>`);
  if (removedVba.length) out.push('', `<p class="platform-only--excel">この節で削除したモジュール: ${removedVba.join('、')}</p>`);
  if (editor.length) {
    const removedOther = removed.filter((rel) => !VBA_FILE_RE.test(rel));
    out.push('', '<div class="platform-only--sheets">', '', ...editor, '');
    if (removedOther.length) out.push('この節で削除したファイル: ' + removedOther.map((rel) => `\`${rel}\``).join('、'), '');
    out.push('</div>');
  }
  return out.join('\n');
}
