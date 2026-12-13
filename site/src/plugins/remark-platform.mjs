/**
 * `:::::platform` コンテナディレクティブを、Excel（VBA）／ Google スプレッドシート（GAS）の
 * 2 つのパネルに変換する remark プラグイン。
 *
 * この教材は Excel を主に書き、同じ手順をスプレッドシートでも進められるようにしている。
 * 手順やコードが環境で分かれるところだけをこのコンテナで囲む。
 *
 * 使い方（Markdown）:
 *   :::::platform
 *   ::::excel
 *   Excel での手順・VBA のコード
 *   ::::
 *   ::::sheets
 *   スプレッドシートでの手順・GAS のコード
 *   ::::
 *   :::::
 *
 * どちらを表示するかは、ナビゲーションバーの選択欄（src/components/ThemeSelect.astro）で決める。
 * ブロックごとの切り替えは無い。表示の出し分けは site/src/styles/platform.css。
 * 片方だけでもよい（Excel にしか無い操作は ::::excel だけ）。そのときは、どちらを選んでいても出す。
 * 選んでいないときに隠したいなら、もう一方を空で置く（::::sheets の直後に ::::）。
 *
 * 文の中の短い書き分けは、テキストディレクティブ `:excel[…]` / `:sheets[…]` を使う。
 *   例: `:excel[`CalcAmounts`]:sheets[`calcAmounts`]` を実行します。
 * 選んでいる環境のほうだけが出る（platform.css の platform-only--*）。リストや表の中でも使える。
 *
 * Windows ／ Mac の書き分け（ナビゲーションバーの選択欄で選ぶ。<html data-os>）:
 *   - `**Windows:** …` / `**Mac:** …` で始まる段落とリストの項目は、選んでいる OS のほうだけを出す。
 *     見出しの「Windows:」「Mac:」は出さない。`**Windows:**` だけの段落は、すぐ下のブロック（番号付きの手順など）に効く。
 *   - 文の中は `:win[…]:mac[…]`。
 *   - キーは `:kbd[Ctrl+S]`。Windows はそのまま、Mac は Ctrl → ⌘、Alt → Option に読み替えて出す。
 *     読み替えで合わないキーは `:win[:kbd[…]]:mac[:kbd[…]]` と書き分ける。
 */

const NAME = 'platform';
const OS_LABEL = { 'Windows:': 'windows', 'Mac:': 'mac' };
const MAC_KEY = { Ctrl: '⌘', Alt: 'Option' };

/** `**Windows:**` / `**Mac:**` で始まる段落なら、その OS を返し、見出しを取り除く。 */
function takeOsLabel(paragraph) {
  if (!paragraph || paragraph.type !== 'paragraph') return null;
  const first = paragraph.children[0];
  if (!first || first.type !== 'strong' || first.children.length !== 1 || first.children[0].type !== 'text') return null;
  const os = OS_LABEL[first.children[0].value.trim()];
  if (!os) return null;
  paragraph.children.shift();
  const next = paragraph.children[0];
  if (next && next.type === 'text') next.value = next.value.replace(/^\s+/, '');
  return os;
}

function addClass(node, cls) {
  node.data = node.data || {};
  node.data.hProperties = node.data.hProperties || {};
  const prev = node.data.hProperties.className || [];
  node.data.hProperties.className = [...(Array.isArray(prev) ? prev : [prev]), cls];
}

function kbdNodes(text, os) {
  const keys = text.split('+').map((k) => k.trim()).filter(Boolean);
  const out = [];
  keys.forEach((k, i) => {
    if (i) out.push({ type: 'text', value: ' + ' });
    out.push(el('kbd', [], [{ type: 'text', value: os === 'mac' ? MAC_KEY[k] || k : k }]));
  });
  return out;
}

function textOf(node) {
  if (node.type === 'text' || node.type === 'inlineCode') return node.value;
  return (node.children || []).map(textOf).join('');
}

// Windows ／ Mac の段落・リストの項目に印を付ける（ブロックの並びを見るので、親ごとに回す）。
function markOsBlocks(parent) {
  if (!parent || !Array.isArray(parent.children)) return;
  const kids = parent.children;
  for (let i = 0; i < kids.length; i++) {
    const node = kids[i];
    if (node.type === 'paragraph') {
      const os = takeOsLabel(node);
      if (os && node.children.length === 0 && kids[i + 1]) {
        kids.splice(i, 1);
        addClass(kids[i], `os-only--${os}`);
      } else if (os) addClass(node, `os-only--${os}`);
    } else if (node.type === 'listItem') {
      const os = takeOsLabel(node.children[0]);
      if (os) addClass(node, `os-only--${os}`);
    }
    markOsBlocks(kids[i]);
  }
}
const PANELS = [{ key: 'excel' }, { key: 'sheets' }];

function visit(node, callback) {
  if (!node || !Array.isArray(node.children)) return;
  for (const child of node.children) {
    callback(child);
    visit(child, callback);
  }
}

function el(hName, className, children, extraProps = {}) {
  return {
    type: 'element',
    data: { hName, hProperties: { className, ...extraProps } },
    children: children || [],
  };
}

// `::platform-choice` … 環境を選ぶ大きなボタン（進め方のページの冒頭に置く）。
// ナビゲーションバーの選択欄と同じ働きで、押すと platform-client.js が全ページを切り替える。
const CHOICE = 'platform-choice';
const CHOICES = [
  { key: 'excel', name: 'Excel（VBA）', desc: 'Windows / Mac の Excel で、VBA のマクロを書く' },
  { key: 'sheets', name: 'スプレッドシート（GAS）', desc: 'Google スプレッドシートで、Apps Script を書く' },
];

const OS_CHOICES = [
  { key: 'windows', name: 'Windows' },
  { key: 'mac', name: 'Mac' },
];

function choiceNode(node) {
  const options = CHOICES.map((c) =>
    el('button', ['platform-choice__option', `platform-choice__option--${c.key}`], [
      el('span', ['platform-choice__name'], [{ type: 'text', value: c.name }]),
      el('span', ['platform-choice__desc'], [{ type: 'text', value: c.desc }]),
    ], { type: 'button', 'data-platform': c.key }),
  );
  const osOptions = OS_CHOICES.map((c) =>
    el('button', ['platform-choice__option', 'os-choice__option', `os-choice__option--${c.key}`], [
      el('span', ['platform-choice__name'], [{ type: 'text', value: c.name }]),
    ], { type: 'button', 'data-os': c.key }),
  );
  node.type = 'platformChoice';
  node.data = { hName: 'div', hProperties: { className: ['platform-choice__wrap', 'not-content'] } };
  node.children = [
    el('div', ['platform-choice'], options, { role: 'group', 'aria-label': '教材の環境' }),
    el('p', ['os-choice__label'], [{ type: 'text', value: 'パソコンの種類（キーや操作の書き方が変わります）' }]),
    el('div', ['platform-choice', 'os-choice'], osOptions, { role: 'group', 'aria-label': 'パソコンの種類' }),
  ];
}

export default function remarkPlatform() {
  return (tree) => {
    markOsBlocks(tree);
    visit(tree, (node) => {
      if (node.type === 'textDirective' && (node.name === 'win' || node.name === 'mac')) {
        node.data = { hName: 'span', hProperties: { className: [`os-only--${node.name === 'win' ? 'windows' : 'mac'}`] } };
        return;
      }
      if (node.type === 'textDirective' && node.name === 'kbd') {
        const text = textOf(node);
        const win = kbdNodes(text, 'windows');
        const mac = kbdNodes(text, 'mac');
        const same = win.map(textOf).join('') === mac.map(textOf).join('');
        node.data = { hName: 'span', hProperties: { className: ['kbd'] } };
        node.children = same ? win : [el('span', ['os-only--windows'], win), el('span', ['os-only--mac'], mac)];
        return;
      }
      if (node.type === 'textDirective' && (node.name === 'excel' || node.name === 'sheets')) {
        node.data = { hName: 'span', hProperties: { className: [`platform-only--${node.name}`] } };
        return;
      }
      if (node.type === 'leafDirective' && node.name === CHOICE) {
        choiceNode(node);
        return;
      }
      if (node.type !== 'containerDirective' || node.name !== NAME) return;

      const found = PANELS.map((p) => ({
        ...p,
        node: node.children.find((c) => c.type === 'containerDirective' && c.name === p.key),
      })).filter((p) => p.node);
      if (found.length === 0) return;

      // タブの中のコードには行番号を付ける（ec-line-numbers.mjs が meta の startLineNumber を読む）。
      // `:::code` で offset を指定したものは、remark-code.mjs が先に meta を付けているのでそのまま。
      for (const p of found) {
        visit(p.node, (child) => {
          if (child.type !== 'code') return;
          if (/\bstartLineNumber=/.test(child.meta || '')) return;
          child.meta = `${child.meta || ''} startLineNumber=1`.trim();
        });
      }

      const panels = found.map((p) =>
        el('div', ['platform__panel', `platform__panel--${p.key}`], p.node.children, {
          'data-platform': p.key,
        }),
      );

      node.type = 'platformContainer';
      // 片方しか無いときは、どちらを選んでいても出す（platform.css の platform--only-*）。
      const only = found.length === 1 ? found[0].key : null;
      node.data = { hName: 'div', hProperties: { className: ['platform', ...(only ? [`platform--only-${only}`] : [])] } };
      node.children = panels;
    });
  };
}
