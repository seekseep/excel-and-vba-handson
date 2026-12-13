// `:::::platform`（remark-platform.mjs）の Excel ／ スプレッドシート切り替え。
// 切り替えの操作はナビゲーションバーの選択欄と、進め方のページの大きなボタンだけ。本文のブロックはタブを出さない。
// 選んだ環境は <html data-platform="..."> に持ち、表示の出し分けは platform.css に任せる。
// <head> で読み込まれるので、属性だけは本文の描画前に付けてちらつきを防ぐ。
(function () {
  var KEY = 'handson-platform';
  var DIR = { excel: 'vba/', sheets: 'gas/' };

  function load() {
    try {
      return localStorage.getItem(KEY) === 'sheets' ? 'sheets' : 'excel';
    } catch (e) {
      return 'excel';
    }
  }

  // `::codeview` のパネルも、選んだ環境のファイルを開いた状態にそろえる（もう一方のファイルは platform.css で一覧から隠す）。
  // vba/SalesSummary.bas を開いていたら gas/SalesSummary.gs のように、同じ名前の相方を優先する。
  // `::tree` のパネルはレクチャーからのパス（example/vba/SalesSummary.bas）なので、example/ の下も見る。
  function inPlatformDir(file, platform) {
    return file.indexOf(DIR[platform]) === 0 || file.indexOf('example/' + DIR[platform]) === 0;
  }

  function syncEditors(platform) {
    document.querySelectorAll('.editor').forEach(function (editor) {
      var active = editor.querySelector('.editor__file.is-active');
      if (active && inPlatformDir(active.dataset.file, platform)) return;
      var files = Array.prototype.slice.call(editor.querySelectorAll('.editor__file'));
      var inDir = files.filter(function (btn) {
        return inPlatformDir(btn.dataset.file, platform);
      });
      if (inDir.length === 0) return;
      var base = active ? baseName(active.dataset.file) : '';
      var pair = inDir.filter(function (btn) {
        return baseName(btn.dataset.file) === base;
      })[0];
      (pair || inDir[0]).click();
    });
  }

  function baseName(file) {
    return file.split('/').pop().replace(/\.[^.]+$/, '');
  }

  function apply(platform, save) {
    document.documentElement.dataset.platform = platform;
    if (save) {
      try {
        localStorage.setItem(KEY, platform);
      } catch (e) {
        // 保存できなくてもこのページ内の切り替えは効く。
      }
    }
    syncEditors(platform);
    syncControls(platform);
    // 表計算デモなどが、環境を切り替えたときに状態を戻せるよう知らせる（sheet-client.js）。
    document.dispatchEvent(new CustomEvent('handson:platform', { detail: platform }));
  }

  // ナビゲーションバーの選択欄と、進め方のページの大きなボタン（::platform-choice）の表示をそろえる。
  function syncControls(platform) {
    document.querySelectorAll('handson-platform-select select').forEach(function (select) {
      select.value = platform;
    });
    document.querySelectorAll('.platform-choice__option').forEach(function (btn) {
      btn.setAttribute('aria-pressed', btn.dataset.platform === platform ? 'true' : 'false');
    });
  }

  document.documentElement.dataset.platform = load();

  // 表計算デモのブラウザの枠を、見ている人の OS の Chrome に寄せる（gbrowser.css が <html data-os> を見る）。
  // userAgentData は Chromium 系にしか無いので、Safari / Firefox は navigator.platform で見る。
  // 参加者は Windows が多い想定なので、macOS と分かったときだけ macOS の見た目にする。
  function detectOs() {
    var data = navigator.userAgentData;
    var name = (data && data.platform) || navigator.platform || navigator.userAgent || '';
    return /mac/i.test(name) ? 'mac' : 'windows';
  }

  // Windows ／ Mac は、選び直した値があればそれ、無ければ見ている人の OS（本文の書き分けとデモのキー表記に使う）。
  var OS_KEY = 'handson-os';
  function loadOs() {
    try {
      var saved = localStorage.getItem(OS_KEY);
      if (saved === 'mac' || saved === 'windows') return saved;
    } catch (e) {
      // 読めなければ自動で判定する。
    }
    return detectOs();
  }

  function applyOs(os, save) {
    document.documentElement.dataset.os = os;
    if (save) {
      try {
        localStorage.setItem(OS_KEY, os);
      } catch (e) {
        // 保存できなくてもこのページ内の切り替えは効く。
      }
    }
    document.querySelectorAll('handson-os-select select').forEach(function (select) {
      select.value = os;
    });
    document.querySelectorAll('.os-choice__option').forEach(function (btn) {
      btn.setAttribute('aria-pressed', btn.dataset.os === os ? 'true' : 'false');
    });
    document.dispatchEvent(new CustomEvent('handson:os', { detail: os }));
  }

  document.documentElement.dataset.os = loadOs();

  function setup() {
    // 切り替えはナビゲーションバーの選択欄（src/components/ThemeSelect.astro）と、
    // 進め方のページの大きなボタン（::platform-choice）で行う。
    document.querySelectorAll('.platform-choice__option').forEach(function (btn) {
      btn.addEventListener('click', function () {
        apply(btn.dataset.platform === 'sheets' ? 'sheets' : 'excel', true);
      });
    });
    document.querySelectorAll('handson-platform-select select').forEach(function (select) {
      select.value = load();
      select.addEventListener('change', function () {
        apply(select.value === 'sheets' ? 'sheets' : 'excel', true);
      });
    });
    apply(load(), false);
    document.querySelectorAll('handson-os-select select').forEach(function (select) {
      select.addEventListener('change', function () {
        applyOs(select.value === 'mac' ? 'mac' : 'windows', true);
      });
    });
    document.querySelectorAll('.os-choice__option').forEach(function (btn) {
      btn.addEventListener('click', function () {
        applyOs(btn.dataset.os === 'mac' ? 'mac' : 'windows', true);
      });
    });
    applyOs(loadOs(), false);
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', setup);
  } else {
    setup();
  }
})();
