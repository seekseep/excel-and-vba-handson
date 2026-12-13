// `::::vbedemo`（libs/vbedemo.mjs）の動き。
//   - 「次へ ▶」「◀ 前へ」「↺ 最初から」と手順の案内の番号で、その手順のあとの画面にする
//   - 次に押すところ（data-act）を光らせ、押すと 1 手進む（F5 でも実行の手順に進む）
//   - 画面の出し分けは、各要素の data-vfrom（その手順から出す）／ data-vuntil（その手順の前まで出す）
// 本文より先に <head> で読まれるので、クリックは document で受ける。
(function () {
  function planOf(demo) {
    if (!demo._vplan) demo._vplan = JSON.parse(demo.dataset.vplan);
    return demo._vplan;
  }

  function go(demo, k) {
    var plan = planOf(demo);
    var n = plan.length;
    k = Math.max(0, Math.min(n, k));
    demo.dataset.vstep = String(k);
    demo.querySelectorAll('[data-vfrom], [data-vuntil]').forEach(function (e) {
      var from = e.dataset.vfrom ? Number(e.dataset.vfrom) : 0;
      var until = e.dataset.vuntil !== undefined ? Number(e.dataset.vuntil) : Infinity;
      e.hidden = !(k >= from && k < until);
    });
    // 「挿入」のメニューは、標準モジュールを作る手順の直前だけ開いて見せる。
    demo.querySelectorAll('[data-vstep-only]').forEach(function (e) {
      e.hidden = Number(e.dataset.vstepOnly) !== k;
    });
    demo.querySelectorAll('.is-guide').forEach(function (e) {
      e.classList.remove('is-guide');
    });
    var next = plan[k];
    if (next) {
      var target = demo.querySelector('[data-act="' + next + '"]');
      if (target) target.classList.add('is-guide');
    }
    demo.querySelectorAll('.vdemo__steps li').forEach(function (li) {
      var j = Number(li.dataset.vstep);
      li.classList.toggle('is-done', j <= k);
      li.classList.toggle('is-current', j === k + 1);
    });
    demo.querySelectorAll('.vdemo__say').forEach(function (d) {
      d.hidden = Number(d.dataset.vstep) !== k;
    });
    demo.querySelector('.vdemo__prev').disabled = k === 0;
    demo.querySelector('.vdemo__next').disabled = k === n;
  }

  document.addEventListener('click', function (e) {
    var target = e.target;
    if (!(target instanceof Element)) return;
    var demo = target.closest('.vdemo');
    if (!demo) return;
    var k = Number(demo.dataset.vstep || 0);
    if (target.closest('.vdemo__next')) go(demo, k + 1);
    else if (target.closest('.vdemo__prev')) go(demo, k - 1);
    else if (target.closest('.vdemo__reset')) go(demo, 0);
    else if (target.closest('.vdemo__steps li')) go(demo, Number(target.closest('.vdemo__steps li').dataset.vstep));
    else if (target.closest('.vdemo__dialog-ok')) target.closest('.vdemo__dialog').hidden = true;
    // 光っているところ（次の手順）を押したときだけ進む。
    else if (target.closest('[data-act].is-guide')) go(demo, k + 1);
  });

  document.addEventListener('keydown', function (e) {
    var target = e.target;
    if (!(target instanceof Element) || e.key !== 'F5') return;
    var demo = target.closest('.vdemo');
    if (!demo) return;
    var k = Number(demo.dataset.vstep || 0);
    if (planOf(demo)[k] !== 'run') return;
    e.preventDefault();
    go(demo, k + 1);
  });

  function init() {
    document.querySelectorAll('.vdemo').forEach(function (demo) {
      go(demo, Number(demo.dataset.vstep || 0));
    });
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
  document.addEventListener('astro:page-load', init);
})();
