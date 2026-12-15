/* Boot: build scenes, drive the pipeline bar from scroll position. */
(function () {
  'use strict';
  const OB = window.OB, q = (s, r) => (r || document).querySelector(s);
  ['s1', 's2', 's3', 's4', 's4b', 's5', 's6', 's7', 's8', 's9', 's10', 's11'].forEach((id) => {
    const host = q('#v' + id.slice(1));
    try { OB.scenes[id](host); } catch (e) { console.error('scene ' + id, e); }
  });
  const links = [...document.querySelectorAll('.bar a')];
  const scenes = [...document.querySelectorAll('section[id]')];
  function onScroll() {
    let cur = scenes[0];
    for (const sc of scenes) if (sc.getBoundingClientRect().top < window.innerHeight * 0.45) cur = sc;
    const st = cur.dataset.st, idx = links.findIndex((a) => a.dataset.st === st);
    const beyond = !st;
    links.forEach((a, i) => { a.classList.toggle('on', !beyond && i === idx); a.classList.toggle('past', beyond || i < idx); });
  }
  window.addEventListener('scroll', onScroll, { passive: true }); onScroll();
})();
