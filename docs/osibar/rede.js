/* Rede de pesquisadoras e pesquisadores indígenas: busca e filtros sobre data/rede.json.
   O arquivo de dados começa vazio. Só entram perfis criados pela própria pessoa. */
(function () {
  const tool = document.getElementById('redeTool');
  if (!tool) return;
  const $ = (id) => document.getElementById(id);
  const q = $('redeQ'), area = $('redeArea'), region = $('redeRegion'), open = $('redeOpen');
  const results = $('redeResults'), count = $('redeCount'), empty = $('redeEmpty'), none = $('redeNone');
  const OPEN = { talks: ['Palestras', 'Talks'], events: ['Eventos', 'Events'], collab: ['Colaborações', 'Collaborations'] };
  let profiles = [], view = 'list';

  const en = () => document.documentElement.lang === 'en';
  const norm = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
  const pick = (p, k) => (en() && p[k + '_en']) || p[k] || '';
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text) e.textContent = text; return e; };

  function fillSelect(sel, key) {
    const keep = sel.value, first = sel.options[0];
    const seen = new Map();
    profiles.forEach((p) => { if (p[key]) seen.set(p[key], pick(p, key)); });
    sel.textContent = ''; sel.appendChild(first);
    [...seen.entries()].sort((a, b) => a[1].localeCompare(b[1])).forEach(([v, label]) => {
      const o = el('option', '', label); o.value = v; sel.appendChild(o);
    });
    sel.value = seen.has(keep) ? keep : '';
  }

  function matches(p) {
    if (area.value && p.area !== area.value) return false;
    if (region.value && p.region !== region.value) return false;
    if (open.value && !(p.open_to || []).includes(open.value)) return false;
    const terms = norm(q.value).split(/\s+/).filter(Boolean);
    if (!terms.length) return true;
    const hay = norm([p.name, p.people, p.people_en, p.institution_en, p.area, p.area_en, p.discipline, p.discipline_en, p.institution, p.region, p.region_en,
      p.level, p.level_en, p.summary, p.summary_en, (p.languages || []).join(' ')].join(' '));
    return terms.every((t) => hay.includes(t));
  }

  function card(p) {
    const c = el('article', 'rede-card');
    if (p.photo) { const im = el('img', 'rede-photo'); im.src = p.photo; im.alt = ''; im.loading = 'lazy'; im.width = 64; im.height = 64; c.appendChild(im); }
    if (p.group) c.appendChild(el('span', 'rede-badge is-group', 'Grupo Taperebá'));
    if (p.example) c.appendChild(el('span', 'rede-badge', en() ? 'Fictional example' : 'Exemplo fictício'));
    c.appendChild(el('h3', '', pick(p, 'name')));
    const meta = [pick(p, 'discipline') || pick(p, 'area'), pick(p, 'institution'), pick(p, 'level')].filter(Boolean).join(' · ');
    if (meta) c.appendChild(el('p', 'rede-card-meta', meta));
    const place = [pick(p, 'people'), pick(p, 'region')].filter(Boolean).join(' · ');
    if (place) c.appendChild(el('p', 'rede-card-place', place));
    if (pick(p, 'summary')) c.appendChild(el('p', 'rede-card-sum', pick(p, 'summary')));
    const tags = el('p', 'rede-tags');
    (p.open_to || []).forEach((k) => { if (OPEN[k]) tags.appendChild(el('span', '', OPEN[k][en() ? 1 : 0])); });
    (p.languages || []).forEach((l) => tags.appendChild(el('span', 'is-lang', l)));
    if (tags.children.length) c.appendChild(tags);
    if (!p.example) {
      const b = el('button', 'text-link', en() ? 'Send an invitation →' : 'Enviar um convite →');
      b.type = 'button';
      b.addEventListener('click', () => { const d = $('contactDialog'); if (d && d.showModal) d.showModal(); });
      c.appendChild(b);
    }
    return c;
  }

  function render() {
    const list = profiles.filter(matches).sort((a, b) => a.name.localeCompare(b.name));
    results.textContent = '';
    empty.hidden = profiles.length > 0;
    none.hidden = !(profiles.length > 0 && list.length === 0);
    const n = list.length, t = profiles.length, allEx = t > 0 && profiles.every((p) => p.example);
    const ex = $('redeExample'); if (ex) ex.hidden = !profiles.some((p) => p.group);
    count.textContent = t === 0 ? '' : en()
      ? `${n} of ${t} ${allEx ? 'example ' : ''}profile${t === 1 ? '' : 's'}`
      : `${n} de ${t} ${t === 1 ? 'perfil' : 'perfis'}${allEx ? ' de exemplo' : ''}`;
    if (view === 'region') {
      const groups = new Map();
      list.forEach((p) => {
        const k = pick(p, 'region') || (en() ? 'Region not stated' : 'Região não informada');
        if (!groups.has(k)) groups.set(k, []);
        groups.get(k).push(p);
      });
      [...groups.keys()].sort((a, b) => a.localeCompare(b)).forEach((k) => {
        const g = el('section', 'rede-group');
        g.appendChild(el('h3', 'rede-group-title', `${k} · ${groups.get(k).length}`));
        const grid = el('div', 'rede-grid');
        groups.get(k).forEach((p) => grid.appendChild(card(p)));
        g.appendChild(grid); results.appendChild(g);
      });
    } else {
      const grid = el('div', 'rede-grid');
      list.forEach((p) => grid.appendChild(card(p)));
      if (list.length) results.appendChild(grid);
    }
  }

  function refresh() {
    
    fillSelect(area, 'area'); fillSelect(region, 'region');
    render();
  }

  [q, area, region, open].forEach((c) => c.addEventListener('input', render));
  $('redeReset').addEventListener('click', () => { q.value = ''; area.value = ''; region.value = ''; open.value = ''; render(); });
  tool.querySelectorAll('[data-view]').forEach((b) => b.addEventListener('click', () => {
    view = b.dataset.view;
    tool.querySelectorAll('[data-view]').forEach((x) => x.classList.toggle('is-active', x === b));
    render();
  }));
  new MutationObserver(refresh).observe(document.documentElement, { attributes: true, attributeFilter: ['lang'] });

  const src = new URLSearchParams(location.search).get('dados') || 'assets/rede/perfis.json';
  fetch((/^[\w./-]+\.json$/.test(src) ? src : 'assets/rede/perfis.json') + '?v=4', { cache: 'no-cache' })
    .then((r) => (r.ok ? r.json() : { profiles: [] }))
    .catch(() => ({ profiles: [] }))
    .then((d) => { profiles = (d.profiles || []).filter((p) => p && p.name); refresh(); });
})();
