/* MEDIVIS 영업 현황 - 3D 지구본
   데이터: 공유 엑셀의 표 tblPO(받을 돈 잔액 포함) / tblFunnel (머리글 + 값, 날짜는 엑셀 일련번호).
   sample 모드는 data/sample.js, graph 모드는 Microsoft Graph로 같은 표를 읽는다. */
(() => {
'use strict';
const CFG = window.APP_CONFIG || { mode: 'sample' };
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const REDUCED = matchMedia('(prefers-reduced-motion: reduce)').matches;

/* ---------- 숫자·날짜 ---------- */
const usd = v => '$' + Math.round(v || 0).toLocaleString('en-US');
const usdShort = v => v >= 1e6 ? '$' + (v / 1e6).toFixed(v >= 1e7 ? 0 : 1) + 'M' : v >= 1e3 ? '$' + Math.round(v / 1e3) + 'K' : usd(v);
const serialToDate = n => (typeof n === 'number' && n > 0) ? new Date(Date.UTC(1899, 11, 30) + n * 864e5) : null;
const ymd = d => d ? d.toISOString().slice(0, 10) : '';
const num = v => (typeof v === 'number' ? v : parseFloat(v)) || 0;

/* ---------- 나라·권역 ---------- */
const COUNTRY = new Map((window.COUNTRIES || []).map(([n, r, lon, lat]) => [n, { name: n, region: r, lon, lat }]));
const REGIONS = ['중남미', '북미', '유럽', 'CIS', '중동', '아프리카', '아시아', '오세아니아'];
const REGION_VIEW = { '중남미': [-70, -12], '북미': [-100, 45], '유럽': [15, 50], 'CIS': [70, 50], '중동': [45, 27], '아프리카': [20, 2], '아시아': [110, 25], '오세아니아': [140, -25] };

const METRICS = [
  { id: 'sales', label: '매출 (실선적, 올해)' },
  { id: 'po', label: 'PO 금액 (선적될 금액)' },
  { id: 'ship', label: '1달 내 선적 예정' },
  { id: 'funnel', label: 'Funnel (확률 80% 이상)' },
  { id: 'ar', label: '채권 (받을 금액)' }
];
const state = { metric: 'po', region: '전체', selected: null, data: null, agg: null, updated: null };

/* ---------- 데이터 읽기 ---------- */
/* 머리글은 공백·줄바꿈을 빼고 맞춘다: 엑셀에서 "금액(USD)"를 "금액⏎(USD)"처럼 두 줄로 써도, "PO No."를 "PO No"로 써도 같은 칸으로 읽는다. */
const COLS = ['PO 번호', '구분', '국가', '국내 PO No.', '금액(USD)', '단계', '담당', '대리점', '상태', '선적 예정일', '수량', '실선적일', '연체 일수', '예상 PO 월', '예상 금액(USD)', '입금 기한', '잔액(USD)', '품목', '확률', '확인'];
const colKey = k => String(k ?? '').replace(/[\s.]/g, '').toLowerCase();
const CANON = new Map(COLS.map(c => [colKey(c), c]));
function rowsOf(tab) {
  if (!tab || !tab.length) return [];
  const [h, ...r] = tab;
  const names = h.map(k => CANON.get(colKey(k)) || String(k));
  return r.map(a => Object.fromEntries(names.map((k, i) => [k, a[i]]))).filter(o => o['국가'] || o['대리점']);
}
function aggregate(data) {
  const now = new Date(); const year = now.getFullYear();
  const by = new Map();
  const get = name => {
    if (!by.has(name)) {
      const c = COUNTRY.get(name);
      by.set(name, { name, region: c ? c.region : '기타', known: !!c, sales: 0, po: 0, ship: 0, late: 0, funnel: 0, funnelAll: 0, ar: 0, overdue: 0, poRows: [], funnelRows: [], arRows: [] });
    }
    return by.get(name);
  };
  for (const r of rowsOf(data.tblPO)) {
    if (!r['국가']) continue;
    const c = get(r['국가']); const amt = num(r['금액(USD)']);
    if (r['상태'] === '취소') continue;
    const shipped = serialToDate(r['실선적일']);
    if (shipped) { if (shipped.getUTCFullYear() === year) c.sales += amt; }
    else { c.po += amt; c.poRows.push(r); }
    if (r['구분'] === '1달 내 선적') c.ship += amt;
    if (r['구분'] === '선적 지연') c.late += 1;
    const bal = num(r['잔액(USD)']);
    if (bal) { c.ar += bal; if (num(r['연체 일수']) > 0) c.overdue += bal; c.arRows.push(r); }
  }
  for (const r of rowsOf(data.tblFunnel)) {
    if (!r['국가']) continue;
    const c = get(r['국가']); const amt = num(r['예상 금액(USD)']); const p = num(r['확률']);
    if (r['단계'] === 'Lose') continue;  // Lose는 Funnel 합계에서 뺀다
    c.funnelAll += amt; if (p >= 0.8) c.funnel += amt; c.funnelRows.push(r);
  }
  return by;
}
function inRegion(c) { return state.region === '전체' || c.region === state.region; }
function totals() {
  const t = { sales: 0, po: 0, ship: 0, late: 0, funnel: 0, funnelAll: 0, ar: 0, overdue: 0, poN: 0, shipN: 0, funnelN: 0, overdueN: 0 };
  if (!state.agg) return t;
  for (const c of state.agg.values()) {
    if (!inRegion(c)) continue;
    for (const k of ['sales', 'po', 'ship', 'late', 'funnel', 'funnelAll', 'ar', 'overdue']) t[k] += c[k];
    t.poN += c.poRows.filter(r => num(r['금액(USD)']) > 0).length;
    t.shipN += c.poRows.filter(r => r['구분'] === '1달 내 선적').length;
    t.funnelN += c.funnelRows.filter(r => num(r['확률']) >= 0.8).length;
    t.overdueN += c.arRows.filter(r => num(r['연체 일수']) > 0).length;
  }
  return t;
}
const flagged = c => c.late > 0 || c.overdue > 0;

/* ---------- 데이터 소스 ---------- */
const Source = {
  async load() {
    if (CFG.mode !== 'graph') return { data: window.SAMPLE, label: window.SAMPLE_LABEL || '시험 데이터', warn: true };
    return Graph.load();
  }
};

/* Microsoft Graph (회사 M365 로그인) - 앱 등록 뒤 config.js를 채우면 동작 */
const Graph = {
  app: null, account: null, item: null,
  scopes: ['Files.Read.All'],
  async init() {
    if (this.app) return;
    await loadScript('https://cdn.jsdelivr.net/npm/@azure/msal-browser@2.38.3/lib/msal-browser.min.js');
    this.app = new msal.PublicClientApplication({
      auth: { clientId: CFG.graph.clientId, authority: 'https://login.microsoftonline.com/' + CFG.graph.tenantId, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: 'localStorage' }
    });
    const res = await this.app.handleRedirectPromise();
    this.account = (res && res.account) || this.app.getAllAccounts()[0] || null;
  },
  async token() {
    await this.init();
    if (!this.account) { showGate(); throw new Error('login-required'); }
    try { return (await this.app.acquireTokenSilent({ scopes: this.scopes, account: this.account })).accessToken; }
    catch (e) { await this.app.acquireTokenRedirect({ scopes: this.scopes, account: this.account }); throw e; }
  },
  async get(path, tok) {
    const r = await fetch('https://graph.microsoft.com/v1.0' + path, { headers: { Authorization: 'Bearer ' + tok } });
    if (!r.ok) throw new Error('Graph ' + r.status + ' ' + path);
    return r.json();
  },
  async load() {
    const tok = await this.token();
    if (!this.item) {
      const urls = [].concat(CFG.graph.shareUrl || []);
      let last;
      for (const u of urls) {
        const enc = 'u!' + btoa(unescape(encodeURIComponent(u))).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
        try {
          const it = await this.get('/shares/' + enc + '/driveItem?$select=id,parentReference', tok);
          this.item = '/drives/' + it.parentReference.driveId + '/items/' + it.id;
          break;
        } catch (e) { last = e; }
      }
      if (!this.item) throw last || new Error('공유 엑셀 주소(config.js graph.shareUrl)가 비어 있습니다');
    }
    const out = {};
    for (const t of ['tblPO', 'tblFunnel']) out[t] = (await this.get(this.item + '/workbook/tables/' + t + '/range?$select=values', tok)).values;
    $('#signout').hidden = false;
    return { data: out, label: '공유 엑셀 (' + (this.account.username || '') + ')', warn: false };
  },
  signIn() { return this.init().then(() => this.app.loginRedirect({ scopes: this.scopes })); },
  signOut() { return this.app && this.app.logoutRedirect({ account: this.account }); }
};
function loadScript(src) { return new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('스크립트를 불러오지 못했습니다: ' + src)); document.head.appendChild(s); }); }
function showGate(msg) { $('#gate').hidden = false; $('#gate-err').textContent = msg || ''; }

/* ---------- 지구본 (3D) + 평면 지도 (2D) ---------- */
const G = {};
const MAP_W = 4, MAP_H = 2;  // 2D 지도: 경도 -180~180 → x -2~2, 위도 -90~90 → y -1~1
const toFlat = (lon, lat, z = 0) => new THREE.Vector3(lon / 180 * MAP_W / 2, lat / 90 * MAP_H / 2, z);
G.mode = (() => { try { return localStorage.getItem('globe.view') === '2d' ? '2d' : '3d'; } catch (e) { return '3d'; } })();
const toVec = (lon, lat, r = 1) => {
  const phi = (lon + 180) / 180 * Math.PI, th = (90 - lat) / 180 * Math.PI;
  return new THREE.Vector3(-Math.cos(phi) * Math.sin(th) * r, Math.cos(th) * r, Math.sin(phi) * Math.sin(th) * r);
};
const POLY = new Map();
for (const [name, hole, p] of (window.WORLD || [])) {
  let pts = p.split(';').map(s => s.split(',').map(Number));
  // 날짜변경선(180°)을 넘는 윤곽(러시아 동쪽 끝, 피지): 경도가 +180 → -180으로 뛰면 지도를 가로지르는 줄이 그려진다.
  // 경도를 이어지게 펴고(예: 190°), 지도 밖으로 나간 부분은 ±360° 옮긴 사본으로 반대편에 그린다.
  // 남극처럼 극을 한 바퀴 도는 윤곽은 펴면 닫히지 않으므로 그대로 둔다.
  const un = pts.map(q => q.slice());
  for (let i = 1; i < un.length; i++) { while (un[i][0] - un[i - 1][0] > 180) un[i][0] -= 360; while (un[i][0] - un[i - 1][0] < -180) un[i][0] += 360; }
  if (Math.abs(un[un.length - 1][0] - un[0][0]) < 180) pts = un;
  let x0 = Infinity, x1 = -Infinity, y0 = 90, y1 = -90;
  for (const [x, y] of pts) { x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y); }
  const offs = [0]; if (x1 > 180) offs.push(-360); if (x0 < -180) offs.push(360);
  if (!POLY.has(name)) POLY.set(name, []);
  POLY.get(name).push({ hole: !!hole, pts, box: [x0, y0, x1, y1], offs });
}
function pip(pts, x, y) { let inside = false; for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) { const [xi, yi] = pts[i], [xj, yj] = pts[j]; if (((yi > y) !== (yj > y)) && (x < (xj - xi) * (y - yi) / (yj - yi) + xi)) inside = !inside; } return inside; }
function countryAt(lon, lat) {
  for (const [name, rings] of POLY) {
    let hit = false;
    for (const r of rings) for (const o of r.offs) { const L = lon - o, b = r.box; if (L < b[0] || L > b[2] || lat < b[1] || lat > b[3]) continue; if (pip(r.pts, L, lat)) hit = r.hole ? false : true; }
    if (hit) return name;
  }
  return null;
}
function metricOf(c) { return c ? (c[state.metric] || 0) : 0; }

function drawTexture() {
  const cv = G.canvas, x = cv.getContext('2d'), W = cv.width, H = cv.height;
  x.fillStyle = '#070d18'; x.fillRect(0, 0, W, H);
  x.strokeStyle = 'rgba(125,211,252,0.06)'; x.lineWidth = 1.5;
  for (let lon = -180; lon <= 180; lon += 30) { const px = (lon + 180) / 360 * W; x.beginPath(); x.moveTo(px, 0); x.lineTo(px, H); x.stroke(); }
  for (let lat = -60; lat <= 60; lat += 30) { const py = (90 - lat) / 180 * H; x.beginPath(); x.moveTo(0, py); x.lineTo(W, py); x.stroke(); }
  let max = 0; for (const c of state.agg.values()) if (inRegion(c)) max = Math.max(max, metricOf(c));
  const proj = ([lon, lat]) => [(lon + 180) / 360 * W, (90 - lat) / 180 * H];
  for (const [name, rings] of POLY) {
    const c = state.agg.get(name); const info = COUNTRY.get(name);
    const v = c && inRegion(c) ? metricOf(c) : 0; const t = max > 0 ? Math.sqrt(v / max) : 0;
    const dim = state.region !== '전체' && (!info || info.region !== state.region);
    let fill;
    if (v > 0) { const a = 0.35 + 0.65 * t; fill = `rgba(56,189,248,${a.toFixed(3)})`; }
    else fill = dim ? '#0f141c' : (c ? '#1f2a38' : '#161d28');
    x.beginPath();
    for (const r of rings) for (const o of r.offs) { r.pts.forEach((p, i) => { const [px, py] = proj([p[0] + o, p[1]]); i ? x.lineTo(px, py) : x.moveTo(px, py); }); x.closePath(); }
    x.fillStyle = fill; x.fill('evenodd');
    x.lineWidth = name === state.selected ? 5 : 1.4;
    x.strokeStyle = name === state.selected ? '#ffffff' : 'rgba(255,255,255,0.10)';
    x.stroke();
  }
  G.tex.needsUpdate = true;
}

function buildBars() {
  for (const m of G.bars) { G.scene.remove(m); m.geometry.dispose(); m.material.dispose(); }
  G.bars = [];
  for (const m of G.bars2) { G.scene2.remove(m); for (const o of [m, ...m.children]) { o.geometry.dispose(); o.material.dispose(); } }
  G.bars2 = [];
  let max = 0; const list = [];
  if (!state.agg) return;
  for (const c of state.agg.values()) { const info = COUNTRY.get(c.name); if (!info || !inRegion(c)) continue; const v = metricOf(c); if (v > 0) { list.push([c, info, v]); max = Math.max(max, v); } else if (flagged(c)) list.push([c, info, 0]); }
  for (const [c, info, v] of list) {
    const h = v > 0 ? 0.03 + 0.32 * Math.sqrt(v / max) : 0.02;
    const bad = flagged(c);
    const geo = new THREE.CylinderGeometry(0.012, 0.012, h, 12); geo.translate(0, h / 2, 0);
    const mat = new THREE.MeshBasicMaterial({ color: bad ? 0xf87171 : (c.name === state.selected ? 0xffffff : 0x7dd3fc), transparent: true, opacity: 0.95 });
    const m = new THREE.Mesh(geo, mat);
    const pos = toVec(info.lon, info.lat, 1.001); m.position.copy(pos);
    m.quaternion.setFromUnitVectors(new THREE.Vector3(0, 1, 0), pos.clone().normalize());
    m.userData = { country: c.name, top: toVec(info.lon, info.lat, 1.001 + h) };
    G.scene.add(m); G.bars.push(m);
  }
  // 2D: 금액에 비례하는 원 (작은 원이 위에 오도록)
  for (const [c, info, v] of list.sort((a, b) => b[2] - a[2])) {
    const r = v > 0 ? 0.014 + 0.075 * Math.sqrt(v / max) : 0.014;
    const bad = flagged(c), sel = c.name === state.selected;
    const m = new THREE.Mesh(new THREE.CircleGeometry(r, 40), new THREE.MeshBasicMaterial({ color: bad ? 0xf87171 : 0x7dd3fc, transparent: true, opacity: sel ? 0.9 : 0.72, depthTest: false }));
    const ring = new THREE.Mesh(new THREE.RingGeometry(r * (sel ? 0.84 : 0.94), r, 40), new THREE.MeshBasicMaterial({ color: 0xffffff, transparent: true, opacity: sel ? 0.95 : 0.45, depthTest: false }));
    m.add(ring); m.position.copy(toFlat(info.lon, info.lat, 0.01));
    m.renderOrder = 10 + G.bars2.length; ring.renderOrder = m.renderOrder;
    m.userData = { country: c.name, r };
    G.scene2.add(m); G.bars2.push(m);
  }
}

function initGlobe() {
  const host = $('#globe');
  G.renderer = new THREE.WebGLRenderer({ antialias: true, alpha: true });
  G.renderer.setPixelRatio(Math.min(devicePixelRatio, 2));
  host.appendChild(G.renderer.domElement);
  G.scene = new THREE.Scene();
  G.cam = new THREE.PerspectiveCamera(38, 1, 0.1, 100);
  G.cam.position.copy(toVec(-60, 10, 3.1));
  G.ctl = new THREE.OrbitControls(G.cam, G.renderer.domElement);
  Object.assign(G.ctl, { enableDamping: true, dampingFactor: 0.08, enablePan: false, minDistance: 1.5, maxDistance: 5, rotateSpeed: 0.5, zoomSpeed: 0.7, autoRotate: !REDUCED, autoRotateSpeed: 0.35 });
  G.ctl.addEventListener('start', () => { G.ctl.autoRotate = false; G.fly = null; });
  G.canvas = document.createElement('canvas'); G.canvas.width = 4096; G.canvas.height = 2048;
  G.tex = new THREE.CanvasTexture(G.canvas); G.tex.anisotropy = G.renderer.capabilities.getMaxAnisotropy();
  G.earth = new THREE.Mesh(new THREE.SphereGeometry(1, 96, 64), new THREE.MeshBasicMaterial({ map: G.tex }));
  G.scene.add(G.earth);
  const glow = new THREE.ShaderMaterial({
    uniforms: { c: { value: new THREE.Color(0x38bdf8) } }, side: THREE.BackSide, transparent: true, blending: THREE.AdditiveBlending, depthWrite: false,
    vertexShader: 'varying vec3 n; void main(){ n = normalize(normalMatrix*normal); gl_Position = projectionMatrix*modelViewMatrix*vec4(position,1.0); }',
    fragmentShader: 'uniform vec3 c; varying vec3 n; void main(){ float i = pow(0.62 - dot(n, vec3(0,0,1.0)), 3.0); gl_FragColor = vec4(c, 1.0) * i; }'
  });
  G.scene.add(new THREE.Mesh(new THREE.SphereGeometry(1.12, 64, 48), glow));
  G.bars = []; G.ray = new THREE.Raycaster(); G.mouse = new THREE.Vector2();
  // 2D 지도: 같은 지도 그림(텍스처)을 평면에 붙이고 정사영 카메라로 본다
  G.scene2 = new THREE.Scene(); G.bars2 = [];
  G.flat = new THREE.Mesh(new THREE.PlaneGeometry(MAP_W, MAP_H), new THREE.MeshBasicMaterial({ map: G.tex }));
  G.scene2.add(G.flat);
  G.cam2 = new THREE.OrthographicCamera(-2, 2, 1, -1, 0.1, 10); G.cam2.position.set(0, 0, 5);
  G.ctl2 = new THREE.OrbitControls(G.cam2, G.renderer.domElement);
  Object.assign(G.ctl2, { enableRotate: false, enableDamping: true, dampingFactor: 0.12, screenSpacePanning: true, minZoom: 1, maxZoom: 6, zoomSpeed: 0.9 });
  G.ctl2.mouseButtons = { LEFT: THREE.MOUSE.PAN, MIDDLE: THREE.MOUSE.DOLLY, RIGHT: THREE.MOUSE.PAN };
  G.ctl2.touches = { ONE: THREE.TOUCH.PAN, TWO: THREE.TOUCH.DOLLY_PAN };
  G.ctl2.addEventListener('start', () => { G.fly2 = null; });
  setView(G.mode, true);
  const ro = new ResizeObserver(resize); ro.observe(host); resize();

  let down = null;
  host.addEventListener('pointerdown', e => { down = [e.clientX, e.clientY]; });
  host.addEventListener('pointerup', e => { if (down && Math.hypot(e.clientX - down[0], e.clientY - down[1]) < 5) { const n = pick(e); select(n, true); } down = null; });
  host.addEventListener('pointermove', e => { const n = pick(e); showTip(n, e); host.style.cursor = n ? 'pointer' : ''; });
  host.addEventListener('pointerleave', () => showTip(null));
  requestAnimationFrame(loop);
}
function resize() {
  const host = $('#globe'); const w = host.clientWidth, h = host.clientHeight;
  if (!w || !h) return;
  G.renderer.setSize(w, h, false); G.cam.aspect = w / h; G.cam.updateProjectionMatrix();
  const a = w / h; let hw, hh;
  if (a > MAP_W / MAP_H) { hh = MAP_H / 2; hw = hh * a; } else { hw = MAP_W / 2; hh = hw / a; }
  Object.assign(G.cam2, { left: -hw, right: hw, top: hh, bottom: -hh }); G.cam2.updateProjectionMatrix();
  G.half = [hw, hh];
}
function clamp2() {  // 지도 밖으로 너무 끌려가지 않게
  const z = G.cam2.zoom, t = G.ctl2.target;
  const mx = Math.max(0, MAP_W / 2 - G.half[0] / z), my = Math.max(0, MAP_H / 2 - G.half[1] / z);
  const dx = Math.min(mx, Math.max(-mx, t.x)) - t.x, dy = Math.min(my, Math.max(-my, t.y)) - t.y;
  if (dx || dy) { t.x += dx; t.y += dy; G.cam2.position.x += dx; G.cam2.position.y += dy; }
}
function setView(mode, init) {
  G.mode = mode === '2d' ? '2d' : '3d';
  try { localStorage.setItem('globe.view', G.mode); } catch (e) { /* 저장 못 해도 됨 */ }
  if (G.ctl) { G.ctl.enabled = G.mode === '3d'; G.ctl2.enabled = G.mode === '2d'; }
  G.fly = null; G.fly2 = null;
  for (const b of document.querySelectorAll('[data-view]')) b.setAttribute('aria-pressed', String(b.dataset.view === G.mode));
  $('#hint').textContent = (G.mode === '2d' ? '끌어서 이동' : '끌어서 돌리기') + ' · 휠로 확대 · 나라를 누르면 상세';
  $('#globe').setAttribute('aria-label', '국가별 영업 금액을 표시한 ' + (G.mode === '2d' ? '2D 세계 지도' : '3D 지구본') + '. 아래 국가 목록에서 같은 내용을 볼 수 있습니다.');
  if (!init && state.agg) {  // 바꾼 화면도 지금 보던 나라·권역으로
    const i = state.selected && COUNTRY.get(state.selected), v = REGION_VIEW[state.region];
    if (i) flyTo(i.lon, i.lat); else if (v) flyTo(v[0], v[1], 2.6); else flyTo(-40, 15, 3.1);
  }
}
function pick(e) {
  const r = G.renderer.domElement.getBoundingClientRect();
  G.mouse.set((e.clientX - r.left) / r.width * 2 - 1, -(e.clientY - r.top) / r.height * 2 + 1);
  const flat = G.mode === '2d';
  G.ray.setFromCamera(G.mouse, flat ? G.cam2 : G.cam);
  const hb = G.ray.intersectObjects(flat ? G.bars2 : G.bars)[0]; if (hb) return hb.object.userData.country;
  const he = G.ray.intersectObject(flat ? G.flat : G.earth)[0];
  if (!he) return null;
  const lon = he.uv.x * 360 - 180, lat = he.uv.y * 180 - 90;
  const n = countryAt(lon, lat);
  if (n) return n;
  // 지도에 면이 없는 작은 나라(싱가포르 등): 가장 가까운 점
  let best = null, bd = 2.5;
  if (!state.agg) return null;
  for (const c of state.agg.values()) { const i = COUNTRY.get(c.name); if (!i || POLY.has(c.name)) continue; const d = Math.hypot(i.lon - lon, i.lat - lat); if (d < bd) { bd = d; best = c.name; } }
  return best;
}
function showTip(name, e) {
  const tip = $('#tip');
  if (!name || !e || !state.agg) { tip.hidden = true; return; }
  const c = state.agg.get(name); const m = METRICS.find(x => x.id === state.metric);
  tip.innerHTML = `<b>${esc(name)}</b>${c ? esc(m.label) + ' ' + usd(metricOf(c)) + (flagged(c) ? '<br><span style="color:var(--status-danger-text)">선적 지연·연체 있음</span>' : '') : '<span>등록된 영업 데이터 없음</span>'}`;
  const r = $('.stage').getBoundingClientRect();
  tip.style.left = (e.clientX - r.left + 14) + 'px'; tip.style.top = (e.clientY - r.top + 14) + 'px'; tip.hidden = false;
}
function flyTo(lon, lat, dist) {
  if (G.mode === '2d') {
    // dist ≥ 3.05 = 세계 전체, 2.6 = 권역, 3.0 = 처음 화면(움직이지 않음), 없음 = 나라 선택
    if (dist === 3.0) return;
    const whole = dist >= 3.05;
    const zoom = whole ? 1 : dist ? 2.2 : Math.max(G.cam2.zoom, 2.5);
    const to = whole ? new THREE.Vector3(0, 0, 0) : toFlat(lon, lat);
    const from = G.ctl2.target.clone();
    if (REDUCED) { G.cam2.zoom = zoom; G.cam2.updateProjectionMatrix(); G.ctl2.target.set(to.x, to.y, 0); G.cam2.position.set(to.x, to.y, 5); return; }
    G.fly2 = { from, to, z0: G.cam2.zoom, z1: zoom, t0: performance.now(), dur: 700 };
    return;
  }
  const from = G.cam.position.clone(); const d = dist || Math.min(Math.max(from.length(), 2.2), 3.2);
  const to = toVec(lon, lat, d);
  if (REDUCED) { G.cam.position.copy(to); return; }
  G.ctl.autoRotate = false;
  G.fly = { from, to, t0: performance.now(), dur: 900 };
}
function loop(now) {
  if (G.fly) {
    const k = Math.min(1, (now - G.fly.t0) / G.fly.dur); const e = k < .5 ? 2 * k * k : 1 - Math.pow(-2 * k + 2, 2) / 2;
    const a = G.fly.from.clone().normalize(), b = G.fly.to.clone().normalize();
    const len = G.fly.from.length() + (G.fly.to.length() - G.fly.from.length()) * e;
    const q = new THREE.Quaternion().setFromUnitVectors(a, b); const qi = new THREE.Quaternion().slerp(q, e);
    G.cam.position.copy(a.applyQuaternion(qi).multiplyScalar(len));
    if (k >= 1) G.fly = null;
  }
  if (G.mode === '2d') {
    if (G.fly2) {
      const k = Math.min(1, (now - G.fly2.t0) / G.fly2.dur); const e = k < .5 ? 2 * k * k : 1 - Math.pow(-2 * k + 2, 2) / 2;
      const x = G.fly2.from.x + (G.fly2.to.x - G.fly2.from.x) * e, y = G.fly2.from.y + (G.fly2.to.y - G.fly2.from.y) * e;
      G.ctl2.target.set(x, y, 0); G.cam2.position.set(x, y, 5);
      G.cam2.zoom = G.fly2.z0 + (G.fly2.z1 - G.fly2.z0) * e; G.cam2.updateProjectionMatrix();
      if (k >= 1) G.fly2 = null;
    }
    G.ctl2.update(); clamp2();
    const s = 1 / Math.sqrt(G.cam2.zoom); for (const m of G.bars2) m.scale.setScalar(s);  // 확대해도 원이 너무 커지지 않게
    G.renderer.render(G.scene2, G.cam2);
  } else {
    G.ctl.update();
    G.renderer.render(G.scene, G.cam);
  }
  placeLabels();
  requestAnimationFrame(loop);
}
function placeLabels() {
  const box = $('#labels'); const w = G.renderer.domElement.clientWidth, h = G.renderer.domElement.clientHeight;
  const camDir = G.cam.position.clone().normalize(); const placed = []; const flat = G.mode === '2d';
  for (const el of box.children) {
    const c = state.agg.get(el.dataset.c); const info = COUNTRY.get(el.dataset.c);
    if (flat) {
      const mk = G.bars2.find(b => b.userData.country === el.dataset.c);
      const p = toFlat(info.lon, info.lat).add(new THREE.Vector3(mk ? mk.userData.r * mk.scale.x : 0, 0, 0)).project(G.cam2);
      const x = (p.x + 1) / 2 * w, y = (1 - p.y) / 2 * h;
      const bw = el.offsetWidth || 80, bh = el.offsetHeight || 30;
      const r = [x + 4, y - bh / 2, x + 4 + bw, y + bh / 2];
      let show = x > -bw && x < w && y > 0 && y < h;
      if (show && el.dataset.c !== state.selected) for (const q of placed) if (!(r[2] < q[0] || r[0] > q[2] || r[3] < q[1] || r[1] > q[3])) { show = false; break; }
      if (show) placed.push(r);
      el.style.opacity = show ? 1 : 0;
      el.style.transform = `translate(${x + 4}px, ${y}px) translateY(-50%)`;
      continue;
    }
    const base = toVec(info.lon, info.lat, 1); const facing = base.clone().normalize().dot(camDir);
    const bar = G.bars.find(b => b.userData.country === el.dataset.c);
    const p = (bar ? bar.userData.top : base).clone().project(G.cam);
    const x = (p.x + 1) / 2 * w, y = (1 - p.y) / 2 * h;
    let show = facing > 0.2;
    const bw = el.offsetWidth || 80, bh = el.offsetHeight || 30;
    const r = [x + 10, y - bh / 2, x + 10 + bw, y + bh / 2];
    if (show && el.dataset.c !== state.selected) for (const q of placed) if (!(r[2] < q[0] || r[0] > q[2] || r[3] < q[1] || r[1] > q[3])) { show = false; break; }
    if (show) placed.push(r);
    el.style.opacity = show ? 1 : 0;
    el.style.transform = `translate(${x + 10}px, ${y}px) translateY(-50%)`;
  }
}
function buildLabels() {
  const box = $('#labels'); box.innerHTML = '';
  const list = [...state.agg.values()].filter(c => COUNTRY.has(c.name) && inRegion(c) && metricOf(c) > 0).sort((a, b) => (b.name === state.selected) - (a.name === state.selected) || metricOf(b) - metricOf(a)).slice(0, 24);
  for (const c of list) {
    const el = document.createElement('div'); el.className = 'lab' + (c.name === state.selected ? ' sel' : ''); el.dataset.c = c.name;
    el.innerHTML = `${esc(c.name)}<small>${usdShort(metricOf(c))}</small>`;
    box.appendChild(el);
  }
}

/* ---------- 화면 ---------- */
function renderKpis() {
  const t = totals();
  const sub = {
    sales: `${state.region === '전체' ? '전체' : state.region} · 올해 실선적`,
    po: `${t.poN}건 미선적`,
    ship: `${t.shipN}건${t.late ? ` · <span class="bad">지연 ${t.late}건</span>` : ''}`,
    funnel: `${t.funnelN}건 · 전체 ${usd(t.funnelAll)}`,
    ar: t.overdue ? `<span class="bad">연체 ${usd(t.overdue)} (${t.overdueN}건)</span>` : '연체 없음'
  };
  $('#kpis').innerHTML = METRICS.map(m => `<button type="button" class="kpi" data-m="${m.id}" aria-pressed="${m.id === state.metric}"><span class="k">${esc(m.label)}</span><span class="v num">${usd(t[m.id])}</span><span class="s">${sub[m.id]}</span></button>`).join('');
}
function renderRegions() {
  const count = r => [...state.agg.values()].filter(c => (r === '전체' || c.region === r) && (metricOf(c) > 0)).length;
  const rs = ['전체', ...REGIONS.filter(r => [...state.agg.values()].some(c => c.region === r))];
  $('#regions').innerHTML = rs.map(r => `<button type="button" class="chip" data-r="${esc(r)}" aria-pressed="${r === state.region}">${esc(r)}<span class="n">${count(r)}</span></button>`).join('');
}
function renderLegend() {
  const m = METRICS.find(x => x.id === state.metric);
  $('#legend').innerHTML = `<span>${esc(m.label)}</span><span class="bar"></span><span class="row"><span>적음</span><span>많음</span></span><span><i class="dot"></i>선적 지연·채권 연체 있음</span>`;
}
function itemsPO(rows) {
  if (!rows.length) return '<p class="empty">없음</p>';
  return '<ul class="items">' + rows.map(r => {
    const tag = r['구분'] === '선적 지연' ? '<span class="pill late">선적 지연</span>' : r['구분'] === '1달 내 선적' ? '<span class="pill soon">1달 내</span>' : '';
    return `<li><span class="t">${esc(r['대리점'])} · ${esc(r['품목'])} ×${esc(r['수량'])}${tag}</span><span class="a">${usd(num(r['금액(USD)']))}</span><span class="d">${esc(r['국내 PO No.'] ?? r['PO 번호'] ?? '')} · 선적 예정 ${ymd(serialToDate(r['선적 예정일'])) || '미정'}${r['담당'] ? ' · ' + esc(r['담당']) : ''}</span></li>`;
  }).join('') + '</ul>';
}
/* 인구·1인당 GDP (data/stats.js, World Bank · 대만은 IMF) */
function peopleKo(n) {
  if (n >= 1e8) return (n / 1e8).toFixed(n >= 1e9 ? 1 : 2).replace(/\.?0+$/, '') + '억 명';
  if (n >= 1e4) return Math.round(n / 1e4).toLocaleString('ko-KR') + '만 명';
  return n.toLocaleString('ko-KR') + '명';
}
function statsLine(name) {
  const st = (window.COUNTRY_STATS || {})[name];
  if (!st) return '<p class="stats">인구·1인당 GDP: World Bank 자료 없음</p>';
  const [pop, py, gdp, gy, src] = st;
  return `<dl class="stats"><div><dt>인구</dt><dd>${pop ? peopleKo(pop) + ` <span class="yr">${py}</span>` : '자료 없음'}</dd></div>` +
    `<div><dt>1인당 GDP</dt><dd>${gdp ? usd(gdp) + ` <span class="yr">${gy}</span>` : '자료 없음'}</dd></div>` +
    `<p class="src">출처 ${esc(src || 'World Bank')}</p></dl>`;
}
function renderPanel() {
  const p = $('#panel'); const m = METRICS.find(x => x.id === state.metric);
  if (state.selected) {
    const c = state.agg.get(state.selected) || { name: state.selected, region: (COUNTRY.get(state.selected) || {}).region || '', sales: 0, po: 0, ship: 0, funnel: 0, ar: 0, overdue: 0, late: 0, poRows: [], funnelRows: [], arRows: [] };
    const po = [...c.poRows].sort((a, b) => num(a['선적 예정일']) - num(b['선적 예정일']));
    p.innerHTML = `<button type="button" class="back" data-back>← 국가 목록</button>
      <h2>${esc(c.name)}</h2><p class="sub">${esc(c.region)}</p>${statsLine(c.name)}
      <div class="grid2">
        <div class="cell"><span class="k">매출 (올해)</span><span class="v">${usd(c.sales)}</span></div>
        <div class="cell"><span class="k">PO (미선적)</span><span class="v">${usd(c.po)}</span></div>
        <div class="cell"><span class="k">1달 내 선적</span><span class="v">${usd(c.ship)}</span></div>
        <div class="cell"><span class="k">Funnel 80%+</span><span class="v">${usd(c.funnel)}</span></div>
        <div class="cell"><span class="k">채권 잔액</span><span class="v">${usd(c.ar)}</span></div>
        <div class="cell"><span class="k">연체</span><span class="v${c.overdue ? ' bad' : ''}">${usd(c.overdue)}</span></div>
      </div>
      <section class="sec"><h3>선적 전 PO (선적 예정일 순)</h3>${itemsPO(po)}</section>
      <section class="sec"><h3>Funnel</h3>${c.funnelRows.length ? '<ul class="items">' + c.funnelRows.map(r => `<li><span class="t">${esc(r['대리점'])} · ${esc(r['품목'])}${r['확인'] ? `<span class="pill ${String(r['확인']).startsWith('⚠') ? 'late' : 'soon'}">${esc(String(r['확인']).replace(/^⚠\s*/, ''))}</span>` : ''}</span><span class="a">${usd(num(r['예상 금액(USD)']))}</span><span class="d">확률 ${Math.round(num(r['확률']) * 100)}% · 예상 PO ${ymd(serialToDate(r['예상 PO 월'])).slice(0, 7) || '미정'}${r['단계'] ? ' · ' + esc(r['단계']) : ''}</span></li>`).join('') + '</ul>' : '<p class="empty">없음</p>'}</section>
      <section class="sec"><h3>채권</h3>${c.arRows.length ? '<ul class="items">' + c.arRows.map(r => `<li><span class="t">${esc(r['국내 PO No.'] ?? r['PO 번호'] ?? '')}${r['대리점'] ? ' · ' + esc(r['대리점']) : ''}${num(r['연체 일수']) > 0 ? `<span class="pill late">${num(r['연체 일수'])}일 연체</span>` : ''}</span><span class="a">${usd(num(r['잔액(USD)']))}</span><span class="d">${esc(r['품목'])} · 입금 기한 ${ymd(serialToDate(r['입금 기한'])) || '미정'}</span></li>`).join('') + '</ul>' : '<p class="empty">없음</p>'}</section>`;
    return;
  }
  const list = [...state.agg.values()].filter(c => inRegion(c) && (metricOf(c) > 0 || flagged(c))).sort((a, b) => metricOf(b) - metricOf(a));
  const max = Math.max(1, ...list.map(metricOf));
  p.innerHTML = `<h2>국가별 · ${esc(m.label)}</h2><p class="sub">${esc(state.region)} · ${list.length}개 나라 · 누르면 상세</p>` +
    (list.length ? '<ol class="rank">' + list.map(c => `<li><button type="button" data-c="${esc(c.name)}"><span><span class="nm">${esc(c.name)}</span> <span class="rg">${esc(c.region)}</span>${flagged(c) ? ' <span class="flag">● 지연·연체</span>' : ''}</span><span class="am">${usd(metricOf(c))}</span><span class="meter"><i style="width:${(metricOf(c) / max * 100).toFixed(1)}%"></i></span></button></li>`).join('') + '</ol>'
      : '<p class="empty">이 조건에 해당하는 나라가 없습니다.</p>');
}
function renderAll(rebuildTexture = true) {
  renderKpis(); renderRegions(); renderLegend(); renderPanel();
  if (G.renderer) { if (rebuildTexture) drawTexture(); buildBars(); buildLabels(); }
}
function select(name, fromGlobe) {
  state.selected = name;
  renderAll();
  const i = name && COUNTRY.get(name);
  if (i) flyTo(i.lon, i.lat);
  if (!fromGlobe || name) $('#panel').focus({ preventScroll: true });
}

function flyToTop() {
  let best = null; for (const c of state.agg.values()) if (inRegion(c) && COUNTRY.has(c.name) && metricOf(c) > 0 && (!best || metricOf(c) > metricOf(best))) best = c;
  if (best) { const i = COUNTRY.get(best.name); flyTo(i.lon, i.lat, 3.0); }
}

/* ---------- 이벤트 ---------- */
document.addEventListener('click', e => {
  const vw = e.target.closest('[data-view]'); if (vw) { if (vw.dataset.view !== G.mode) setView(vw.dataset.view); return; }
  const k = e.target.closest('[data-m]'); if (k) { state.metric = k.dataset.m; renderAll(); if (!state.selected) flyToTop(); return; }
  const r = e.target.closest('[data-r]'); if (r) {
    state.region = r.dataset.r; state.selected = null; renderAll();
    const v = REGION_VIEW[state.region]; if (v) flyTo(v[0], v[1], 2.6); else flyTo(-40, 15, 3.1);
    return;
  }
  const c = e.target.closest('[data-c]'); if (c) { select(c.dataset.c); return; }
  if (e.target.closest('[data-back]')) { select(null); }
});
document.addEventListener('keydown', e => { if (e.key === 'Escape' && state.selected) select(null); });
$('#refresh').addEventListener('click', () => refresh(true));
$('#signin').addEventListener('click', () => Graph.signIn().catch(err => showGate(err.message)));
$('#signout').addEventListener('click', () => Graph.signOut());
if (CFG.excelUrl) { const a = $('#excel'); a.href = CFG.excelUrl; a.hidden = false; }

async function refresh(manual) {
  const btn = $('#refresh');
  try {
    btn.disabled = true; btn.textContent = '불러오는 중…';
    const res = await Source.load();
    state.data = res.data; state.agg = aggregate(res.data); state.updated = new Date();
    if (state.selected && !state.agg.has(state.selected) && !COUNTRY.has(state.selected)) state.selected = null;
    $('#asof').textContent = '기준 ' + state.updated.toLocaleString('ko-KR', { dateStyle: 'medium', timeStyle: 'short' });
    const s = $('#source'); s.textContent = res.label; s.className = 'badge' + (res.warn ? ' warn' : '');
    $('#gate').hidden = true;
    const first = !state.shown; state.shown = true;
    renderAll();
    if (first && G.renderer) flyToTop();
  } catch (err) {
    if (err.message !== 'login-required') { console.error(err); $('#asof').textContent = '불러오지 못했습니다 - ' + err.message; }
  } finally { btn.disabled = false; btn.textContent = '새로고침'; }
}

if (!window.THREE || !THREE.OrbitControls) { $('#globe').innerHTML = '<p class="empty" style="padding:24px">3D 라이브러리를 불러오지 못했습니다. 인터넷 연결을 확인해 주세요. 오른쪽 국가 목록은 그대로 쓸 수 있습니다.</p>'; }
else initGlobe();
refresh();
if (CFG.mode === 'graph' && CFG.refreshSec) setInterval(() => { if (!document.hidden) refresh(); }, CFG.refreshSec * 1000);
})();
