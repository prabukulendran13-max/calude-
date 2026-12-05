// Renders Cell Kart's 3D sprites (karts, item cells, floating cubes, rocks) with
// three.js in headless Chromium and writes them as PNGs for make_art.py.
//
//     node render_karts.js path/to/three.min.js outdir
//
// three.js r149 (npm pack three@0.149.0) and Playwright are needed only to
// redraw the art; the built workbook does not need them.
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

const [threePath, outDir] = process.argv.slice(2);
if (!threePath || !outDir) {
  console.error('usage: node render_karts.js three.min.js outdir');
  process.exit(1);
}
fs.mkdirSync(outDir, { recursive: true });

// The page side: builds a scene per job and returns a PNG plus the anchor
// (where the object's ground point lands, in render pixels).
function pageMain() {
  const T = THREE;
  T.ColorManagement.legacyMode = false;     // hex colours are sRGB: convert them, or every colour comes out pastel
  const renderer = new T.WebGLRenderer({ antialias: true, alpha: true, preserveDrawingBuffer: true });
  renderer.outputEncoding = T.sRGBEncoding;
  renderer.toneMapping = T.NoToneMapping;
  renderer.setClearColor(0x000000, 0);
  document.body.appendChild(renderer.domElement);

  const col = (h) => new T.Color(h);
  const std = (c, r = 0.45, m = 0.1, e = 0x000000, ei = 0) =>
    new T.MeshStandardMaterial({ color: col(c), roughness: r, metalness: m, emissive: col(e), emissiveIntensity: ei });

  function rbox(w, h, d, r, mat) {
    // a box with rounded edges along its length (z)
    const s = new T.Shape();
    const x = -w / 2, y = -h / 2;
    s.moveTo(x + r, y);
    s.lineTo(x + w - r, y); s.quadraticCurveTo(x + w, y, x + w, y + r);
    s.lineTo(x + w, y + h - r); s.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
    s.lineTo(x + r, y + h); s.quadraticCurveTo(x, y + h, x, y + h - r);
    s.lineTo(x, y + r); s.quadraticCurveTo(x, y, x + r, y);
    const g = new T.ExtrudeGeometry(s, { depth: d - 2 * r * 0.6, bevelEnabled: true, bevelThickness: r * 0.6,
      bevelSize: r * 0.5, bevelSegments: 4, curveSegments: 6 });
    g.translate(0, 0, -(d - 2 * r * 0.6) / 2);
    return new T.Mesh(g, mat);
  }

  function wheel(r, w, rimCol) {
    const g = new T.Group();
    const tyre = new T.Mesh(new T.CylinderGeometry(r, r, w, 28), std('#15151b', 0.85, 0));
    tyre.rotation.z = Math.PI / 2;
    g.add(tyre);
    const tread = new T.Mesh(new T.TorusGeometry(r * 0.98, w * 0.12, 8, 28), std('#24242c', 0.9, 0));
    tread.rotation.y = Math.PI / 2;
    g.add(tread);
    for (const sx of [-1, 1]) {
      const rim = new T.Mesh(new T.CylinderGeometry(r * 0.62, r * 0.62, 0.02, 24), std('#d9dce6', 0.3, 0.6));
      rim.rotation.z = Math.PI / 2; rim.position.x = sx * (w / 2 + 0.005);
      g.add(rim);
      const ring = new T.Mesh(new T.TorusGeometry(r * 0.66, 0.035, 8, 28), std(rimCol, 0.3, 0.1, rimCol, 1.6));
      ring.rotation.y = Math.PI / 2; ring.position.x = sx * (w / 2 + 0.01);
      g.add(ring);
      const hub = new T.Mesh(new T.CylinderGeometry(r * 0.2, r * 0.2, 0.04, 12), std('#30303a', 0.4, 0.5));
      hub.rotation.z = Math.PI / 2; hub.position.x = sx * (w / 2 + 0.02);
      g.add(hub);
    }
    return g;
  }

  function kart(c) {
    const k = new T.Group();
    const paint = std(c, 0.32, 0.15);
    const dark = std('#' + new T.Color(c).multiplyScalar(0.45).getHexString(), 0.5, 0.1);
    const black = std('#1b1c24', 0.6, 0.2);
    const white = std('#f4f5fa', 0.35, 0.05);
    const chrome = std('#c9ccd6', 0.25, 0.75);
    // floor pan and side pods
    const pan = rbox(1.55, 0.14, 2.5, 0.06, black); pan.position.set(0, 0.24, 0); k.add(pan);
    for (const sx of [-1, 1]) {
      const pod = rbox(0.36, 0.3, 1.5, 0.12, paint); pod.position.set(sx * 0.62, 0.38, 0.05); k.add(pod);
      const stripe = rbox(0.37, 0.06, 1.2, 0.02, white); stripe.position.set(sx * 0.62, 0.5, 0.05); k.add(stripe);
    }
    // tub, nose and engine cover
    const tub = rbox(1.0, 0.42, 2.0, 0.16, paint); tub.position.set(0, 0.5, -0.05); k.add(tub);
    const nose = rbox(0.8, 0.26, 0.9, 0.12, paint); nose.position.set(0, 0.4, -1.15); nose.rotation.x = 0.12; k.add(nose);
    const noseStripe = rbox(0.18, 0.27, 0.92, 0.04, white); noseStripe.position.set(0, 0.41, -1.15); noseStripe.rotation.x = 0.12; k.add(noseStripe);
    const fbump = rbox(1.5, 0.12, 0.16, 0.05, black); fbump.position.set(0, 0.28, -1.6); k.add(fbump);
    const eng = rbox(0.95, 0.42, 0.75, 0.14, dark); eng.position.set(0, 0.68, 0.85); k.add(eng);
    const engTop = rbox(0.5, 0.1, 0.6, 0.04, paint); engTop.position.set(0, 0.92, 0.85); k.add(engTop);
    const rbump = rbox(1.7, 0.16, 0.18, 0.06, black); rbump.position.set(0, 0.3, 1.38); k.add(rbump);
    // light bar on the back
    const lamp = new T.Mesh(new T.BoxGeometry(0.7, 0.07, 0.03), std('#ff3b5c', 0.3, 0, '#ff2a4f', 2.2));
    lamp.position.set(0, 0.62, 1.235); k.add(lamp);
    // exhausts
    for (const sx of [-1, 1]) {
      const ex = new T.Mesh(new T.CylinderGeometry(0.085, 0.1, 0.42, 16), chrome);
      ex.rotation.x = Math.PI / 2 - 0.25; ex.position.set(sx * 0.27, 0.62, 1.3); k.add(ex);
      const inner = new T.Mesh(new T.CircleGeometry(0.065, 16), std('#ff9d2e', 0.5, 0, '#ff7a00', 1.5));
      inner.position.set(sx * 0.27, 0.67, 1.515); inner.rotation.x = -0.25; k.add(inner);
    }
    // wing
    const wing = rbox(1.8, 0.07, 0.42, 0.03, white); wing.position.set(0, 1.18, 1.2); wing.rotation.x = -0.08; k.add(wing);
    const wingLip = rbox(1.8, 0.05, 0.08, 0.02, paint); wingLip.position.set(0, 1.2, 1.42); k.add(wingLip);
    for (const sx of [-1, 1]) {
      const ep = rbox(0.06, 0.34, 0.5, 0.02, paint); ep.position.set(sx * 0.9, 1.16, 1.2); k.add(ep);
      const strut = new T.Mesh(new T.BoxGeometry(0.06, 0.32, 0.08), black); strut.position.set(sx * 0.3, 1.0, 1.15); k.add(strut);
    }
    // wheels
    const rimC = c;
    for (const sx of [-1, 1]) {
      const rw = wheel(0.37, 0.4, rimC); rw.position.set(sx * 0.92, 0.37, 0.78); k.add(rw);
      const fw = wheel(0.29, 0.3, rimC); fw.position.set(sx * 0.8, 0.29, -0.98); k.add(fw);
    }
    // driver
    const suit = std('#2b2e3d', 0.6, 0.05);
    const torso = new T.Mesh(new T.CylinderGeometry(0.27, 0.34, 0.55, 18), suit); torso.position.set(0, 0.92, 0.2); torso.rotation.x = -0.15; k.add(torso);
    for (const sx of [-1, 1]) {
      const sh = new T.Mesh(new T.SphereGeometry(0.15, 16, 12), paint); sh.position.set(sx * 0.28, 1.12, 0.18); k.add(sh);
      const arm = new T.Mesh(new T.CylinderGeometry(0.075, 0.075, 0.55, 10), suit);
      arm.position.set(sx * 0.27, 0.98, -0.1); arm.rotation.x = 1.15; arm.rotation.z = sx * -0.25; k.add(arm);
      const glove = new T.Mesh(new T.SphereGeometry(0.08, 12, 8), white); glove.position.set(sx * 0.2, 0.86, -0.36); k.add(glove);
    }
    const wheelSt = new T.Mesh(new T.TorusGeometry(0.17, 0.035, 8, 20), black); wheelSt.position.set(0, 0.86, -0.4); wheelSt.rotation.x = 1.1; k.add(wheelSt);
    const neck = new T.Mesh(new T.CylinderGeometry(0.11, 0.12, 0.14, 12), suit); neck.position.set(0, 1.24, 0.18); k.add(neck);
    const helmet = new T.Mesh(new T.SphereGeometry(0.33, 28, 20), std(c, 0.22, 0.2)); helmet.position.set(0, 1.46, 0.14); helmet.scale.set(1, 0.98, 1.08); k.add(helmet);
    const hStripe = new T.Mesh(new T.TorusGeometry(0.335, 0.045, 8, 28, Math.PI), white);
    hStripe.position.set(0, 1.46, 0.14); hStripe.rotation.y = Math.PI / 2; k.add(hStripe);
    const visor = new T.Mesh(new T.SphereGeometry(0.335, 24, 12, -Math.PI * 0.85, Math.PI * 0.7, Math.PI * 0.32, Math.PI * 0.26),
      std('#10121c', 0.08, 0.6, '#3a5bff', 0.25));
    visor.position.set(0, 1.46, 0.14); visor.scale.set(1.02, 1, 1.1); k.add(visor);
    return k;
  }

  function itemCell(frame) {
    const g = new T.Group();
    const cv = document.createElement('canvas'); cv.width = cv.height = 256;
    const x = cv.getContext('2d');
    const gr = x.createLinearGradient(0, 0, 256, 256);
    gr.addColorStop(0, '#ff4fd8'); gr.addColorStop(0.5, '#ffd23f'); gr.addColorStop(1, '#3df5ff');
    x.fillStyle = gr; x.fillRect(0, 0, 256, 256);
    x.fillStyle = 'rgba(20,10,40,0.82)'; x.fillRect(26, 26, 204, 204);
    x.fillStyle = '#ffffff'; x.font = 'bold 170px DejaVu Sans, sans-serif'; x.textAlign = 'center'; x.textBaseline = 'middle';
    x.fillText('Σ', 128, 136);
    const tex = new T.CanvasTexture(cv); tex.encoding = T.sRGBEncoding;
    const m = new T.MeshStandardMaterial({ map: tex, roughness: 0.3, metalness: 0.1, emissive: col('#ffffff'), emissiveMap: tex, emissiveIntensity: 0.55 });
    const cube = new T.Mesh(new T.BoxGeometry(1, 1, 1), m);
    cube.rotation.set(0.45, frame ? 1.25 : 0.75, 0.2);
    cube.position.y = 0.75;
    g.add(cube);
    return g;
  }

  function floatCube() {
    const g = new T.Group();
    const cv = document.createElement('canvas'); cv.width = cv.height = 256;
    const x = cv.getContext('2d');
    x.fillStyle = '#0f3d2a'; x.fillRect(0, 0, 256, 256);
    x.strokeStyle = '#3dffa0'; x.lineWidth = 6;
    for (let i = 0; i <= 4; i++) { x.beginPath(); x.moveTo(i * 64, 0); x.lineTo(i * 64, 256); x.stroke(); x.beginPath(); x.moveTo(0, i * 64); x.lineTo(256, i * 64); x.stroke(); }
    x.fillStyle = '#c9ffe4'; x.font = 'bold 34px DejaVu Sans Mono, monospace'; x.textAlign = 'center'; x.textBaseline = 'middle';
    const nums = ['42', '7', '=A1', '99', '0.5', '#', '13', 'fx', '3', '256', '1', '64', 'B2', '8', '=', '27'];
    nums.forEach((n, i) => x.fillText(n, (i % 4) * 64 + 32, Math.floor(i / 4) * 64 + 34));
    const tex = new T.CanvasTexture(cv); tex.encoding = T.sRGBEncoding;
    const m = new T.MeshStandardMaterial({ map: tex, roughness: 0.5, emissive: col('#ffffff'), emissiveMap: tex, emissiveIntensity: 0.7 });
    const cube = new T.Mesh(new T.BoxGeometry(1, 1, 1), m);
    cube.rotation.set(0.5, 0.7, 0.15); cube.position.y = 0.8;
    g.add(cube);
    return g;
  }

  function rock(seed) {
    let s = seed;
    const rnd = () => { s = (s * 16807) % 2147483647; return s / 2147483647; };
    const geo = new T.IcosahedronGeometry(0.7, 1);
    const p = geo.attributes.position;
    for (let i = 0; i < p.count; i++) {
      const v = new T.Vector3().fromBufferAttribute(p, i);
      const k = 0.8 + 0.22 * Math.sin(v.x * 5 + seed) * Math.cos(v.y * 4 + seed) + 0.1 * Math.sin(v.z * 9 + v.x * 3);
      v.multiplyScalar(k); p.setXYZ(i, v.x, v.y * 0.8, v.z);
    }
    geo.computeVertexNormals();
    const m = new T.MeshStandardMaterial({ color: col(seed % 2 ? '#7a6a9a' : '#6b5d84'), roughness: 0.95, flatShading: true });
    const g = new T.Group();
    const r = new T.Mesh(geo, m); r.position.y = 0.6; r.rotation.set(rnd(), rnd() * 3, rnd());
    g.add(r);
    return g;
  }

  function lights(scene) {
    scene.add(new T.HemisphereLight(0xb8aaff, 0x1c0f30, 0.7));
    const key = new T.DirectionalLight(0xffffff, 1.9); key.position.set(-3, 6, 5); scene.add(key);
    const rim = new T.DirectionalLight(0x5ef0ff, 1.2); rim.position.set(5, 2.5, -4); scene.add(rim);
    const rim2 = new T.DirectionalLight(0xff5ad8, 0.9); rim2.position.set(-5, 1.5, -3); scene.add(rim2);
  }

  // job: {kind, color, yaw, pitch, ppu (px per unit, final), ss (supersample), span (units), look}
  window.renderJob = function (job) {
    const scene = new T.Scene();
    lights(scene);
    let obj;
    if (job.kind === 'kart') obj = kart(job.color);
    else if (job.kind === 'item') obj = itemCell(job.frame);
    else if (job.kind === 'cube') obj = floatCube();
    else obj = rock(job.seed || 3);
    obj.rotation.y = (job.yaw || 0) * Math.PI / 180;
    scene.add(obj);
    const px = Math.round(job.span * job.ppu * job.ss);
    renderer.setSize(px, px, false);
    const fov = 18;
    const d = job.span / (2 * Math.tan(fov * Math.PI / 360));
    const cam = new T.PerspectiveCamera(fov, 1, 0.1, 100);
    const pitch = job.pitch * Math.PI / 180;
    const look = new T.Vector3(0, job.look, 0);
    cam.position.set(0, look.y + d * Math.sin(pitch), d * Math.cos(pitch));
    cam.lookAt(look);
    cam.updateMatrixWorld();
    renderer.render(scene, cam);
    const a = new T.Vector3(0, 0, 0).project(cam);
    const ex = [-1, 1].map((sx) => {
      const v = new T.Vector3(sx * 0.27, 0.67, 1.52).applyAxisAngle(new T.Vector3(0, 1, 0), obj.rotation.y).project(cam);
      return [(v.x + 1) / 2 * px, (1 - v.y) / 2 * px];
    });
    return { url: renderer.domElement.toDataURL('image/png'), size: px,
      ax: (a.x + 1) / 2 * px, ay: (1 - a.y) / 2 * px, ex };
  };
}

const KARTS = { you: '#2fd36b', pivot: '#ff8a1f', macro: '#9b5cff', vlook: '#18c8ff', sumi: '#ff4f9a', hex: '#ffd21f' };

(async () => {
  const browser = await chromium.launch({ args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader'] });
  const page = await browser.newPage();
  await page.setContent('<html><body style="margin:0;background:transparent"></body></html>');
  await page.addScriptTag({ path: path.resolve(threePath) });
  await page.evaluate(`(${pageMain.toString()})()`);
  const jobs = [];
  const SS = 8;
  // the player: big, seen from behind, 5 steering poses and 3 spin poses
  // (270 degrees is drawn as the 90 degree pose mirrored)
  [-24, -12, 0, 12, 24, 90, 180].forEach((yaw, i) =>
    jobs.push({ name: `p_${i}`, kind: 'kart', color: KARTS.you, yaw: -yaw, pitch: 21, ppu: 20, ss: SS * 1.5, span: 4.2, look: 0.7 }));
  // the other racers: 6 poses each, at three sizes
  for (const [nm, c] of Object.entries(KARTS)) {
    if (nm === 'you') continue;
    // back, steering, side and front; the other steering and side poses are mirrored
    [0, -20, 90, 180].forEach((yaw, i) => {
      [[18, 0], [9, 1], [4.5, 2]].forEach(([ppu, mip]) =>
        jobs.push({ name: `k_${nm}_${i}_${mip}`, kind: 'kart', color: c, yaw: -yaw, pitch: 15, ppu, ss: mip ? SS * 2 : SS, span: 4.2, look: 0.7 }));
    });
  }
  [0, 1].forEach((f) => [[12, 0], [6, 1]].forEach(([ppu, mip]) =>
    jobs.push({ name: `item_${f}_${mip}`, kind: 'item', frame: f, yaw: 0, pitch: 12, ppu, ss: SS * 2, span: 2.0, look: 0.75 })));
  [[16, 0], [8, 1]].forEach(([ppu, mip]) =>
    jobs.push({ name: `cube_${mip}`, kind: 'cube', yaw: 0, pitch: 12, ppu, ss: SS * 2, span: 2.0, look: 0.8 }));
  [3, 8].forEach((seed, j) => [[18, 0], [9, 1]].forEach(([ppu, mip]) =>
    jobs.push({ name: `rock${j}_${mip}`, kind: 'rock', seed, yaw: 0, pitch: 10, ppu, ss: SS * 2, span: 2.0, look: 0.6 })));
  const meta = {};
  for (const j of jobs) {
    const r = await page.evaluate((job) => window.renderJob(job), j);
    fs.writeFileSync(path.join(outDir, j.name + '.png'), Buffer.from(r.url.split(',')[1], 'base64'));
    meta[j.name] = { ss: j.ss, size: r.size, ax: r.ax, ay: r.ay, ex: r.ex };
  }
  fs.writeFileSync(path.join(outDir, 'renders.json'), JSON.stringify(meta, null, 1));
  console.log('rendered', jobs.length, 'sprites to', outDir);
  await browser.close();
})();
