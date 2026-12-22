/**
 * =========================================================================
 * DHALUA BIG BAZAR — HYBRID VIRTUAL TRY-ON STUDIO (V6.2 LAZY-LOADED)
 * Zero impact on homepage load speed: loaded ONLY when user clicks Try-On!
 * - Mode 1: 2D Auto-Fit Studio (100% Free, 100% Real Face, Pose-Assisted,
 *           Touch Drag + Pinch Zoom/Rotate + PNG Save)
 * - Mode 2: AI HD Try-On (Beta) via Hugging Face Spaces Gradio API
 *           (CatVTON / IDM-VTON with graceful busy-queue fallback)
 * =========================================================================
 */
(function () {
  if (window.DBB_TRYON) return;

  const state = {
    product: null,
    userImg: null,
    userBlobUrl: '',
    garmentCanvas: null,
    garmentBlob: null,
    garmentLoadedSku: '',
    aiResultUrl: '',
    viewMode: '2d', // '2d' | 'ai'
    comparingOrig: false,
    tf: { x: 0.5, y: 0.52, scale: 0.58, widthRatio: 1.0, rot: 0, opacity: 0.96 },
    poseLandmarks: null,
    dragging: false,
    pinching: false,
    lastPt: null,
    pinchStartDist: 0,
    pinchStartScale: 0.58,
    pinchStartAngle: 0,
    pinchStartRot: 0,
    poseDetector: null,
    poseLoadTried: false,
    aiBusy: false
  };

  function isEn() {
    return (typeof SITE_LANG !== 'undefined' && SITE_LANG === 'en');
  }

  function txt(bn, en) { return isEn() ? en : bn; }

  function getCategoryKind(p) {
    const c = String((p && p.category) || '').toLowerCase();
    if (['sunglass'].includes(c)) return 'face';
    if (['pant'].includes(c)) return 'lower';
    if (['three-piece', 'saree', 'borka', 'girls wear'].includes(c)) return 'dress';
    if (['shoes'].includes(c)) return 'shoes';
    if (['watch', 'bag', 'cosmetics', 'perfume'].includes(c)) return 'accessory';
    return 'upper';
  }

  function defaultTransformFor(kind) {
    if (kind === 'face')      return { x: 0.5, y: 0.27, scale: 0.28, widthRatio: 1.0, rot: 0, opacity: 0.96 };
    if (kind === 'lower')     return { x: 0.5, y: 0.72, scale: 0.56, widthRatio: 1.0, rot: 0, opacity: 0.96 };
    if (kind === 'dress')     return { x: 0.5, y: 0.56, scale: 0.68, widthRatio: 1.0, rot: 0, opacity: 0.96 };
    if (kind === 'shoes')     return { x: 0.5, y: 0.86, scale: 0.34, widthRatio: 1.0, rot: 0, opacity: 0.96 };
    if (kind === 'accessory') return { x: 0.5, y: 0.60, scale: 0.34, widthRatio: 1.0, rot: 0, opacity: 0.96 };
    return { x: 0.5, y: 0.46, scale: 0.58, widthRatio: 1.0, rot: 0, opacity: 0.96 };
  }

  function injectModalIfNeeded() {
    if (document.getElementById('tryonOverlay')) return;
    const style = document.createElement('style');
    style.id = 'dbbTryonStyles';
    style.textContent = `
      .tryon-sheet { max-width: 520px; width: 100%; max-height: 94vh; overflow-y: auto; background: #FBF8F3; border-radius: 22px 22px 0 0; padding: 14px 15px 22px; box-shadow: 0 -10px 40px rgba(24,10,14,0.28); }
      .tryon-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-bottom: 10px; }
      .tryon-title { margin: 0; font-family: 'Cormorant Garamond','Hind Siliguri',serif; font-size: 21px; font-weight: 700; color: var(--burgundy); }
      .tryon-sub { font-size: 11px; color: var(--muted); }
      .tryon-stage {
        position: relative; width: 100%; aspect-ratio: 3 / 4; max-height: 52vh;
        background: radial-gradient(circle at 50% 35%, #FFFFFF 0%, #EFE9DF 100%);
        border: 1.5px solid rgba(200,162,74,0.45); border-radius: 16px;
        overflow: hidden; display: flex; align-items: center; justify-content: center;
        touch-action: none; user-select: none; margin-bottom: 10px;
      }
      .tryon-stage canvas { width: 100%; height: 100%; display: block; object-fit: contain; }
      .tryon-empty { text-align: center; padding: 20px; max-width: 290px; }
      .tryon-empty-ico { font-size: 38px; margin-bottom: 6px; }
      .tryon-status-pill {
        position: absolute; top: 10px; left: 10px; right: 10px; pointer-events: none;
        display: flex; justify-content: space-between; align-items: center; gap: 6px;
      }
      .tryon-badge {
        background: rgba(34,12,18,0.78); color: #F5F1E8; border: 1px solid rgba(200,162,74,0.65);
        font-size: 10.5px; font-weight: 600; padding: 4px 9px; border-radius: 999px;
        backdrop-filter: blur(4px); pointer-events: auto;
      }
      .tryon-compare-btn {
        position: absolute; bottom: 10px; right: 10px; z-index: 6;
        background: rgba(255,255,255,0.92); color: var(--burgundy); border: 1px solid var(--gold);
        border-radius: 999px; padding: 5px 10px; font-family: inherit; font-size: 11px; font-weight: 700;
        cursor: pointer; box-shadow: 0 4px 12px rgba(0,0,0,0.14);
      }
      .tryon-ai-loader {
        position: absolute; inset: 0; background: rgba(32,12,18,0.82); color: #F5F1E8;
        display: none; flex-direction: column; align-items: center; justify-content: center;
        gap: 10px; padding: 20px; text-align: center; z-index: 10; backdrop-filter: blur(5px);
      }
      .tryon-ai-loader.show { display: flex; }
      .tryon-spin {
        width: 36px; height: 36px; border: 3px solid rgba(200,162,74,0.28);
        border-top-color: var(--gold); border-radius: 50%; animation: dbbSpin 0.85s linear infinite;
      }
      @keyframes dbbSpin { to { transform: rotate(360deg); } }
      .tryon-upload-row { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-bottom: 10px; }
      .tryon-upload-btn {
        display: flex; align-items: center; justify-content: center; gap: 6px;
        padding: 10px 8px; border-radius: 12px; border: 1.5px dashed var(--gold);
        background: #FFFFFF; color: var(--burgundy); font-family: inherit;
        font-size: 12px; font-weight: 700; cursor: pointer; text-align: center;
      }
      .tryon-upload-btn input { display: none; }
      .tryon-mode-bar { display: flex; gap: 6px; margin-bottom: 10px; }
      .tryon-mode-btn {
        flex: 1; padding: 8px 10px; border-radius: 11px; border: 1px solid rgba(106,18,40,0.2);
        background: #FFFFFF; color: var(--muted); font-family: inherit; font-size: 12px;
        font-weight: 700; cursor: pointer;
      }
      .tryon-mode-btn.active { background: var(--burgundy); color: #F5F1E8; border-color: var(--gold); }
      .tryon-sliders {
        background: #FFFFFF; border: 1px solid var(--hairline); border-radius: 14px;
        padding: 10px 12px; margin-bottom: 10px;
      }
      .tryon-sl-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 8px 12px; }
      .tryon-sl-item label {
        display: flex; justify-content: space-between; font-size: 11px; font-weight: 700;
        color: var(--burgundy); margin-bottom: 2px;
      }
      .tryon-sl-item input[type=range] { width: 100%; accent-color: var(--burgundy); margin: 0; }
      .tryon-tool-row { display: flex; gap: 6px; margin-top: 8px; flex-wrap: wrap; }
      .tryon-mini-btn {
        flex: 1; min-width: 82px; padding: 7px 8px; border-radius: 9px;
        border: 1px solid rgba(106,18,40,0.22); background: #FAF7F0; color: var(--burgundy);
        font-family: inherit; font-size: 11.5px; font-weight: 700; cursor: pointer;
      }
      .tryon-ai-box {
        background: linear-gradient(135deg, #2C0B15 0%, #4A1221 100%);
        color: #F5F1E8; border: 1.5px solid var(--gold); border-radius: 14px;
        padding: 11px 12px; margin-bottom: 10px; display: none;
      }
      .tryon-ai-box.show { display: block; }
      .tryon-ai-run {
        width: 100%; padding: 10px; border-radius: 11px; border: 1px solid var(--gold);
        background: linear-gradient(90deg, #C8A24A, #E6C87A); color: #2B0912;
        font-family: inherit; font-size: 13px; font-weight: 700; cursor: pointer; margin-top: 7px;
      }
      .tryon-ai-run:disabled { opacity: 0.6; cursor: not-allowed; }
      .tryon-ai-img { width: 100%; height: 100%; object-fit: contain; display: none; background: #FFFFFF; }
    `;
    document.head.appendChild(style);

    const ov = document.createElement('div');
    ov.className = 'sheet-overlay';
    ov.id = 'tryonOverlay';
    ov.onclick = (e) => { if (e.target === ov) closeTryon(); };
    ov.innerHTML = `
      <div class="tryon-sheet" id="tryonSheet">
        <div class="tryon-head">
          <div>
            <h3 class="tryon-title" id="tryonTitle">✨ ভার্চুয়াল ট্রাই-অন স্টুডিও</h3>
            <div class="tryon-sub" id="tryonSub">১০০% আসল মুখ অক্ষত রেখে পোশাক মানিয়ে দেখুন</div>
          </div>
          <button class="circle-ghost" onclick="window.DBB_TRYON.close()">✕</button>
        </div>

        <div class="tryon-upload-row">
          <label class="tryon-upload-btn">
            <span>🖼️ <span id="tryonGalLbl">গ্যালারি থেকে ছবি</span></span>
            <input type="file" accept="image/*" id="tryonFileGallery" />
          </label>
          <label class="tryon-upload-btn">
            <span>📸 <span id="tryonCamLbl">ক্যামেরা দিয়ে তুলুন</span></span>
            <input type="file" accept="image/*" capture="user" id="tryonFileCamera" />
          </label>
        </div>

        <div class="tryon-mode-bar" id="tryonModeBar" style="display:none;">
          <button class="tryon-mode-btn active" id="tryonMode2D" onclick="window.DBB_TRYON.setMode('2d')">⚡ 2D অটো-ফিট</button>
          <button class="tryon-mode-btn" id="tryonModeAI" onclick="window.DBB_TRYON.setMode('ai')">🤖 AI HD রেজাল্ট</button>
        </div>

        <div class="tryon-stage" id="tryonStage">
          <div class="tryon-empty" id="tryonEmpty">
            <div class="tryon-empty-ico">🪞</div>
            <strong style="color:var(--burgundy);font-size:14px;display:block;margin-bottom:4px;" id="tryonEmptyTitle">আপনার একটি সোজা দাঁড়ানো ছবি দিন</strong>
            <div style="font-size:11.5px;color:var(--muted);line-height:1.45;" id="tryonEmptySub">ভালো আলোর মধ্যে তোলা ছবি দিলে পোশাকটি আপনার শরীরে নিখুঁতভাবে বসে যাবে। ছবিটি আপনার ফোনেই প্রসেস হয়।</div>
          </div>
          <canvas id="tryonCanvas" style="display:none;"></canvas>
          <img id="tryonAiImg" class="tryon-ai-img" alt="AI HD Try-On Preview" />

          <div class="tryon-status-pill">
            <span class="tryon-badge" id="tryonProdBadge">Loading...</span>
            <span class="tryon-badge" id="tryonFitBadge" style="display:none;">✨ Auto-Fit</span>
          </div>

          <button class="tryon-compare-btn" id="tryonCompareBtn" style="display:none;">👁️ আসল ছবি</button>

          <div class="tryon-ai-loader" id="tryonAiLoader">
            <div class="tryon-spin"></div>
            <div style="font-size:13px;font-weight:700;" id="tryonAiStatusTxt">AI প্রসেস হচ্ছে...</div>
            <div style="font-size:11px;color:#E5C983;">ফ্রি AI সার্ভারে ৩০–৬০ সেকেন্ড লাগতে পারে</div>
          </div>
        </div>

        <div class="tryon-sliders" id="tryonControls" style="display:none;">
          <div class="tryon-sl-grid">
            <div class="tryon-sl-item">
              <label><span>সাইজ (Scale)</span><span id="slScaleVal">58%</span></label>
              <input type="range" id="slScale" min="18" max="125" value="58" />
            </div>
            <div class="tryon-sl-item">
              <label><span>প্রস্থ (Width)</span><span id="slWidthVal">100%</span></label>
              <input type="range" id="slWidth" min="65" max="140" value="100" />
            </div>
            <div class="tryon-sl-item">
              <label><span>ঘোরানো (Rotate)</span><span id="slRotVal">0°</span></label>
              <input type="range" id="slRot" min="-35" max="35" value="0" />
            </div>
            <div class="tryon-sl-item">
              <label><span>স্বচ্ছতা (Blend)</span><span id="slOpVal">96%</span></label>
              <input type="range" id="slOp" min="55" max="100" value="96" />
            </div>
          </div>
          <div class="tryon-tool-row">
            <button class="tryon-mini-btn" onclick="window.DBB_TRYON.autoFit()">✨ অটো-ফিট</button>
            <button class="tryon-mini-btn" onclick="window.DBB_TRYON.resetFit()">🔄 রিসেট</button>
            <button class="tryon-mini-btn" onclick="window.DBB_TRYON.savePng()">📥 সেভ (PNG)</button>
          </div>
        </div>

        <div class="tryon-ai-box" id="tryonAiBox">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
            <strong style="font-size:12.5px;color:#F3E9D2;">🤖 AI HD Try-On (Beta)</strong>
            <span style="font-size:10px;background:rgba(200,162,74,0.22);border:1px solid var(--gold);padding:2px 7px;border-radius:999px;">CatVTON / IDM-VTON</span>
          </div>
          <div style="font-size:11px;color:#EEDDC0;margin-top:3px;line-height:1.4;" id="tryonAiHint">
            আসল কাপড়ের ভাঁজ ও ছায়াসহ ফটোরিয়েলিস্টিক প্রিভিউ দেখতে চাপুন (ফ্রি AI সার্ভার ব্যস্ত থাকলে 2D অটো-ফিট সবসময় চালু থাকবে)।
          </div>
          <button class="tryon-ai-run" id="tryonAiRunBtn" onclick="window.DBB_TRYON.runAiHd()">✨ AI HD ট্রাই-অন জেনারেট করুন</button>
        </div>

        <div class="cta-pair">
          <button class="burgundy-cta" onclick="window.DBB_TRYON.addToBag()">🛍️ ব্যাগে রাখুন</button>
          <button class="wa-cta" id="tryonWaBtn" onclick="window.DBB_TRYON.orderWa()">💬 Order in WhatsApp</button>
        </div>
      </div>
    `;
    document.body.appendChild(ov);
    bindTryonEvents();
  }

  function bindTryonEvents() {
    document.getElementById('tryonFileGallery').addEventListener('change', onUserPhotoPicked);
    document.getElementById('tryonFileCamera').addEventListener('change', onUserPhotoPicked);

    const syncSlidersToState = () => {
      state.tf.scale = Number(document.getElementById('slScale').value) / 100;
      state.tf.widthRatio = Number(document.getElementById('slWidth').value) / 100;
      state.tf.rot = Number(document.getElementById('slRot').value);
      state.tf.opacity = Number(document.getElementById('slOp').value) / 100;
      updateSliderLabels();
      draw2D();
    };
    ['slScale', 'slWidth', 'slRot', 'slOp'].forEach(id => {
      document.getElementById(id).addEventListener('input', syncSlidersToState);
    });

    const cmpBtn = document.getElementById('tryonCompareBtn');
    const setCmp = (on) => { state.comparingOrig = on; draw2D(); };
    cmpBtn.addEventListener('pointerdown', (e) => { e.stopPropagation(); setCmp(true); });
    ['pointerup', 'pointerleave', 'pointercancel'].forEach(ev => cmpBtn.addEventListener(ev, () => setCmp(false)));

    // Touch Drag + Two-Finger Pinch Zoom & Rotate directly on Canvas
    const cv = document.getElementById('tryonCanvas');
    cv.addEventListener('touchstart', (e) => {
      if (!state.userImg || state.viewMode !== '2d') return;
      if (e.touches.length === 1) {
        state.dragging = true; state.pinching = false;
        state.lastPt = { x: e.touches[0].clientX, y: e.touches[0].clientY };
      } else if (e.touches.length === 2) {
        state.dragging = false; state.pinching = true;
        const dx = e.touches[1].clientX - e.touches[0].clientX;
        const dy = e.touches[1].clientY - e.touches[0].clientY;
        state.pinchStartDist = Math.hypot(dx, dy) || 1;
        state.pinchStartScale = state.tf.scale;
        state.pinchStartAngle = Math.atan2(dy, dx) * 180 / Math.PI;
        state.pinchStartRot = state.tf.rot;
      }
    }, { passive: true });

    cv.addEventListener('touchmove', (e) => {
      if (!state.userImg || state.viewMode !== '2d') return;
      const rect = cv.getBoundingClientRect();
      if (state.dragging && e.touches.length === 1 && state.lastPt) {
        const nx = e.touches[0].clientX, ny = e.touches[0].clientY;
        state.tf.x = Math.max(0.05, Math.min(0.95, state.tf.x + (nx - state.lastPt.x) / rect.width));
        state.tf.y = Math.max(0.05, Math.min(0.95, state.tf.y + (ny - state.lastPt.y) / rect.height));
        state.lastPt = { x: nx, y: ny };
        draw2D();
      } else if (state.pinching && e.touches.length === 2) {
        const dx = e.touches[1].clientX - e.touches[0].clientX;
        const dy = e.touches[1].clientY - e.touches[0].clientY;
        const dist = Math.hypot(dx, dy) || 1;
        const ang = Math.atan2(dy, dx) * 180 / Math.PI;
        state.tf.scale = Math.max(0.18, Math.min(1.25, state.pinchStartScale * (dist / state.pinchStartDist)));
        state.tf.rot = Math.max(-35, Math.min(35, Math.round(state.pinchStartRot + (ang - state.pinchStartAngle))));
        pushStateToSliders();
        draw2D();
      }
    }, { passive: true });

    cv.addEventListener('touchend', () => { state.dragging = false; state.pinching = false; });

    // Desktop Mouse Drag Support
    cv.addEventListener('mousedown', (e) => {
      if (!state.userImg || state.viewMode !== '2d') return;
      state.dragging = true; state.lastPt = { x: e.clientX, y: e.clientY };
    });
    window.addEventListener('mousemove', (e) => {
      if (!state.dragging || !state.lastPt) return;
      const rect = cv.getBoundingClientRect();
      state.tf.x = Math.max(0.05, Math.min(0.95, state.tf.x + (e.clientX - state.lastPt.x) / rect.width));
      state.tf.y = Math.max(0.05, Math.min(0.95, state.tf.y + (e.clientY - state.lastPt.y) / rect.height));
      state.lastPt = { x: e.clientX, y: e.clientY };
      draw2D();
    });
    window.addEventListener('mouseup', () => { state.dragging = false; });
  }

  function updateSliderLabels() {
    document.getElementById('slScaleVal').textContent = Math.round(state.tf.scale * 100) + '%';
    document.getElementById('slWidthVal').textContent = Math.round(state.tf.widthRatio * 100) + '%';
    document.getElementById('slRotVal').textContent = Math.round(state.tf.rot) + '°';
    document.getElementById('slOpVal').textContent = Math.round(state.tf.opacity * 100) + '%';
  }

  function pushStateToSliders() {
    document.getElementById('slScale').value = Math.round(state.tf.scale * 100);
    document.getElementById('slWidth').value = Math.round(state.tf.widthRatio * 100);
    document.getElementById('slRot').value = Math.round(state.tf.rot);
    document.getElementById('slOp').value = Math.round(state.tf.opacity * 100);
    updateSliderLabels();
  }

  // Clean white background + quadrant crop + tight trim on garment image so it drapes without white box
  function prepareCleanGarmentCanvas(img, quad) {
    let sx = 0, sy = 0, sw = img.width, sh = img.height;
    if (quad) {
      const mw = Math.floor(img.width / 2), mh = Math.floor(img.height / 2);
      const mx = Math.max(4, Math.floor(mw * 0.025)), my = Math.max(4, Math.floor(mh * 0.025));
      if (quad === 'tl') { sx = mx; sy = my; sw = mw - mx * 2; sh = mh - my * 2; }
      else if (quad === 'tr') { sx = mw + mx; sy = my; sw = mw - mx * 2; sh = mh - my * 2; }
      else if (quad === 'bl') { sx = mx; sy = mh + my; sw = mw - mx * 2; sh = mh - my * 2; }
      else if (quad === 'br') { sx = mw + mx; sy = mh + my; sw = mw - mx * 2; sh = mh - my * 2; }
    }
    const maxD = 760;
    let dw = sw, dh = sh;
    if (dw > maxD || dh > maxD) {
      const r = Math.min(maxD / dw, maxD / dh);
      dw = Math.round(dw * r); dh = Math.round(dh * r);
    }
    const cv = document.createElement('canvas');
    cv.width = dw; cv.height = dh;
    const ctx = cv.getContext('2d');
    ctx.drawImage(img, sx, sy, sw, sh, 0, 0, dw, dh);

    const imData = ctx.getImageData(0, 0, dw, dh);
    const d = imData.data;

    // Check if corners are opaque white (if already transparent WebP, skip flood-fill!)
    const cornerOpaque = (d[3] > 200 && d[0] > 220 && d[1] > 220 && d[2] > 220);
    if (cornerOpaque) {
      const vis = new Uint8Array(dw * dh);
      const stack = [];
      for (let x = 0; x < dw; x++) { stack.push(x, (dh - 1) * dw + x); }
      for (let y = 0; y < dh; y++) { stack.push(y * dw, y * dw + dw - 1); }
      while (stack.length) {
        const pos = stack.pop();
        if (vis[pos]) continue;
        const p4 = pos * 4;
        if (!(d[p4] > 226 && d[p4+1] > 226 && d[p4+2] > 226)) continue;
        vis[pos] = 1; d[p4 + 3] = 0;
        const x = pos % dw, y = (pos / dw) | 0;
        if (x > 0 && !vis[pos - 1]) stack.push(pos - 1);
        if (x < dw - 1 && !vis[pos + 1]) stack.push(pos + 1);
        if (y > 0 && !vis[pos - dw]) stack.push(pos - dw);
        if (y < dh - 1 && !vis[pos + dw]) stack.push(pos + dw);
      }
      ctx.putImageData(imData, 0, 0);
    }

    // Tight crop transparent borders
    let minX = dw, minY = dh, maxX = -1, maxY = -1;
    for (let y = 0; y < dh; y++) {
      for (let x = 0; x < dw; x++) {
        if (d[(y * dw + x) * 4 + 3] > 25) {
          if (x < minX) minX = x; if (x > maxX) maxX = x;
          if (y < minY) minY = y; if (y > maxY) maxY = y;
        }
      }
    }
    if (maxX > minX + 16 && maxY > minY + 16) {
      const cw = maxX - minX + 1, ch = maxY - minY + 1;
      const out = document.createElement('canvas');
      out.width = cw; out.height = ch;
      out.getContext('2d').drawImage(cv, minX, minY, cw, ch, 0, 0, cw, ch);
      return out;
    }
    return cv;
  }

  async function loadGarmentForProduct(p) {
    const badge = document.getElementById('tryonProdBadge');
    badge.textContent = txt('⏳ পোশাক লোড হচ্ছে...', '⏳ Loading garment...');
    if (state.garmentLoadedSku === p.sku && state.garmentCanvas) {
      badge.textContent = p.name.slice(0, 26);
      draw2D();
      return;
    }
    state.garmentCanvas = null;
    state.garmentBlob = null;

    try {
      const res = await (await fetch(`${window.DBB_CONFIG.APPS_SCRIPT_URL}?action=getTryonGarment&sku=${encodeURIComponent(p.sku)}&slot=main`)).json();
      if (res && res.ok && res.dataUrl) {
        await new Promise((resolve) => {
          const im = new Image();
          im.onload = () => {
            state.garmentCanvas = prepareCleanGarmentCanvas(im, res.quad || '');
            state.garmentLoadedSku = p.sku;
            state.garmentCanvas.toBlob(b => { state.garmentBlob = b; resolve(); }, 'image/png');
          };
          im.onerror = () => resolve();
          im.src = res.dataUrl;
        });
      }
    } catch (e) {
      console.warn('Garment CORS proxy error:', e);
    }

    badge.textContent = p.name.slice(0, 26);
    if (!state.garmentCanvas && typeof showToast === 'function') {
      showToast(txt('⚠️ এই পণ্যের ছবি লোড করা যায়নি', '⚠️ Could not load garment image'));
    }
    draw2D();
  }

  // Lazy-load MediaPipe PoseLandmarker from CDN with 4s safety timeout (never stalls!)
  async function tryDetectPose(imgEl) {
    state.poseLandmarks = null;
    const fitBadge = document.getElementById('tryonFitBadge');
    fitBadge.style.display = 'inline-block';
    fitBadge.textContent = txt('✨ শরীরের মাপ চেক হচ্ছে...', '✨ Detecting pose...');

    try {
      if (!state.poseDetector && !state.poseLoadTried) {
        state.poseLoadTried = true;
        const loadTask = (async () => {
          const vision = await import('https://cdn.jsdelivr.net/npm/@mediapipe/tasks-vision@0.10.14/vision_bundle.mjs');
          const fileset = await vision.FilesetResolver.forVisionTasks('https://cdn.jsdelivr.net/npm/@mediapipe/tasks-vision@0.10.14/wasm');
          return await vision.PoseLandmarker.createFromOptions(fileset, {
            baseOptions: {
              modelAssetPath: 'https://storage.googleapis.com/mediapipe-models/pose_landmarker/pose_landmarker_lite/float16/1/pose_landmarker_lite.task'
            },
            runningMode: 'IMAGE',
            numPoses: 1
          });
        })();
        const timeout = new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), 4500));
        state.poseDetector = await Promise.race([loadTask, timeout]);
      }

      if (state.poseDetector) {
        const res = state.poseDetector.detect(imgEl);
        if (res && res.landmarks && res.landmarks[0]) {
          state.poseLandmarks = res.landmarks[0];
          fitBadge.textContent = txt('✨ অটো-ফিট সম্পন্ন (AI Pose)', '✨ AI Pose Auto-Fit');
          return true;
        }
      }
    } catch (e) {
      console.info('Pose CDN fallback to smart manual fit:', e.message);
    }

    fitBadge.textContent = txt('✨ স্মার্ট ফিট (টেনে অ্যাডজাস্ট করুন)', '✨ Smart Fit (Drag to adjust)');
    return false;
  }

  function applyAutoFit() {
    const kind = getCategoryKind(state.product);
    const lm = state.poseLandmarks;
    const gRatio = state.garmentCanvas ? (state.garmentCanvas.width / Math.max(1, state.garmentCanvas.height)) : 0.78;
    const imgRatio = state.userImg ? (state.userImg.width / Math.max(1, state.userImg.height)) : 0.75;

    if (lm && lm.length >= 25) {
      // MediaPipe Pose landmarks: 2=left eye, 5=right eye, 11=left shoulder, 12=right shoulder, 23=left hip, 24=right hip
      const lSh = lm[11], rSh = lm[12], lHip = lm[23], rHip = lm[24], lEye = lm[2], rEye = lm[5];
      if (kind === 'face' && lEye && rEye) {
        const cx = (lEye.x + rEye.x) / 2, cy = (lEye.y + rEye.y) / 2;
        const eyeDist = Math.hypot((lEye.x - rEye.x) * imgRatio, lEye.y - rEye.y);
        const angle = Math.atan2(lEye.y - rEye.y, (lEye.x - rEye.x) * imgRatio) * 180 / Math.PI;
        state.tf = {
          x: cx, y: cy,
          scale: Math.max(0.18, Math.min(0.65, eyeDist * 2.55)),
          widthRatio: 1.0,
          rot: Math.max(-25, Math.min(25, Math.round(angle))),
          opacity: 0.96
        };
      } else if (lSh && rSh && lHip && rHip) {
        const shCx = (lSh.x + rSh.x) / 2, shCy = (lSh.y + rSh.y) / 2;
        const hipCx = (lHip.x + rHip.x) / 2, hipCy = (lHip.y + rHip.y) / 2;
        const shW = Math.hypot((lSh.x - rSh.x) * imgRatio, lSh.y - rSh.y);
        const torsoH = Math.max(0.15, Math.abs(hipCy - shCy));
        const angle = Math.atan2(lSh.y - rSh.y, (lSh.x - rSh.x) * imgRatio) * 180 / Math.PI;

        if (kind === 'lower') {
          const targetH = Math.max(0.32, torsoH * 1.45);
          state.tf = {
            x: hipCx, y: Math.min(0.86, hipCy + targetH * 0.42),
            scale: Math.max(0.32, Math.min(0.95, targetH * gRatio * 1.15)),
            widthRatio: 1.0, rot: 0, opacity: 0.96
          };
        } else if (kind === 'dress') {
          const targetW = Math.max(0.38, shW * 1.95);
          state.tf = {
            x: (shCx + hipCx) / 2, y: Math.min(0.76, shCy + torsoH * 0.92),
            scale: Math.max(0.42, Math.min(1.05, targetW)),
            widthRatio: 1.0, rot: Math.max(-18, Math.min(18, Math.round(angle * 0.6))), opacity: 0.96
          };
        } else {
          // Upper garment (Shirt, Panjabi, T-Shirt, Kurti, Blazer)
          const targetW = Math.max(0.34, shW * 1.88);
          state.tf = {
            x: (shCx + hipCx) / 2, y: shCy + torsoH * 0.56,
            scale: Math.max(0.32, Math.min(0.95, targetW)),
            widthRatio: 1.0, rot: Math.max(-18, Math.min(18, Math.round(angle * 0.6))), opacity: 0.96
          };
        }
      } else {
        state.tf = defaultTransformFor(kind);
      }
    } else {
      state.tf = defaultTransformFor(kind);
    }
    pushStateToSliders();
    draw2D();
  }

  function onUserPhotoPicked(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      const im = new Image();
      im.onload = async () => {
        // Resize cleanly up to 1024px so mobile canvas & AI upload stay fast
        const maxD = 1024;
        let w = im.width, h = im.height;
        if (w > maxD || h > maxD) {
          const r = Math.min(maxD / w, maxD / h);
          w = Math.round(w * r); h = Math.round(h * r);
        }
        const tmp = document.createElement('canvas');
        tmp.width = w; tmp.height = h;
        tmp.getContext('2d').drawImage(im, 0, 0, w, h);
        const normImg = new Image();
        normImg.onload = async () => {
          state.userImg = normImg;
          state.aiResultUrl = '';
          state.viewMode = '2d';
          document.getElementById('tryonEmpty').style.display = 'none';
          document.getElementById('tryonCanvas').style.display = 'block';
          document.getElementById('tryonAiImg').style.display = 'none';
          document.getElementById('tryonModeBar').style.display = 'none';
          document.getElementById('tryonCompareBtn').style.display = 'inline-block';
          if (STORE_CONTROLS.enableTryon2D) {
            document.getElementById('tryonControls').style.display = 'block';
          }
          if (STORE_CONTROLS.enableTryonAI) {
            document.getElementById('tryonAiBox').classList.add('show');
          }
          await tryDetectPose(normImg);
          applyAutoFit();
        };
        normImg.src = tmp.toDataURL('image/jpeg', 0.90);
      };
      im.src = ev.target.result;
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  }

  function draw2D(exportCanvas) {
    const cv = exportCanvas || document.getElementById('tryonCanvas');
    if (!cv || !state.userImg) return;
    const W = state.userImg.width, H = state.userImg.height;
    if (cv.width !== W || cv.height !== H) { cv.width = W; cv.height = H; }
    const ctx = cv.getContext('2d');
    ctx.clearRect(0, 0, W, H);
    ctx.drawImage(state.userImg, 0, 0, W, H);

    if (!state.comparingOrig && state.garmentCanvas) {
      const gw = state.garmentCanvas.width, gh = state.garmentCanvas.height;
      const drawW = W * state.tf.scale * state.tf.widthRatio;
      const drawH = (W * state.tf.scale) * (gh / Math.max(1, gw));
      const cx = W * state.tf.x;
      const cy = H * state.tf.y;

      ctx.save();
      ctx.translate(cx, cy);
      ctx.rotate((state.tf.rot * Math.PI) / 180);
      ctx.globalAlpha = state.tf.opacity;
      ctx.shadowColor = 'rgba(20, 10, 10, 0.22)';
      ctx.shadowBlur = Math.max(8, W * 0.018);
      ctx.shadowOffsetY = Math.max(4, H * 0.008);
      ctx.drawImage(state.garmentCanvas, -drawW / 2, -drawH / 2, drawW, drawH);
      ctx.restore();
    }

    // Subtle luxury brand watermark only on exported PNG
    if (exportCanvas && state.product) {
      const barH = Math.max(44, Math.round(H * 0.065));
      ctx.fillStyle = 'rgba(74, 18, 33, 0.88)';
      ctx.fillRect(0, H - barH, W, barH);
      ctx.fillStyle = '#F3E9D2';
      ctx.font = `bold ${Math.max(15, Math.round(barH * 0.40))}px Georgia, serif`;
      ctx.textAlign = 'left';
      ctx.fillText(`DHALUA BIG BAZAR  •  ${state.product.sku}`, 16, H - Math.round(barH * 0.34));
      ctx.textAlign = 'right';
      ctx.fillStyle = '#E6C87A';
      ctx.fillText(`৳${Number(state.product.price || 0).toLocaleString()}`, W - 16, H - Math.round(barH * 0.34));
    }
  }

  function setMode(mode) {
    state.viewMode = mode;
    document.getElementById('tryonMode2D').classList.toggle('active', mode === '2d');
    document.getElementById('tryonModeAI').classList.toggle('active', mode === 'ai');
    const cv = document.getElementById('tryonCanvas');
    const aiIm = document.getElementById('tryonAiImg');
    const ctl = document.getElementById('tryonControls');
    const cmp = document.getElementById('tryonCompareBtn');
    if (mode === 'ai' && state.aiResultUrl) {
      cv.style.display = 'none';
      aiIm.src = state.aiResultUrl;
      aiIm.style.display = 'block';
      ctl.style.display = 'none';
      cmp.style.display = 'none';
    } else {
      aiIm.style.display = 'none';
      cv.style.display = 'block';
      if (STORE_CONTROLS.enableTryon2D) ctl.style.display = 'block';
      cmp.style.display = 'inline-block';
      draw2D();
    }
  }

  async function dataUrlToBlob(dataUrl) {
    const r = await fetch(dataUrl);
    return await r.blob();
  }

  async function runAiHd() {
    if (state.aiBusy) return;
    if (!state.userImg) return showToast(txt('আগে আপনার একটি ছবি দিন', 'Please upload your photo first'));
    if (!state.garmentBlob) return showToast(txt('পোশাকের ছবি এখনো লোড হয়নি', 'Garment image not ready yet'));

    state.aiBusy = true;
    const btn = document.getElementById('tryonAiRunBtn');
    const loader = document.getElementById('tryonAiLoader');
    const stTxt = document.getElementById('tryonAiStatusTxt');
    btn.disabled = true;
    loader.classList.add('show');
    stTxt.textContent = txt('🤖 AI HD সার্ভারে কানেক্ট হচ্ছে...', '🤖 Connecting to AI HD server...');

    try {
      const { Client } = await import('https://cdn.jsdelivr.net/npm/@gradio/client@1.6.4/dist/index.min.js');
      const personBlob = await dataUrlToBlob(state.userImg.src);
      const kind = getCategoryKind(state.product);
      const idmDesc = `${state.product.name || state.product.category} (${state.product.fabric || 'luxury fabric'})`;
      const catvtonType = kind === 'lower' ? 'lower' : (kind === 'dress' ? 'overall' : 'upper');

      const preferred = (STORE_CONTROLS && STORE_CONTROLS.tryonAiSpace) || 'yisol/IDM-VTON';
      const spacesToTry = [preferred, preferred === 'yisol/IDM-VTON' ? 'zhengchong/CatVTON' : 'yisol/IDM-VTON'];
      let outUrl = '';

      for (const spaceId of spacesToTry) {
        try {
          stTxt.textContent = txt(`✨ ${spaceId} প্রসেস করছে...`, `✨ Rendering on ${spaceId}...`);
          const job = (async () => {
            const app = await Client.connect(spaceId);
            if (spaceId.toLowerCase().includes('catvton')) {
              return await app.predict('/submit_function', [
                { background: personBlob, layers: [], composite: null },
                state.garmentBlob,
                catvtonType,
                30, 2.5, 42
              ]);
            } else {
              return await app.predict('/tryon', [
                { background: personBlob, layers: [], composite: null },
                state.garmentBlob,
                idmDesc,
                true, true, 25, 42
              ]);
            }
          })();
          const timeout = new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), 62000));
          const res = await Promise.race([job, timeout]);
          const first = res && res.data && res.data[0];
          const url = typeof first === 'string' ? first : (first && (first.url || first.path));
          if (url) { outUrl = url; break; }
        } catch (err) {
          console.warn(`AI Space ${spaceId} busy/failed:`, err.message);
        }
      }

      if (outUrl) {
        state.aiResultUrl = outUrl;
        document.getElementById('tryonModeBar').style.display = 'flex';
        setMode('ai');
        if (typeof showToast === 'function') showToast(txt('✅ AI HD ট্রাই-অন সম্পন্ন হয়েছে!', '✅ AI HD Try-On ready!'));
      } else {
        if (typeof showToast === 'function') {
          showToast(txt('⏳ ফ্রি AI সার্ভার এখন ব্যস্ত — 2D অটো-ফিট ব্যবহার করুন', '⏳ Free AI server busy — using 2D Auto-Fit'));
        }
      }
    } catch (e) {
      if (typeof showToast === 'function') {
        showToast(txt('⏳ ফ্রি AI সার্ভার এখন ব্যস্ত — 2D অটো-ফিট চালু আছে', '⏳ Free AI server busy — 2D Auto-Fit ready'));
      }
    } finally {
      state.aiBusy = false;
      btn.disabled = false;
      loader.classList.remove('show');
    }
  }

  function savePng() {
    if (state.viewMode === 'ai' && state.aiResultUrl) {
      const a = document.createElement('a');
      a.href = state.aiResultUrl;
      a.target = '_blank';
      a.download = `DHALUA-AI-TryOn-${state.product ? state.product.sku : 'Look'}.png`;
      a.click();
      if (typeof showToast === 'function') showToast(txt('📥 AI HD ছবি ওপেন/সেভ হয়েছে!', '📥 AI HD image saved!'));
      return;
    }
    if (!state.userImg) return;
    const out = document.createElement('canvas');
    draw2D(out);
    const a = document.createElement('a');
    a.download = `DHALUA-TryOn-${state.product ? state.product.sku : 'Look'}.png`;
    a.href = out.toDataURL('image/png');
    a.click();
    if (typeof showToast === 'function') showToast(txt('📥 ট্রাই-অন প্রিভিউ PNG সেভ হয়েছে!', '📥 Try-On preview saved as PNG!'));
  }

  function openTryon(product) {
    if (!product) return;
    injectModalIfNeeded();
    state.product = product;
    state.aiResultUrl = '';
    state.viewMode = '2d';

    // Update i18n text
    document.getElementById('tryonTitle').textContent = txt('✨ ভার্চুয়াল ট্রাই-অন স্টুডিও', '✨ Virtual Try-On Studio');
    document.getElementById('tryonSub').textContent = txt('১০০% আসল মুখ অক্ষত রেখে পোশাক মানিয়ে দেখুন', 'Preview with 100% original face intact');
    document.getElementById('tryonGalLbl').textContent = txt('গ্যালারি থেকে ছবি', 'Upload Photo');
    document.getElementById('tryonCamLbl').textContent = txt('ক্যামেরা দিয়ে তুলুন', 'Take Photo');
    document.getElementById('tryonWaBtn').style.display = STORE_CONTROLS.enableWaOrder ? 'flex' : 'none';
    document.getElementById('tryonModeBar').style.display = 'none';
    document.getElementById('tryonAiImg').style.display = 'none';
    document.getElementById('tryonAiBox').classList.toggle('show', !!(STORE_CONTROLS.enableTryonAI && state.userImg));

    if (state.userImg) {
      document.getElementById('tryonEmpty').style.display = 'none';
      document.getElementById('tryonCanvas').style.display = 'block';
      document.getElementById('tryonCompareBtn').style.display = 'inline-block';
      document.getElementById('tryonControls').style.display = STORE_CONTROLS.enableTryon2D ? 'block' : 'none';
    } else {
      document.getElementById('tryonEmpty').style.display = 'block';
      document.getElementById('tryonCanvas').style.display = 'none';
      document.getElementById('tryonCompareBtn').style.display = 'none';
      document.getElementById('tryonControls').style.display = 'none';
    }

    document.getElementById('tryonOverlay').classList.add('open');
    loadGarmentForProduct(product).then(() => {
      if (state.userImg) applyAutoFit();
    });
  }

  function closeTryon() {
    const ov = document.getElementById('tryonOverlay');
    if (ov) ov.classList.remove('open');
  }

  window.DBB_TRYON = {
    open: openTryon,
    close: closeTryon,
    autoFit: applyAutoFit,
    resetFit: () => { state.tf = defaultTransformFor(getCategoryKind(state.product)); pushStateToSliders(); draw2D(); },
    savePng: savePng,
    setMode: setMode,
    runAiHd: runAiHd,
    addToBag: () => {
      if (!state.product) return;
      closeTryon();
      if (typeof triggerOrigamiPack === 'function') triggerOrigamiPack();
    },
    orderWa: () => {
      if (!state.product) return;
      if (typeof instantOrderInWhatsApp === 'function') instantOrderInWhatsApp();
    }
  };
})();
