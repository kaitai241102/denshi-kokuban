// 写真（カメラ映像または保存した写真）の上に黒板を重ね、指で移動・拡大縮小させる部品。
// 黒板の位置は写真に対する比率 rect = { x, y, w }（左上の位置と幅。0〜1）で持つ。
// 高さは黒板の縦横比から決まる。写真は枠いっぱいに縦横比を保って表示する（はみ出し・切り取りなし）ので、
// この比率をそのまま元写真の画素に掛ければ、画面で見た位置・大きさと合成画像が一致する。
import { h } from './ui.js';
import { paintBoardCanvas } from './board.js';

const clampNum = (v, lo, hi) => Math.min(hi, Math.max(lo, v));
// 写真の周りの余白（px）。右下の丸の当たりの範囲（48px 角）のうち、写真の外側に 16px 分を残す
const PAD = 16;

export class BoardPlacer {
  /**
   * @param stage  表示領域の要素（大きさは CSS で決める）
   * @param media  video または img 要素
   * @param opts   { getSize: () => ({ w, h }) 写真の画素数, onChange: (rect) => void, rectMemory: 'キー'（縦横別に位置を覚える） }
   */
  constructor(stage, media, opts) {
    this.stage = stage;
    this.media = media;
    this.opts = opts;
    this.frame = h('div', { class: 'pl-frame' });
    this.canvas = h('canvas', { class: 'pl-canvas' });
    this.handle = h('div', { class: 'pl-handle', 'aria-label': '大きさを変える', title: '大きさを変える' });
    this.board = h('div', { class: 'pl-board' }, this.canvas, this.handle);
    media.classList.add('pl-media');
    this.frame.append(media, this.board);
    stage.append(this.frame);

    this.type = null;
    this.data = null;
    this.rect = null;
    this.mw = 0;
    this.mh = 0;
    this.fw = 0;
    this.fh = 0;
    this.drawnW = 0;
    this.pointers = new Map();
    this.mode = null;

    this.frame.addEventListener('pointerdown', (e) => this.onDown(e));
    this.frame.addEventListener('pointermove', (e) => this.onMove(e));
    this.frame.addEventListener('pointerup', (e) => this.onUp(e));
    this.frame.addEventListener('pointercancel', (e) => this.onUp(e));
    // iOS Safari のページ全体の拡大を止める
    this.onGesture = (e) => e.preventDefault();
    stage.addEventListener('gesturestart', this.onGesture);
    this.ro = new ResizeObserver(() => this.layout());
    this.ro.observe(stage);
  }

  destroy() {
    this.ro.disconnect();
    this.stage.removeEventListener('gesturestart', this.onGesture);
  }

  setBoard(type, data, rect) {
    const typeChanged = !this.type || this.type.id !== type.id || this.type.aspect !== type.aspect;
    this.type = type;
    this.data = data;
    if (rect) this.rect = { ...rect };
    this.drawnW = 0;
    this.layout();
    if (typeChanged && this.rect && this.mw) this.emit();
  }

  /** 表示の大きさ・写真の向きが変わったときに呼ぶ */
  layout() {
    const size = this.opts.getSize();
    if (!size || !size.w || !size.h || !this.type) {
      this.frame.style.visibility = 'hidden';
      return;
    }
    const orientChanged = this.mw && (this.mw >= this.mh) !== (size.w >= size.h);
    this.mw = size.w;
    this.mh = size.h;
    const sw = this.stage.clientWidth;
    const sh = this.stage.clientHeight;
    // 写真の周りに余白を残す: 黒板が写真の端にあっても、右下の丸（角に中心がある）が枠で切れず指で押せるように
    const pad = Math.min(PAD, sw / 8, sh / 8);
    const sc = Math.min((sw - 2 * pad) / this.mw, (sh - 2 * pad) / this.mh);
    this.fw = this.mw * sc;
    this.fh = this.mh * sc;
    Object.assign(this.frame.style, {
      visibility: 'visible',
      left: (sw - this.fw) / 2 + 'px',
      top: (sh - this.fh) / 2 + 'px',
      width: this.fw + 'px',
      height: this.fh + 'px',
    });
    if (!this.rect || orientChanged) this.rect = this.remembered() || this.defaultRect();
    this.rect = this.clamp(this.rect);
    this.place();
  }

  orientKey() {
    return this.mw >= this.mh ? 'L' : 'P';
  }

  remembered() {
    if (!this.opts.rectMemory) return null;
    try {
      return JSON.parse(localStorage.getItem(`${this.opts.rectMemory}-${this.orientKey()}`) || 'null');
    } catch {
      return null;
    }
  }

  /** 黒板の高さ（写真の高さに対する比率） */
  hFrac(w) {
    return (w * this.mw) / this.type.aspect / this.mh;
  }

  limits() {
    // 最小: 写真の短い辺の 15%（ただし画面上で指でつかめる 100px 以上）、最大: 写真からはみ出さない大きさ
    const maxW = Math.min(1, (this.type.aspect * this.mh) / this.mw);
    const minW = Math.min(maxW, Math.max((0.15 * Math.min(this.mw, this.mh)) / this.mw, 100 / this.fw));
    return { minW, maxW };
  }

  defaultRect() {
    const w = this.mw >= this.mh ? 0.4 : 0.62;
    const r = this.clamp({ x: 0.02, y: 0, w });
    r.y = Math.max(0, 1 - this.hFrac(r.w) - 0.02);
    return r;
  }

  clamp(r) {
    const { minW, maxW } = this.limits();
    const w = clampNum(r.w, minW, maxW);
    const x = clampNum(r.x, 0, Math.max(0, 1 - w));
    const y = clampNum(r.y, 0, Math.max(0, 1 - this.hFrac(w)));
    return { x, y, w };
  }

  place() {
    const r = this.rect;
    const bw = r.w * this.fw;
    Object.assign(this.board.style, {
      left: r.x * this.fw + 'px',
      top: r.y * this.fh + 'px',
      width: bw + 'px',
      height: bw / this.type.aspect + 'px',
    });
    // 指で動かしている間は描き直さず、大きさが変わったときだけ描き直す
    if (Math.abs(bw - this.drawnW) > 0.5) {
      paintBoardCanvas(this.canvas, bw, this.type, this.data);
      this.drawnW = bw;
    }
  }

  getRect() {
    return this.mw ? this.clamp(this.rect) : null;
  }

  emit() {
    if (this.opts.rectMemory) {
      localStorage.setItem(`${this.opts.rectMemory}-${this.orientKey()}`, JSON.stringify(this.rect));
    }
    if (this.opts.onChange) this.opts.onChange({ ...this.rect });
  }

  pt(e) {
    return { x: e.clientX, y: e.clientY };
  }

  onDown(e) {
    if (!this.mw) return;
    e.preventDefault();
    try { this.frame.setPointerCapture(e.pointerId); } catch { /* 合成イベントなどでは捕捉できない */ }
    this.pointers.set(e.pointerId, this.pt(e));
    if (this.pointers.size === 1) {
      if (e.target === this.handle) this.mode = 'resize';
      else if (this.board.contains(e.target)) this.mode = 'drag';
      else this.mode = null;
      this.start = { rect: { ...this.rect }, p: this.pt(e) };
    } else if (this.pointers.size === 2) {
      const [a, b] = [...this.pointers.values()];
      this.mode = 'pinch';
      this.start = { rect: { ...this.rect }, dist: Math.hypot(a.x - b.x, a.y - b.y) || 1 };
    }
  }

  onMove(e) {
    if (!this.pointers.has(e.pointerId)) return;
    this.pointers.set(e.pointerId, this.pt(e));
    if (!this.mode) return;
    e.preventDefault();
    const s = this.start.rect;
    let r;
    if (this.mode === 'drag') {
      const p = this.pt(e);
      r = { x: s.x + (p.x - this.start.p.x) / this.fw, y: s.y + (p.y - this.start.p.y) / this.fh, w: s.w };
    } else if (this.mode === 'resize') {
      // 左上を固定し、指を動かした分だけ（横・縦の動きの大きい方に合わせて）広げる・縮める
      const p = this.pt(e);
      const dx = p.x - this.start.p.x;
      const dy = (p.y - this.start.p.y) * this.type.aspect;
      const dw = (Math.abs(dx) >= Math.abs(dy) ? dx : dy) / this.fw;
      r = { x: s.x, y: s.y, w: s.w + dw };
      const { minW, maxW } = this.limits();
      r.w = clampNum(r.w, minW, Math.min(maxW, 1 - s.x, (this.type.aspect * this.mh * (1 - s.y)) / this.mw));
    } else if (this.mode === 'pinch' && this.pointers.size >= 2) {
      const [a, b] = [...this.pointers.values()];
      const ratio = Math.hypot(a.x - b.x, a.y - b.y) / this.start.dist;
      const { minW, maxW } = this.limits();
      const w = clampNum(s.w * ratio, minW, maxW);
      // 黒板の中心を保ったまま拡大縮小する
      const cx = s.x + s.w / 2;
      const cy = s.y + this.hFrac(s.w) / 2;
      r = { x: cx - w / 2, y: cy - this.hFrac(w) / 2, w };
    } else {
      return;
    }
    this.rect = this.clamp(r);
    this.place();
  }

  onUp(e) {
    if (!this.pointers.has(e.pointerId)) return;
    this.pointers.delete(e.pointerId);
    if (this.pointers.size === 0) {
      if (this.mode) this.emit();
      this.mode = null;
    } else if (this.mode === 'pinch') {
      // 2 本指のうち 1 本を離したら、急に動かないよう操作を終える
      this.emit();
      this.mode = null;
    }
  }
}
