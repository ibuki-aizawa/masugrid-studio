// 用紙を並べる台。動かす(ホイール、ドラッグ、指)、拡大する、上と左の目盛り。
import type { Box } from "../src/parts.ts";

export interface Camera { x: number; y: number; k: number }
interface On {
  /** 見ている場所か倍率が変わった */
  view(): void;
  /** パーツを動かすときなど、台を動かさない押し方か */
  blocked(e: PointerEvent): boolean;
}
export interface Board {
  cam: Camera;
  /** スペースキーを押している間は、どこを押しても台が動く */
  hand: boolean;
  /** 目盛りとツールに隠れない範囲 */
  room(): Box;
  /** キャンバスの範囲を、見える所に収める。see は、もう見えていれば動かさない */
  show(box: Box, how: "fit" | "see", smooth?: boolean): void;
  /** 覚えておいた所に戻す */
  go(to: Camera): void;
  /** 見えている所の中央を中心に拡大する */
  zoom(k: number, smooth?: boolean): void;
  /** 画面の位置を、台の上の位置にする */
  at(e: { clientX: number; clientY: number }): { x: number; y: number };
}
const MIN = 0.05, MAX = 4;
const limit = (k: number) => Math.min(MAX, Math.max(MIN, k));

export function board(root: HTMLElement, world: HTMLElement, on: On, inset: () => { left: number; top: number; bottom: number }): Board {
  const cam: Camera = { x: 0, y: 0, k: 0.7 };
  let drawn = 0, moving = 0;
  const apply = () => {
    world.style.transform = `translate(${cam.x}px, ${cam.y}px) scale(${cam.k})`;
    if (drawn !== cam.k) world.style.setProperty("--k", String(drawn = cam.k));
    on.view();
  };
  const stop = () => { cancelAnimationFrame(moving); moving = 0; };
  const go = (to: Camera, smooth: boolean) => {
    stop();
    if (!smooth || matchMedia("(prefers-reduced-motion: reduce)").matches) { Object.assign(cam, to); apply(); return; }
    const from = { ...cam }, t0 = performance.now();
    const step = (t: number) => {
      const p = Math.min(1, (t - t0) / 220), e = 1 - (1 - p) ** 3;
      cam.k = from.k * (to.k / from.k) ** e;
      // 倍率と位置を別々に動かすと、途中で大きくそれるので、行き先の点が直線で近づくようにする
      const r = to.k === from.k ? e : (cam.k - from.k) / (to.k - from.k);
      cam.x = from.x + (to.x - from.x) * r; cam.y = from.y + (to.y - from.y) * r;
      apply();
      moving = p < 1 ? requestAnimationFrame(step) : 0;
    };
    moving = requestAnimationFrame(step);
  };
  const local = (e: { clientX: number; clientY: number }) => { const r = root.getBoundingClientRect(); return { x: e.clientX - r.left, y: e.clientY - r.top }; };
  const around = (p: { x: number; y: number }, k: number): Camera => { const to = limit(k); return { k: to, x: p.x - ((p.x - cam.x) * to) / cam.k, y: p.y - ((p.y - cam.y) * to) / cam.k }; };

  const self: Board = {
    cam, hand: false,
    room() { const i = inset(); return { x: i.left, y: i.top, width: Math.max(40, root.clientWidth - i.left), height: Math.max(40, root.clientHeight - i.top - i.bottom) }; },
    show(box, how, smooth = true) {
      if (!root.clientWidth) return; // 原稿だけを出している間
      const r = self.room(), gap = Math.min(32, r.width * 0.05);
      if (how === "fit") {
        const k = limit(Math.min((r.width - gap * 2) / box.width, (r.height - gap * 2 - 12) / box.height, 1.25));
        return go({ k, x: r.x + (r.width - box.width * k) / 2 - box.x * k, y: r.y + 12 + (r.height - 12 - box.height * k) / 2 - box.y * k }, smooth);
      }
      const k = cam.k < 0.34 ? Math.min(0.75, (r.width - gap * 2) / Math.max(box.width, 500)) : cam.k;
      const near = k === cam.k ? cam : around({ x: box.x * cam.k + cam.x, y: box.y * cam.k + cam.y }, k);
      const axis = (at: number, size: number, from: number, room: number) => {
        const a = at, b = at + size;
        if (a >= from + 8 && b <= from + room - 8) return 0;
        return size > room - 2 * gap ? from + gap - a : from + (room - size) / 2 - a;
      };
      const dx = axis(box.x * k + near.x, box.width * k, r.x, r.width), dy = axis(box.y * k + near.y, box.height * k, r.y, r.height);
      if (dx || dy || k !== cam.k) go({ k, x: near.x + dx, y: near.y + dy }, smooth);
    },
    go(to) { go(to, false); },
    zoom(k, smooth = true) { const r = self.room(); go(around({ x: r.x + r.width / 2, y: r.y + r.height / 2 }, k), smooth); },
    at(e) { const p = local(e); return { x: (p.x - cam.x) / cam.k, y: (p.y - cam.y) / cam.k }; },
  };

  root.addEventListener("wheel", (e) => {
    if ((e.target as Element).closest("textarea, .scrolls")) return;
    e.preventDefault(); stop();
    const unit = e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? root.clientHeight : 1;
    if (e.ctrlKey || e.metaKey) Object.assign(cam, around(local(e), cam.k * Math.exp(-Math.max(-60, Math.min(60, e.deltaY * unit)) * 0.01)));
    else if (e.shiftKey && !e.deltaX) cam.x -= e.deltaY * unit;
    else { cam.x -= e.deltaX * unit; cam.y -= e.deltaY * unit; }
    apply();
  }, { passive: false });
  // Safari のトラックパッドのつまむ動き
  let pinched = 1;
  root.addEventListener("gesturestart", (e) => { e.preventDefault(); pinched = cam.k; });
  root.addEventListener("gesturechange", (e) => { e.preventDefault(); if (touches.size) return; const g = e as unknown as { scale: number; clientX: number; clientY: number }; Object.assign(cam, around(local(g), pinched * g.scale)); apply(); });

  const touches = new Map<number, { x: number; y: number }>();
  let pan: { id: number; x: number; y: number; from: Camera; on: boolean } | undefined, pinch: { far: number; mid: { x: number; y: number }; from: Camera } | undefined, quiet = false;
  const two = () => { const [a, b] = [...touches.values()] as [{ x: number; y: number }, { x: number; y: number }]; return { far: Math.max(1, Math.hypot(a.x - b.x, a.y - b.y)), mid: { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 } }; };
  root.addEventListener("pointerdown", (e) => {
    if ((e.target as Element).closest(".over")) return; // ツールや知らせの上
    if (e.pointerType === "touch") touches.set(e.pointerId, local(e));
    if (touches.size === 2) { stop(); pan = undefined; pinch = { ...two(), from: { ...cam } }; quiet = true; e.stopPropagation(); return; }
    const hand = self.hand || e.button === 1;
    if (!hand && (e.button !== 0 || on.blocked(e))) return;
    if (hand) { e.preventDefault(); e.stopPropagation(); }
    stop();
    pan = { id: e.pointerId, ...local(e), from: { ...cam }, on: false };
  }, true);
  addEventListener("pointermove", (e) => {
    if (touches.has(e.pointerId)) touches.set(e.pointerId, local(e));
    if (pinch && touches.size === 2) {
      const now = two(), k = limit((pinch.from.k * now.far) / pinch.far), { from, mid } = pinch;
      Object.assign(cam, { k, x: now.mid.x - ((mid.x - from.x) * k) / from.k, y: now.mid.y - ((mid.y - from.y) * k) / from.k });
      return apply();
    }
    if (!pan || e.pointerId !== pan.id) return;
    const p = local(e), [dx, dy] = [p.x - pan.x, p.y - pan.y];
    if (!pan.on && Math.hypot(dx, dy) < 5) return;
    if (!pan.on) { pan.on = quiet = true; root.classList.add("is-panning"); }
    cam.x = pan.from.x + dx; cam.y = pan.from.y + dy;
    apply();
  });
  const end = (e: PointerEvent) => {
    touches.delete(e.pointerId);
    if (touches.size < 2) pinch = undefined;
    if (pan?.id === e.pointerId) pan = undefined;
    root.classList.remove("is-panning");
    if (!touches.size) setTimeout(() => { quiet = false; });
  };
  addEventListener("pointerup", end); addEventListener("pointercancel", end);
  // 台を動かしたあとの「押した」は、選ぶ操作にしない
  root.addEventListener("click", (e) => { if (quiet && !(e.target as Element).closest(".over")) { e.stopPropagation(); e.preventDefault(); } }, true);
  apply();
  return self;
}

/** 列の番号を、Excel と同じ英字にする */
export const letters = (i: number): string => (i < 0 ? "" : letters(Math.floor(i / 26) - 1) + String.fromCharCode(65 + (i % 26)));

export interface Grid { x: number; y: number; xs: number[]; ys: number[] }
/** 上の列の英字と、左の行の番号。選んでいる範囲に色を付ける */
export function rulers(top: HTMLCanvasElement, side: HTMLCanvasElement, cam: Camera, grid: Grid | undefined, pick: Box | undefined): void {
  const css = getComputedStyle(top), color = (name: string) => css.getPropertyValue(name).trim();
  const colors = { back: color("--paper"), rule: color("--rule"), text: color("--muted"), on: color("--pick"), onText: color("--on-pick") };
  for (const [el, lines, from, a, size, name] of [
    [top, grid?.xs, (grid?.x ?? 0) * cam.k + cam.x, pick && [pick.x, pick.x + pick.width], 0, letters],
    [side, grid?.ys, (grid?.y ?? 0) * cam.k + cam.y, pick && [pick.y, pick.y + pick.height], 1, (i: number) => String(i + 1)],
  ] as const) {
    const w = el.clientWidth, t = el.clientHeight, dpr = devicePixelRatio || 1;
    if (!w || !t) continue;
    if (el.width !== Math.round(w * dpr) || el.height !== Math.round(t * dpr)) { el.width = Math.round(w * dpr); el.height = Math.round(t * dpr); }
    const g = el.getContext("2d")!, long = size ? t : w, deep = size ? w : t;
    g.setTransform(dpr, 0, 0, dpr, 0, 0);
    g.fillStyle = colors.back; g.fillRect(0, 0, w, t);
    if (!lines) continue;
    g.font = `10px ${css.fontFamily}`; g.textAlign = "center"; g.textBaseline = "middle";
    const need = size ? 13 : 20, cell = ((lines.at(-1)! - lines[0]!) / (lines.length - 1)) * cam.k;
    const every = [1, 2, 5, 10, 20, 50, 100].find((n) => n * cell >= need) ?? 200;
    const on = (i: number) => Boolean(a) && lines[i]! < a![1]! - 1 && lines[i + 1]! > a![0]! + 1;
    const box = (p: number, q: number, fill: string) => { g.fillStyle = fill; if (size) g.fillRect(0, p, deep, q - p); else g.fillRect(p, 0, q - p, deep); };
    for (let i = 0; i < lines.length - 1; i++) {
      const p = from + lines[i]! * cam.k, q = from + lines[i + 1]! * cam.k;
      if (q < 0 || p > long) continue;
      const hit = on(i);
      if (hit) box(p, q, colors.on);
      if (i % every === 0 || every === 1) box(p, p + 1, hit ? colors.on : colors.rule);
      const first = hit && !on(i - 1), last = hit && !on(i + 1);
      // 詰まって書けないときは、選んでいる範囲の両端を先に見せる
      const crowded = every > 1 && !hit && a && Math.min(Math.abs(p - (from + a[0]! * cam.k)), Math.abs(p - (from + a[1]! * cam.k))) < need;
      if (every === 1 || first || (last && q - (from + a![0]! * cam.k) > need * 2) || (!hit && !crowded && i % every === 0)) {
        g.fillStyle = hit ? colors.onText : colors.text;
        const m = every === 1 ? (p + q) / 2 : hit ? (last && !first ? q - need / 2 : p + need / 2) : p + need / 2;
        g.fillText(name(i), size ? deep / 2 : m, size ? m : deep / 2 + 0.5);
      }
    }
    const end = from + lines.at(-1)! * cam.k;
    box(end, end + 1, colors.rule);
  }
}
