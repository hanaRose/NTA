import { ANCHOR_ATTR, ANCHOR_NAMES, STATION_ATTR, STATION_KEYS } from './anchors';
import { createScrollHost, findScroller, IBox, IScrollHost } from './scrollHost';
import { TRAIN_MARKUP } from './trainMarkup';

/*
 * Scroll-linked route + train. A port of the "scroll route" script in the client mockup (index.html):
 * the same path geometry, the same scroll-to-position mapping and the same car-following logic.
 * What changed is where the numbers come from: element positions are read from tagged anchors
 * (see anchors.ts) and from the page's scrolling element instead of from the window.
 */

const NS = 'http://www.w3.org/2000/svg';
/** Extra "virtual scroll distance" given to each horizontal run, so the train does not teleport across it. */
const RUN = 200;
/** SVG viewBox coordinates of the footer sun and the point where the route joins its line. */
const SUN = { vbX: 2725, vbY: 1052, vbW: 170, vbH: 98, endX: 2890.39, endY: 1099.25 };
export interface IRouteEngineOptions {
  /** Any element inside the web part; used to find the page's scrolling element. */
  startEl: HTMLElement;
  /** CSS class (from the SCSS module) for the absolutely positioned layer. */
  layerClassName: string;
  /** Default gutter in px, used when the work-wrap anchor does not define a --gut custom property. */
  gutter: number;
  /** The route is hidden when the page is this wide (px) or narrower. */
  hideBelowPx: number;
  /** Optional CSS selector that forces which element scrolls the page. */
  scrollSelector: string;
  reduceMotion: boolean;
}

interface IRing {
  c: Element;
  x: number;
  y: number;
  len: number;
}

interface ISample {
  l: number;
  x: number;
  y: number;
  k: number;
}

interface IAnchors {
  hero: IBox;
  side: IBox;
  workWrap: IBox;
  gut: number;
  map: IBox;
  mapBox: IBox;
  soonEnd?: IBox;
  sun?: IBox;
  stations: { [key: string]: IBox | undefined };
}

function svgEl(name: string, cls?: string): SVGElement {
  const e = document.createElementNS(NS, name) as SVGElement;
  if (cls) {
    e.setAttribute('class', cls);
  }
  return e;
}

export class RouteEngine {
  private readonly opts: IRouteEngineOptions;
  private host: IScrollHost;
  private readonly layer: HTMLDivElement;
  private readonly svg: SVGSVGElement;
  private readonly base: SVGPathElement;
  private readonly draw: SVGPathElement;
  private readonly ringsG: SVGGElement;
  private readonly trainG: SVGGElement;
  private cars: SVGElement[] = [];

  // route state (names follow the mockup)
  private L = 0;
  private samples: ISample[] = [];
  private rings: IRing[] = [];
  private runsY: number[] = [];
  private startY = 0;
  private startLen = 0;
  private lastLen = 0;
  private shown = 0;
  private target = 0;
  private docH = 0;
  private raf = 0;
  private lastTs = 0;
  private readonly FL = [1, 1, 1];
  private readonly FK = [1, 1, 1];

  // lifecycle
  private ro: ResizeObserver | undefined;
  private mo: MutationObserver | undefined;
  private timer = 0;
  private poll = 0;
  private lastSig = '';
  private disposed = false;
  private warnedMissing = '';
  private readonly onResize = (): void => this.schedule();

  public constructor(opts: IRouteEngineOptions) {
    this.opts = opts;
    this.host = createScrollHost(findScroller(opts.startEl, opts.scrollSelector));

    this.layer = document.createElement('div');
    this.layer.className = opts.layerClassName;
    this.layer.setAttribute('aria-hidden', 'true');
    this.layer.style.display = 'none';

    this.svg = svgEl('svg') as SVGSVGElement;
    this.base = svgEl('path', 'ntaRail-base') as SVGPathElement;
    this.draw = svgEl('path', 'ntaRail-draw') as SVGPathElement;
    this.ringsG = svgEl('g') as SVGGElement;
    this.trainG = svgEl('g', 'ntaRail-train') as SVGGElement;
    this.trainG.innerHTML = TRAIN_MARKUP;
    this.trainG.style.opacity = '0';
    this.svg.appendChild(this.base);
    this.svg.appendChild(this.draw);
    this.svg.appendChild(this.ringsG);
    this.svg.appendChild(this.trainG);
    this.layer.appendChild(this.svg);
    for (let i = 0; i < 3; i++) {
      this.cars.push(this.trainG.querySelector('[data-nta-car="' + i + '"]') as SVGElement);
    }
  }

  public start(): void {
    this.host.layerParent.appendChild(this.layer);
    this.host.onScroll(this.onScroll);

    window.addEventListener('resize', this.onResize);
    window.addEventListener('load', this.onResize);
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.then(this.onResize, this.onResize);
    }

    // Web parts load and re-render on their own schedule, so watch for layout changes.
    const root: Node = document.body;
    this.mo = new MutationObserver((records) => {
      for (let i = 0; i < records.length; i++) {
        if (!this.layer.contains(records[i].target)) {
          this.schedule();
          return;
        }
      }
    });
    this.mo.observe(root, { childList: true, subtree: true });
    if (typeof ResizeObserver !== 'undefined') {
      this.ro = new ResizeObserver(() => this.schedule());
    }
    // Safety net for layout shifts nobody told us about (lazy images, accordions...). Cheap: it only compares positions.
    this.poll = window.setInterval(() => {
      if (!document.hidden) {
        this.maybeBuild();
      }
    }, 1000);

    this.schedule();
  }

  public dispose(): void {
    this.disposed = true;
    window.clearTimeout(this.timer);
    window.clearInterval(this.poll);
    if (this.raf) {
      cancelAnimationFrame(this.raf);
    }
    window.removeEventListener('resize', this.onResize);
    window.removeEventListener('load', this.onResize);
    if (this.mo) {
      this.mo.disconnect();
    }
    if (this.ro) {
      this.ro.disconnect();
    }
    this.host.dispose();
    if (this.layer.parentNode) {
      this.layer.parentNode.removeChild(this.layer);
    }
  }

  // ---------------------------------------------------------------- lifecycle helpers

  private schedule(): void {
    if (this.disposed) {
      return;
    }
    window.clearTimeout(this.timer);
    this.timer = window.setTimeout(() => this.maybeBuild(), 150);
  }

  /** The scrolling element can change while the page is still being assembled; follow it. */
  private refreshHost(): void {
    const found = findScroller(this.opts.startEl, this.opts.scrollSelector);
    if (found === this.host.el) {
      return;
    }
    this.host.dispose();
    this.host = createScrollHost(found);
    this.host.layerParent.appendChild(this.layer);
    this.host.onScroll(this.onScroll);
    this.lastSig = '';
  }

  private maybeBuild(): void {
    if (this.disposed) {
      return;
    }
    this.refreshHost();
    const sig = this.signature();
    if (sig !== this.lastSig) {
      this.lastSig = sig;
      this.build();
    }
  }

  private el(name: string): Element | null {
    const root: ParentNode = this.host.el || document;
    return root.querySelector('[' + ANCHOR_ATTR + '="' + name + '"]');
  }

  private station(key: string): Element | null {
    const root: ParentNode = this.host.el || document;
    return root.querySelector('[' + STATION_ATTR + '="' + key + '"]');
  }

  private collect(): { anchors: IAnchors | null; missing: string[]; els: Element[] } {
    const missing: string[] = [];
    const els: Element[] = [];
    const found: { [key: string]: Element } = {};
    //const requiredAnchors: string[] = ['hero', 'side', 'work-wrap', 'map', 'map-box'];
    const requiredAnchors: string[] = [
      'hero', 'side', 'map', 'map-box'
    ];
    ANCHOR_NAMES.forEach((n) => {
      const e = this.el(n);
      if (e) {
        found[n] = e;
        els.push(e);
      } else if (requiredAnchors.indexOf(n) > -1) {
        missing.push(n);
      }
    });
    STATION_KEYS.forEach((k) => {
      const e = this.station(k);
      if (e) {
        found['st:' + k] = e;
        els.push(e);
      } else if (k === 'map') {
        missing.push('station:' + k);
      }
    });
    if (missing.length) {
      return { anchors: null, missing: missing, els: els };
    }
    const stations: { [key: string]: IBox | undefined } = {};
    STATION_KEYS.forEach((k) => {
      if (found['st:' + k]) {
        stations[k] = this.host.box(found['st:' + k]);
      }
    });
    //const workWrap = this.host.box(found['work-wrap']);
    //const gutVar = parseFloat(window.getComputedStyle(found['work-wrap']).getPropertyValue('--gut'));
    const workWrapEl = found['work-wrap'] || found['map'];

    const workWrap = this.host.box(workWrapEl);

    const gutVar = parseFloat(
      window.getComputedStyle(workWrapEl)
        .getPropertyValue('--gut')
    );
    return {
      anchors: {
        hero: this.host.box(found['hero']),
        side: this.host.box(found['side']),
        workWrap: workWrap,
        gut: isNaN(gutVar) ? this.opts.gutter : gutVar,
        map: this.host.box(found['map']),
        mapBox: this.host.box(found['map-box']),
        soonEnd: found['soon-end'] ? this.host.box(found['soon-end']) : undefined,
        sun: found.sun ? this.host.box(found.sun) : undefined,
        stations: stations
      },
      missing: missing,
      els: els
    };
  }

  /** Cheap fingerprint of everything the route geometry depends on. */
  private signature(): string {
    const c = this.collect();
    const W = this.host.contentWidth();
    if (!c.anchors) {
      return 'missing:' + c.missing.join(',') + ':' + W;
    }
    const a = c.anchors;
    const f = (b: IBox): string => Math.round(b.x) + ',' + Math.round(b.y) + ',' + Math.round(b.w) + ',' + Math.round(b.h);
    const optional = (b: IBox | undefined): string => b ? f(b) : '-';
    return [
      this.el('work-wrap') ? 'full' : 'partial',
      W, window.innerWidth, a.gut, f(a.hero), f(a.side), f(a.workWrap), f(a.map), f(a.mapBox),
      optional(a.soonEnd), optional(a.sun), optional(a.stations.map),
      optional(a.stations.tasks), optional(a.stations.soon)
    ].join('|');
  }

  private watchElements(els: Element[]): void {
    if (!this.ro) {
      return;
    }
    this.ro.disconnect();
    els.forEach((e) => this.ro!.observe(e));
    if (this.host.el) {
      this.ro.observe(this.host.el);
    }
  }

  // ---------------------------------------------------------------- geometry

  private build(): void {
    // Measure with the layer out of the way, so that it never inflates the page height it is measuring.
    this.layer.style.display = 'none';
    const W = this.host.contentWidth();
    const H = this.host.contentHeight();
    const c = this.collect();
    this.watchElements(c.els);

    if (!c.anchors) {
      this.L = 0;
      const key = c.missing.join(',');
      if (key !== this.warnedMissing && typeof console !== 'undefined') {
        this.warnedMissing = key;
        console.debug('[NTA rail] waiting for anchors:', key);
      }
      return;
    }
    this.warnedMissing = '';
    const hideBelowPx = Math.max(
      640,
      this.opts.hideBelowPx || 0
    );

    if (window.innerWidth <= hideBelowPx) {
      this.L = 0;
      return;
    }

    const a = c.anchors;
    this.docH = H;
    this.layer.style.width = W + 'px';
    this.layer.style.height = H + 'px';
    this.svg.setAttribute('width', String(W));
    this.svg.setAttribute('height', String(H));
    this.svg.setAttribute('viewBox', '0 0 ' + W + ' ' + H);
    this.svg.style.height = H + 'px';

    const g = a.gut;
    const cR = a.workWrap.r - g;
    const xL = Math.max(14, a.workWrap.x + Math.min(g, 14) - 44);
    const xR = Math.min(W - 56, cR + 70);
    const rr = 60;
    const R0 = 32;

    const smalls: Array<{ x: number; y: number }> = [];
    const pts: Array<{ k: string; x: number; y: number }> = [];
    const runs: number[] = [];

    console.log("a.hero.b - 112", a.hero.b - 112, "a.side.b + 100", a.side.b + 100);
    const s0 = Math.max(a.hero.b - 112, a.side.b + 100);
    console.log("s0", s0);
    smalls.push({ x: xL, y: s0 });
    let d = 'M' + xL + ' ' + s0;

    // Keep the route visible through the map while deferred task content is still mounting.
    const taskStations: string[] = a.stations.soon ? ['tasks', 'soon'] : ['tasks'];
    const hasTasksRoute = !!(a.soonEnd && a.sun && a.stations.tasks);
    const routeEndY: number = hasTasksRoute && a.sun
      ? a.sun.y + (a.sun.h * (SUN.endY - SUN.vbY)) / SUN.vbH
      : a.mapBox.b;
    const secs: Array<{ ks: string[]; end: number }> = [
      { ks: ['map'], end: a.mapBox.b }
    ];
    if (hasTasksRoute && a.soonEnd) {
      secs.push({ ks: taskStations, end: a.soonEnd.b });
    }
    secs.forEach((sc, i) => {
      if (i === 0) {
        const y2 = a.map.y - 35;
        d +=
          ' V' + (y2 - rr) + ' Q' + xL + ' ' + y2 + ' ' + (xL + rr) + ' ' + y2 +
          ' H' + (xR - rr) + ' Q' + xR + ' ' + y2 + ' ' + xR + ' ' + (y2 + rr);
        runs.push(y2);
        smalls.push({ x: (xL + xR) / 2, y: y2 });
      }
      const sectionEnd: number = i === secs.length - 1
        ? Math.min(sc.end, routeEndY)
        : sc.end;
      const own: Array<{ k: string; x: number; y: number }> = [];
      sc.ks.forEach((k) => {
        const h = a.stations[k];
        if (!h) {
          return;
        }
        const yy = h.y + h.h / 2;
        d += ' V' + yy;
        const q = { k: k, x: xR, y: yy };
        pts.push(q);
        own.push(q);
      });
      for (let j = 0; j < own.length; j++) {
        const top = own[j].y + R0 + 70;
        const bot = j + 1 < own.length ? own[j + 1].y - R0 - 40 : sectionEnd - 30;
        for (let y = top; y < bot; y += 150) {
          smalls.push({ x: xR, y: y });
        }
      }
    });

    if (hasTasksRoute && a.sun) {
      const ex = a.sun.x + (a.sun.w * (SUN.endX - SUN.vbX)) / SUN.vbW;
      d +=
        ' V' + (routeEndY - rr) + ' Q' + xR + ' ' + routeEndY + ' ' + (xR - rr) + ' ' +
        routeEndY + ' H' + ex;
      runs.push(routeEndY);
    } else {
      d += ' V' + routeEndY;
    }

    this.base.setAttribute('d', d);
    this.draw.setAttribute('d', d);
    this.L = this.draw.getTotalLength();
    this.draw.style.strokeDasharray = String(this.L);

    // stations and small dots
    while (this.ringsG.firstChild) {
      this.ringsG.removeChild(this.ringsG.firstChild);
    }
    const sm: IRing[] = smalls.map((q) => {
      const cEl = svgEl('circle', 'ntaRail-sm');
      cEl.setAttribute('cx', String(q.x));
      cEl.setAttribute('cy', String(q.y));
      cEl.setAttribute('r', '5.5');
      this.ringsG.appendChild(cEl);
      return { c: cEl, x: q.x, y: q.y, len: 0 };
    });
    const st: IRing[] = pts.map((q) => {
      const cEl = svgEl('g', 'ntaRail-stn');
      cEl.setAttribute('transform', 'translate(' + q.x + ' ' + q.y + ')');
      cEl.innerHTML =
        '<g class="ntaRail-pop"><circle class="ntaRail-bg" r="' + R0 * 0.62 + '"/>' +
        '<circle class="ntaRail-dotc" r="' + R0 * 0.3 + '"/></g>';
      this.ringsG.appendChild(cEl);
      return { c: cEl, x: q.x, y: q.y, len: 0 };
    });
    this.rings = sm.concat(st);

    // Sample the path. k is a monotonic "scroll key": page y, plus extra distance along horizontal runs.
    this.samples = [];
    const N = Math.ceil(this.L / 6);
    let extra = 0;
    let prev: { x: number; y: number } | null = null;
    for (let i = 0; i <= N; i++) {
      const l = (this.L * i) / N;
      const q = this.draw.getPointAtLength(l);
      if (prev) {
        const dx = Math.abs(q.x - prev.x);
        const dy = Math.abs(q.y - prev.y);
        if (dx > dy * 2) {
          extra += (dx / (xR - xL || 1)) * RUN;
        }
      }
      this.samples.push({ l: l, x: q.x, y: q.y, k: q.y + extra });
      prev = q;
    }
    this.startLen = 0;
    for (let i = 0; i < this.samples.length; i++) {
      const q = this.samples[i];
      if (q.x >= xL + rr + 2 && Math.abs(q.y - runs[0]) < 1) {
        this.startLen = q.l;
        break;
      }
    }
    this.rings.forEach((r) => {
      let best = 1e9;
      this.samples.forEach((s) => {
        const dd = Math.sqrt((s.x - r.x) * (s.x - r.x) + (s.y - r.y) * (s.y - r.y));
        if (dd < best) {
          best = dd;
          r.len = s.l;
        }
      });
    });
    this.lastLen = 0;
    for (let i = 0; i < this.samples.length; i++) {
      const q = this.samples[i];
      if (q.y >= routeEndY - rr - 1 && q.x >= xR - 1) {
        this.lastLen = q.l;
        break;
      }
    }
    this.runsY = runs;
    this.startY = s0;

    this.layer.style.display = '';
    this.onScroll();
    if (this.opts.reduceMotion) {
      this.shown = this.target;
    }
  }

  // ---------------------------------------------------------------- scroll -> position

  private keyFor(y: number): number {
    let k = y;
    this.runsY.forEach((ry) => {
      k += RUN * Math.max(0, Math.min(1, (y - (ry - RUN / 2)) / RUN));
    });
    return k;
  }

  private lenForKey(k: number): number {
    const s = this.samples;
    if (!s.length) {
      return 0;
    }
    let lo = 0;
    let hi = s.length - 1;
    if (k <= s[0].k) {
      return 0;
    }
    if (k >= s[hi].k) {
      return this.L;
    }
    while (hi - lo > 1) {
      const m = (lo + hi) >> 1;
      if (s[m].k < k) {
        lo = m;
      } else {
        hi = m;
      }
    }
    return s[lo].l;
  }

  private readonly onScroll = (): void => {
    if (!this.L) {
      return;
    }
    const vh = this.host.viewportHeight();
    const top = this.host.scrollTop();
    const maxS = this.docH - vh;
    const y = top + vh * 0.72;
    this.target =
      top >= maxS - 40
        ? this.L
        : Math.max(this.lenForKey(this.keyFor(y)), this.lenForKey(this.startY + 60));
    if (!this.raf) {
      this.raf = requestAnimationFrame(this.tick);
    }
  };

  private readonly tick = (): void => {
    this.raf = 0;
    const now = performance.now();
    const dt = Math.min(60, this.lastTs ? now - this.lastTs : 16);
    this.lastTs = now;
    if (!this.L) {
      return;
    }
    const reduce = this.opts.reduceMotion;
    let step = (this.target - this.shown) * (reduce ? 1 : 0.1);
    if (!reduce && this.lastLen && this.shown > this.lastLen - 120) {
      const v = 0.42 * dt;
      step = Math.max(-v, Math.min(v, step));
    }
    this.shown += step;
    if (Math.abs(this.target - this.shown) < 0.5) {
      this.shown = this.target;
    }

    // The route is drawn up to the train's tail; the three cars follow the path at GAP spacing.
    const GAP = 24;
    //const aL = Math.min(this.L, Math.max(this.startLen + 2 * GAP + 14, this.shown));
    const aL = Math.min(this.L, Math.max(this.startLen + 2 * GAP + 32, this.shown));
    const a0 = Math.min(this.L - 70, aL);
    this.draw.style.strokeDashoffset = String(this.L - aL);
    let more = false;
    for (let i = 0; i < 3; i++) {
      const l = Math.min(this.L, Math.max(0, a0 - i * GAP));
      const p = this.draw.getPointAtLength(l);
      const q1 = this.draw.getPointAtLength(Math.max(0, l - 3));
      const q2 = this.draw.getPointAtLength(Math.min(this.L, l + 3));
      const ang = (Math.atan2(q2.y - q1.y, q2.x - q1.x) * 180) / Math.PI;
      const cs = Math.cos((ang * Math.PI) / 180);
      // keep the cars upright when the route runs leftwards
      if (cs < -0.5) {
        this.FL[i] = -1;
      } else if (cs > 0.5) {
        this.FL[i] = 1;
      }
      this.FK[i] += (this.FL[i] - this.FK[i]) * 0.22;
      if (Math.abs(this.FL[i] - this.FK[i]) < 0.01) {
        this.FK[i] = this.FL[i];
      } else {
        more = true;
      }
      this.cars[i].setAttribute(
        'transform',
        'translate(' + p.x + ' ' + p.y + ') rotate(' + ang + ') scale(1 ' + this.FK[i].toFixed(3) + ')'
      );
    }
    this.trainG.style.opacity = '1';

    const shown = this.shown;
    this.rings.forEach((r) => r.c.classList.toggle('ntaRail-hit', shown >= r.len - 2));

    if (this.shown !== this.target || more) {
      this.raf = requestAnimationFrame(this.tick);
    } else {
      this.lastTs = 0;
    }
  };
}
