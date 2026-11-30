/**
 * Abstracts "the thing that scrolls".
 *
 * Modern SharePoint pages do not scroll the window: they scroll an inner div
 * (data-automation-id="contentScrollRegion"). The route has to be drawn inside that element, in its own
 * scrolling coordinate space, and the scroll position has to be read from it. When no such element
 * exists (for example on a custom full-screen page) the window is used instead.
 */
export interface IBox {
  x: number;
  y: number;
  w: number;
  h: number;
  r: number;
  b: number;
}

export interface IScrollHost {
  /** The scrolling element, or null when the window scrolls. */
  readonly el: HTMLElement | null;
  /** Element the route layer is appended to. */
  readonly layerParent: HTMLElement;
  scrollTop(): number;
  viewportHeight(): number;
  contentHeight(): number;
  contentWidth(): number;
  /** Bounding box of an element in the scrolling content's own coordinates. */
  box(el: Element): IBox;
  onScroll(cb: () => void): void;
  dispose(): void;
}

function makeBox(x: number, y: number, w: number, h: number): IBox {
  return { x: x, y: y, w: w, h: h, r: x + w, b: y + h };
}

class ElementHost implements IScrollHost {
  public readonly layerParent: HTMLElement;
  private readonly prevPosition: string;
  private readonly positionChanged: boolean;
  private cb: (() => void) | undefined;
  private readonly handler = (): void => {
    if (this.cb) {
      this.cb();
    }
  };

  public constructor(public readonly el: HTMLElement) {
    this.layerParent = el;
    this.prevPosition = el.style.position;
    // The absolutely positioned layer needs a positioned parent to scroll together with the content.
    this.positionChanged = window.getComputedStyle(el).position === 'static';
    if (this.positionChanged) {
      el.style.position = 'relative';
    }
  }

  public scrollTop(): number {
    return this.el.scrollTop;
  }
  public viewportHeight(): number {
    return this.el.clientHeight;
  }
  public contentHeight(): number {
    return this.el.scrollHeight;
  }
  public contentWidth(): number {
    return this.el.clientWidth;
  }
  public box(e: Element): IBox {
    const r = e.getBoundingClientRect();
    const hr = this.el.getBoundingClientRect();
    return makeBox(
      r.left - hr.left - this.el.clientLeft,
      r.top - hr.top - this.el.clientTop + this.el.scrollTop,
      r.width,
      r.height
    );
  }
  public onScroll(cb: () => void): void {
    this.cb = cb;
    this.el.addEventListener('scroll', this.handler, { passive: true });
  }
  public dispose(): void {
    this.el.removeEventListener('scroll', this.handler);
    if (this.positionChanged) {
      this.el.style.position = this.prevPosition;
    }
  }
}

class WindowHost implements IScrollHost {
  public readonly el: HTMLElement | null = null;
  public readonly layerParent: HTMLElement = document.body;
  private cb: (() => void) | undefined;
  private readonly handler = (): void => {
    if (this.cb) {
      this.cb();
    }
  };

  public scrollTop(): number {
    return window.pageYOffset;
  }
  public viewportHeight(): number {
    return window.innerHeight;
  }
  public contentHeight(): number {
    return Math.max(document.documentElement.scrollHeight, document.body.scrollHeight);
  }
  public contentWidth(): number {
    return document.documentElement.clientWidth;
  }
  public box(e: Element): IBox {
    const r = e.getBoundingClientRect();
    return makeBox(r.left + window.pageXOffset, r.top + window.pageYOffset, r.width, r.height);
  }
  public onScroll(cb: () => void): void {
    this.cb = cb;
    window.addEventListener('scroll', this.handler, { passive: true });
  }
  public dispose(): void {
    window.removeEventListener('scroll', this.handler);
  }
}

function isScrollable(cs: CSSStyleDeclaration): boolean {
  const o = cs.overflowY;
  return o === 'auto' || o === 'scroll' || o === 'overlay';
}

/** Finds the element that scrolls the page, or null when the window does. */
export function findScroller(start: HTMLElement, selector: string): HTMLElement | null {
  if (selector) {
    try {
      const forced = document.querySelector(selector);
      if (forced) {
        return forced as HTMLElement;
      }
    } catch (e) {
      // invalid selector: fall through to auto-detection
    }
  }
  let firstOverflowing: HTMLElement | null = null;
  for (
    let p = start.parentElement;
    p && p !== document.body && p !== document.documentElement;
    p = p.parentElement
  ) {
    if (p.getAttribute('data-automation-id') === 'contentScrollRegion') {
      return p;
    }
    if (!firstOverflowing && isScrollable(window.getComputedStyle(p)) && p.scrollHeight > p.clientHeight + 1) {
      firstOverflowing = p;
    }
  }
  return firstOverflowing;
}

export function createScrollHost(scroller: HTMLElement | null): IScrollHost {
  return scroller ? new ElementHost(scroller) : new WindowHost();
}
