import {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
  type Ref,
} from 'react';
import { findVerticalScrollParentOrRoot } from '@betteroffice/docx/utils/findVerticalScrollParent';
import {
  displayPageRevision,
  NearDisplayPages,
  presentDisplayPageBackBuffer,
  rasterizeDisplayPageToBackBuffer,
  GlyphCache,
  loadGlyphOutlineProvider,
  type GlyphOutlineProvider,
  type ImageResolver,
  type RetainedFrame,
  type ShownDisplayPage,
} from '@betteroffice/docx/layout/render';
import type { UseCanvasRendererResult } from './hooks/useDisplayList';
import { CanvasPageMirror } from './CanvasPageMirror';
import { CanvasInteractiveOverlay } from './CanvasInteractiveOverlay';
import { CanvasA11yLiveRegion, type CanvasA11yLiveRegionProps } from './CanvasA11yLiveRegion';
import { CANVAS_PAGE_GAP_PX, CANVAS_PAGES_PADDING_PX } from '@betteroffice/docx/layout/render';
import { SIDEBAR_DOCUMENT_SHIFT } from '../sidebar/constants';
import { DefaultLoadingIndicator, ParseError } from '../DocxEditorHelpers';
import { displayListNeedsHostImages } from './canvasPresentation';
import { CanvasReplayState, presentCanvasReplay, type CanvasReplayPreparation } from './canvasReplay';
import { resolveCaretPaintColor } from './paintedCaret';
import { DEFAULT_CARET_WIDTH } from './overlays/SelectionOverlay';
import { useTranslation } from '../../i18n';

// Canvas is the sole visible renderer. The editing/input subtree stays mounted
// independently so hidden input focus and IME state survive initial
// loading and renderer errors.
export function CanvasPagedArea({
  renderer,
  a11y,
  sidebarOpen = false,
  zoom = 1,
  interactive = false,
  children,
}: {
  renderer: UseCanvasRendererResult;
  /** live-region wiring (host notify ref + Yrs session getter) — see CanvasA11yLiveRegion */
  a11y?: Omit<CanvasA11yLiveRegionProps, 'active'>;
  /** shifts the canvas pages left to make room for the comments sidebar, mirroring the DOM painter's viewport transform */
  sidebarOpen?: boolean;
  /** zoom level (1 = 100%); the canvas re-rasters at `zoom * DPR` so text stays crisp */
  zoom?: number;
  /** mounts the focusable content-control (SDT) overlay above each page; off in read-only mode */
  interactive?: boolean;
  children: ReactNode;
}) {
  const { t } = useTranslation();
  return (
    <>
      {renderer.status === 'ready' && renderer.displayList ? (
        <CanvasPagesView
          displayList={renderer.displayList}
          frame={renderer.frame}
          resolveImage={renderer.resolveImage}
          hostRef={renderer.canvasHostRef}
          sidebarOpen={sidebarOpen}
          zoom={zoom}
          interactive={interactive}
          glyphOutlineProvider={renderer.glyphOutlineProvider}
          prepareSlicedPaint={renderer.prepareSlicedPaint}
          onGlyphOutlines={renderer.onGlyphOutlines}
          offscreenReplay={renderer.offscreenReplay}
          onWorkerPresentationChange={renderer.setWorkerPresentationActive}
          onVisiblePages={renderer.setVisiblePages}
        />
      ) : renderer.status === 'error' ? (
        <div data-testid="canvas-renderer-error" role="alert" style={{ minHeight: 240 }}>
          <ParseError message={renderer.error?.message ?? t('errors.canvasRendererFailed')} />
        </div>
      ) : (
        <div data-testid="canvas-renderer-loading" role="status" style={{ minHeight: 240 }}>
          <DefaultLoadingIndicator />
        </div>
      )}
      {children}
      {a11y ? <CanvasA11yLiveRegion active={renderer.status === 'ready'} {...a11y} /> : null}
    </>
  );
}

/**
 * Dispatched (bubbling) from the pages host once a frame's pages are on
 * screen: after the DOM canvases present (or their raster failed and was
 * logged), or, on the worker surface, when the frame arrives (the worker
 * paints before it replies) or its first attach resolves. Hosts time first
 * paint and input to frame with it.
 */
export const DOCX_PAGES_PRESENTED_EVENT = 'docx-pages-presented';

export interface DocxPagesPresentedDetail {
  pageCount: number;
}

function announcePresented(host: HTMLElement | null, pageCount: number): void {
  host?.dispatchEvent(
    new CustomEvent<DocxPagesPresentedDetail>(DOCX_PAGES_PRESENTED_EVENT, {
      bubbles: true,
      detail: { pageCount },
    })
  );
}

// Pages within this many pages of the viewport keep live bitmaps and the
// positioned a11y mirror; everything farther keeps its canvas ELEMENT (stable
// identity, exact geometry for pointer routing/overlays/scroll math) but
// releases its backing store, and its mirror keeps only the accessible text.
const PAGE_WINDOW_BUFFER = 2;
// Documents at or below this page count never window — zero behavior change
// for ordinary documents.
const PAGE_WINDOW_MIN_PAGES = 12;
// A page already mounted stays mounted until it drifts one page beyond the
// mount band, so slow scrolling at a boundary cannot thrash mount/unmount.
const PAGE_WINDOW_HYSTERESIS = 1;
// The positioned mirror follows the page window only once it has held still
// this long: a page that scrolls through the window keeps its plain-text
// mirror instead of being rebuilt twice (the plain text exposes the same
// accessible content; only geometry waits for the scroll to settle).
const MIRROR_WINDOW_SETTLE_MS = 300;
// A viewer's compact pages (Q864 A) decoded for painting and the positioned
// mirror stay decoded while they are among the last this many used.
const NEAR_DECODED_PAGES = 16;

/** A compact page's positions never shift. */
function revisionOf(page: ShownDisplayPage): number {
  return 'decode' in page ? 0 : displayPageRevision(page);
}

export interface TextDragWatch {
  /** A mouse or pen press that started in the host is still down. */
  held(): boolean;
  stop(): void;
}

/**
 * Watches for a text-layer drag held in `host`. A touch press pans instead
 * (pointercancel, no pointerup), so it never counts, and a cancelled press
 * ends the drag.
 */
export function watchTextDrag(host: HTMLElement): TextDragWatch {
  const doc = host.ownerDocument;
  let held = false;
  const down = (event: PointerEvent): void => {
    held =
      event.pointerType !== 'touch' && event.button === 0 && host.contains(event.target as Node);
  };
  const up = (): void => {
    held = false;
  };
  doc.addEventListener('pointerdown', down, true);
  doc.addEventListener('pointerup', up, true);
  doc.addEventListener('pointercancel', up, true);
  doc.defaultView?.addEventListener('blur', up);
  return {
    held: () => held,
    stop() {
      doc.removeEventListener('pointerdown', down, true);
      doc.removeEventListener('pointerup', up, true);
      doc.removeEventListener('pointercancel', up, true);
      doc.defaultView?.removeEventListener('blur', up);
    },
  };
}

interface PageWindowRange {
  start: number;
  end: number;
}

function nextPageWindow(
  previous: PageWindowRange | null,
  firstVisible: number,
  lastVisible: number,
  totalPages: number
): PageWindowRange {
  const mountStart = Math.max(0, firstVisible - PAGE_WINDOW_BUFFER);
  const mountEnd = Math.min(totalPages - 1, lastVisible + PAGE_WINDOW_BUFFER);
  if (!previous) return { start: mountStart, end: mountEnd };
  const keepStart = Math.max(0, mountStart - PAGE_WINDOW_HYSTERESIS);
  const keepEnd = Math.min(totalPages - 1, mountEnd + PAGE_WINDOW_HYSTERESIS);
  const start = Math.min(mountStart, Math.max(previous.start, keepStart));
  const end = Math.max(mountEnd, Math.min(previous.end, keepEnd));
  if (start === previous.start && end === previous.end) return previous;
  return { start, end };
}

/**
 * One page's surface: canvas + a11y mirror + optional interactive overlay.
 * Memoized so a keystroke's snapshot commit re-renders only the pages whose
 * `DisplayPage` identity or revision changed — the owned frame-delta path keeps
 * untouched pages' identity stable across keystrokes, and shifts a page's
 * positions in place under a new revision.
 */
const CanvasPageSurface = memo(function CanvasPageSurface({
  page,
  near,
  revision,
  pageKey,
  zoom,
  interactive,
  deferChrome,
  fullMirror,
  selectableText,
  flush,
  registerCanvas,
}: {
  page: ShownDisplayPage;
  /** Decodes a compact page near the viewport. */
  near: NearDisplayPages;
  /** `displayPageRevision(page)`: the mirror and overlay hold its positions. */
  revision: number;
  pageKey: string;
  zoom: number;
  interactive: boolean;
  deferChrome: boolean;
  fullMirror: boolean;
  selectableText: boolean;
  flush: boolean;
  registerCanvas: (pageKey: string, el: HTMLCanvasElement | null) => void;
}) {
  return (
    <div className="canvas-page" style={{ position: 'relative' }}>
      <canvas
        ref={(el) => registerCanvas(pageKey, el)}
        data-page-index={page.pageIndex}
        style={{
          display: 'block',
          width: page.width * zoom,
          height: page.height * zoom,
          background: '#ffffff',
          boxShadow: flush ? undefined : '0 1px 3px var(--doc-shadow)',
        }}
      />
      <CanvasPageMirror
        page={page}
        near={near}
        revision={revision}
        zoom={zoom}
        defer={deferChrome}
        full={fullMirror}
        selectable={selectableText}
      />
      {interactive ? (
        <CanvasInteractiveOverlay
          page={near.use(page)}
          revision={revision}
          zoom={zoom}
          defer={deferChrome}
        />
      ) : null}
    </div>
  );
});

export function CanvasPagesView({
  displayList,
  frame,
  resolveImage,
  hostRef,
  sidebarOpen = false,
  zoom = 1,
  interactive = false,
  selectableText = false,
  flush = false,
  glyphOutlineProvider,
  prepareSlicedPaint,
  onGlyphOutlines,
  offscreenReplay,
  onWorkerPresentationChange,
  onVisiblePages,
  morePages = false,
}: {
  /** A viewer's pages may be compact (Q864 A): decoded when painted or read. */
  displayList: { pages: readonly ShownDisplayPage[] };
  /** More pages are still to come after `displayList`'s: windowed from the first paint. */
  morePages?: boolean;
  /** Binary retained-frame metadata used to scope page replay. */
  frame?: RetainedFrame | null;
  resolveImage?: ImageResolver;
  /** pointer routing maps client coords → page-local through this host element */
  hostRef?: Ref<HTMLDivElement>;
  /** shift the page column left to reserve room for the comments sidebar */
  sidebarOpen?: boolean;
  /**
   * Zoom level (1 = 100%). Instead of CSS-scaling the page column (which would
   * blur the rastered text), each page canvas is re-sized and re-drawn at
   * `zoom * devicePixelRatio` so glyph outlines stay crisp — see
   * `sizeCanvasForPage`. The a11y mirror is CSS-scaled to keep its nodes 1:1
   * over the enlarged canvas.
   */
  zoom?: number;
  /**
   * Mounts the interactive content-control overlay (focusable SDT widgets)
   * above each page. The a11y mirror stays pointer-inert; this separate layer
   * owns the only clickable/focusable SDT controls on the canvas path.
   */
  interactive?: boolean;
  /** Read-only viewers: the a11y mirror becomes a selectable text layer (see CanvasPageMirror). */
  selectableText?: boolean;
  /** Pages abut with no gap, padding or shadow: one continuous column. */
  flush?: boolean;
  /** Outline source sharing the display engine's resident font store. */
  /** False disables the separate outline WASM for display lists that contain browser text runs. */
  glyphOutlineProvider?: GlyphOutlineProvider | null | false;
  /** Readies the sliced faces a page draws before it rasters (outlines, and FontFaces for its markers). */
  prepareSlicedPaint?: UseCanvasRendererResult['prepareSlicedPaint'];
  /** Font ids whose outlines installed after the page that needed them painted: every page repaints. */
  onGlyphOutlines?: ((listener: (fontIds: Set<number>) => void) => () => void) | null;
  /** Dedicated worker replay surface; unsupported/media-heavy pages use DOM canvas. */
  offscreenReplay?: UseCanvasRendererResult['offscreenReplay'];
  onWorkerPresentationChange?: (active: boolean) => void;
  /** The pages the viewport shows, as it scrolls (unbuilt ones build first, Q815 C). */
  onVisiblePages?: (first: number, last: number) => void;
}) {
  const canvasesRef = useRef(new Map<string, HTMLCanvasElement>());
  const registerCanvas = useCallback((pageKey: string, el: HTMLCanvasElement | null) => {
    if (el) canvasesRef.current.set(pageKey, el);
    else canvasesRef.current.delete(pageKey);
  }, []);
  const transferredCanvasesRef = useRef(new WeakSet<HTMLCanvasElement>());
  const [replayState] = useState(() => new CanvasReplayState());
  const [near] = useState(() => new NearDisplayPages(NEAR_DECODED_PAGES));
  // A new layout's pages replace the ones kept decoded.
  useEffect(() => near.retain(displayList.pages), [displayList, near]);
  const offscreenSignatureRef = useRef('');
  const replayGenerationRef = useRef(0);
  const [offscreenFailed, setOffscreenFailed] = useState(false);
  const offscreenFailedRef = useRef(false);
  const offscreenAttachedRef = useRef(false);
  const workerPresentationRef = useRef(false);
  const publishWorkerPresentation = useCallback(
    (active: boolean) => {
      if (workerPresentationRef.current === active) return;
      workerPresentationRef.current = active;
      onWorkerPresentationChange?.(active);
    },
    [onWorkerPresentationChange]
  );
  const offscreenEligible = useMemo(
    () => Boolean(offscreenReplay && frame && !displayListNeedsHostImages(displayList)),
    [displayList, frame, offscreenReplay]
  );
  useEffect(() => {
    if (!offscreenEligible || offscreenFailed) publishWorkerPresentation(false);
  }, [offscreenEligible, offscreenFailed, publishWorkerPresentation]);
  useEffect(
    () => () => {
      publishWorkerPresentation(false);
    },
    [publishWorkerPresentation]
  );
  // ===========================================================================
  // Page windowing: only pages near the viewport hold rastered bitmaps. Every
  // page keeps its canvas element (stable keys and CSS-sized boxes, so scroll
  // geometry, pointer routing, and canvas-rect overlays are untouched); an
  // off-window page's backing store is released (attributes zeroed on the DOM
  // path, offscreen buffer zeroed by the worker) and repainted on re-entry.
  // The window moves only with scrolling/resize/zoom, never with document
  // invalidation.
  // ===========================================================================
  const innerHostRef = useRef<HTMLDivElement | null>(null);
  const setHostRef = useMemo(
    () =>
      (element: HTMLDivElement | null): void => {
        innerHostRef.current = element;
        if (typeof hostRef === 'function') hostRef(element);
        else if (hostRef) (hostRef as { current: HTMLDivElement | null }).current = element;
      },
    [hostRef]
  );
  const pageWindowAllowed = useMemo(() => {
    if (typeof window === 'undefined') return false;
    // diagnostic escape hatch, mirroring `offscreenReplay=0`
    return new URLSearchParams(window.location.search).get('pageWindow') !== '0';
  }, []);
  // A document still growing is windowed from its first paint.
  const windowingEnabled =
    pageWindowAllowed && (morePages || displayList.pages.length > PAGE_WINDOW_MIN_PAGES);
  const [pageWindow, setPageWindow] = useState<PageWindowRange | null>(null);
  const windowMeasuredRef = useRef(false);
  // Column-space page tops/bottoms from display-list geometry alone (no DOM
  // reads): padding, then each page height at the current zoom plus the gap.
  const pageGap = flush ? 0 : CANVAS_PAGE_GAP_PX;
  const pagesPadding = flush ? 0 : CANVAS_PAGES_PADDING_PX;
  const pageOffsets = useMemo(() => {
    const tops = new Array<number>(displayList.pages.length);
    const bottoms = new Array<number>(displayList.pages.length);
    let y = pagesPadding;
    displayList.pages.forEach((page, index) => {
      tops[index] = y;
      bottoms[index] = y + page.height * zoom;
      y = bottoms[index] + pageGap;
    });
    return { tops, bottoms };
  }, [displayList, zoom, pageGap, pagesPadding]);
  useLayoutEffect(() => {
    if (!windowingEnabled) {
      windowMeasuredRef.current = false;
      setPageWindow(null);
      return;
    }
    const host = innerHostRef.current;
    if (!host) return;
    const scrollParent = findVerticalScrollParentOrRoot(host);
    const scrollTarget: EventTarget =
      scrollParent === document.scrollingElement || scrollParent === document.documentElement
        ? window
        : scrollParent;
    let rafId: number | null = null;
    const recompute = (): void => {
      rafId = null;
      const column = host.firstElementChild as HTMLElement | null;
      if (!column || !scrollParent.isConnected) {
        // unmeasurable — fail open (all pages live) so replay is never
        // deferred forever
        setPageWindow(
          (previous) => previous ?? { start: 0, end: displayList.pages.length - 1 }
        );
        return;
      }
      // client rects are viewport-relative: the visible band starts at the
      // scroller's client top for an element scroller, at 0 for the root
      const viewportTop = scrollTarget === window ? 0 : scrollParent.getBoundingClientRect().top;
      const viewportHeight =
        scrollTarget === window ? window.innerHeight : scrollParent.clientHeight;
      const columnRect = column.getBoundingClientRect();
      const viewTop = viewportTop - columnRect.top;
      const viewBottom = viewTop + viewportHeight;
      const { tops, bottoms } = pageOffsets;
      let first = tops.length - 1;
      for (let index = 0; index < tops.length; index += 1) {
        if (bottoms[index] >= viewTop) {
          first = index;
          break;
        }
      }
      let last = first;
      for (let index = tops.length - 1; index >= first; index -= 1) {
        if (tops[index] <= viewBottom) {
          last = index;
          break;
        }
      }
      windowMeasuredRef.current = true;
      onVisiblePages?.(first, last);
      setPageWindow((previous) => nextPageWindow(previous, first, last, tops.length));
    };
    const schedule = (): void => {
      if (rafId === null) rafId = requestAnimationFrame(recompute);
    };
    // The first measurement must land before paint; later re-measures coalesce.
    if (windowMeasuredRef.current) schedule();
    else recompute();
    scrollTarget.addEventListener('scroll', schedule, { passive: true });
    window.addEventListener('resize', schedule);
    return () => {
      if (rafId !== null) cancelAnimationFrame(rafId);
      scrollTarget.removeEventListener('scroll', schedule);
      window.removeEventListener('resize', schedule);
    };
  }, [windowingEnabled, pageOffsets, onVisiblePages]);
  // Until the first measurement lands (set pre-paint by the layout effect
  // above), the replay effect is deferred entirely — never guess a window
  // that could blank a visible page, and never raster every page of a large
  // document just because the window is not measured yet.
  const windowPending = windowingEnabled && pageWindow === null;
  const effectiveWindow: PageWindowRange | null = windowingEnabled ? pageWindow : null;
  const pageInWindow = (index: number): boolean =>
    effectiveWindow === null || (index >= effectiveWindow.start && index <= effectiveWindow.end);
  const chromeInWindow = (index: number): boolean =>
    effectiveWindow === null
      ? !windowingEnabled || index < PAGE_WINDOW_MIN_PAGES
      : pageInWindow(index);
  // The first measurement applies at once; later moves wait for the scroll
  // to settle (MIRROR_WINDOW_SETTLE_MS).
  const [mirrorWindow, setMirrorWindow] = useState<PageWindowRange | null>(null);
  // While a text-layer drag is held the window applies at once, so pages that
  // an auto-scrolling drag reaches get their positioned (selectable) mirror.
  const textDragRef = useRef<TextDragWatch | null>(null);
  useEffect(() => {
    const host = innerHostRef.current;
    if (!selectableText || !host) return;
    const watch = watchTextDrag(host);
    textDragRef.current = watch;
    return () => {
      watch.stop();
      textDragRef.current = null;
    };
  }, [selectableText]);
  useEffect(() => {
    if (effectiveWindow === null) {
      setMirrorWindow(null);
      return;
    }
    if (mirrorWindow === null || textDragRef.current?.held()) {
      setMirrorWindow(effectiveWindow);
      return;
    }
    const id = setTimeout(() => setMirrorWindow(effectiveWindow), MIRROR_WINDOW_SETTLE_MS);
    return () => clearTimeout(id);
    // mirrorWindow (and the held drag) are read only to apply the window at once
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [effectiveWindow]);
  const mirrorInWindow = (index: number): boolean =>
    mirrorWindow === null
      ? chromeInWindow(index)
      : index >= mirrorWindow.start && index <= mirrorWindow.end;

  // One glyph-outline cache for the canvas lifetime (task contract: not
  // per-render). The wasm-backed outline provider loads lazily through the
  // SAME module the display-list builder already resolved — no extra fetch.
  // `glyphCacheReady` re-runs the draw effect once the provider lands so the
  // first shaped frame repaints as real glyph outlines (until then a glyphRun
  // falls back to fillText inside the backend, so text is never blank).
  const glyphCacheRef = useRef<GlyphCache | null>(null);
  const [glyphCacheReady, setGlyphCacheReady] = useState(false);
  const glyphProviderRef = useRef<GlyphOutlineProvider | null>(null);
  // Bumped when outlines a painted page waited for land: a new glyph cache
  // repaints every page.
  const [lateOutlines, setLateOutlines] = useState(0);
  useEffect(() => onGlyphOutlines?.(() => {
    const provider = glyphProviderRef.current;
    if (provider) glyphCacheRef.current = new GlyphCache({ provider });
    setLateOutlines((count) => count + 1);
  }), [onGlyphOutlines]);
  useEffect(() => {
    setOffscreenFailed(false);
    offscreenFailedRef.current = false;
    offscreenAttachedRef.current = false;
    offscreenSignatureRef.current = '';
  }, [offscreenReplay]);
  useEffect(() => {
    let cancelled = false;
    glyphCacheRef.current = null;
    setGlyphCacheReady(false);
    if (glyphOutlineProvider === false) return;
    const provider = glyphOutlineProvider
      ? Promise.resolve(glyphOutlineProvider)
      : loadGlyphOutlineProvider();
    void provider
      .then((provider) => {
        if (cancelled) return;
        glyphProviderRef.current = provider;
        glyphCacheRef.current = new GlyphCache({ provider });
        setGlyphCacheReady(true);
      })
      .catch(() => {
        // outline export absent → the backend keeps painting glyph runs with
        // fillText; nothing to do here.
      });
    return () => {
      cancelled = true;
    };
  }, [glyphOutlineProvider]);

  const windowStart = effectiveWindow?.start ?? -1;
  const windowEnd = effectiveWindow?.end ?? -1;
  // The compact page next to enter the window, in the direction it moved (down
  // from the first), decodes at idle: the scroll frame mounting it finds it kept.
  const warmedWindowRef = useRef({ start: -1, end: -1 });
  useEffect(() => {
    const moved = warmedWindowRef.current;
    warmedWindowRef.current = { start: windowStart, end: windowEnd };
    if (windowStart < 0) return;
    const next =
      windowEnd > moved.end
        ? displayList.pages[windowEnd + 1]
        : windowStart < moved.start
          ? displayList.pages[windowStart - 1]
          : undefined;
    if (!next || !('decode' in next)) return;
    const warm = (): void => {
      near.use(next);
    };
    if (typeof requestIdleCallback === 'function') {
      const id = requestIdleCallback(warm);
      return () => cancelIdleCallback(id);
    }
    const id = setTimeout(warm, 150);
    return () => clearTimeout(id);
  }, [displayList, near, windowStart, windowEnd]);
  useEffect(() => {
    // The window measurement lands pre-paint (layout effect) and re-runs this
    // effect; rastering before it exists would process every page.
    if (windowPending) return;
    const replayGeneration = ++replayGenerationRef.current;
    const dpr = window.devicePixelRatio || 1;
    if (offscreenEligible && !offscreenFailed && frame && offscreenReplay) {
      const pages: Array<{ pageId: string; canvas: OffscreenCanvas }> = [];
      const activePageIds: string[] = [];
      for (let index = 0; index < frame.pages.length; index += 1) {
        if (!pageInWindow(index)) continue;
        const retainedPage = frame.pages[index];
        const page = displayList.pages[index];
        const pageId = retainedPage.pageId.toString();
        activePageIds.push(pageId);
        const canvas = canvasesRef.current.get(pageId);
        if (!canvas || !page) continue;
        canvas.style.width = `${page.width * zoom}px`;
        canvas.style.height = `${page.height * zoom}px`;
        if (transferredCanvasesRef.current.has(canvas)) continue;
        try {
          pages.push({ pageId, canvas: canvas.transferControlToOffscreen() });
          transferredCanvasesRef.current.add(canvas);
        } catch {
          offscreenFailedRef.current = true;
          publishWorkerPresentation(false);
          setOffscreenFailed(true);
          return;
        }
      }
      const caretColor = resolveCaretPaintColor(innerHostRef.current);
      const caretStyle = { color: caretColor, width: DEFAULT_CARET_WIDTH };
      const signature = `${activePageIds.join(',')}|${dpr}|${zoom}|${caretColor}`;
      if (pages.length > 0 || signature !== offscreenSignatureRef.current) {
        offscreenSignatureRef.current = signature;
        void offscreenReplay.attach(pages, activePageIds, dpr, zoom, caretStyle).then((attached) => {
          // Publish on resolution regardless of replay generation: attach
          // resolutions are FIFO, so the last one reflects the worker's real
          // attachment state. Gating on the generation dropped the publish
          // whenever a frame landed while the first attach was still
          // rastering — i.e. on every document load — leaving presentation
          // permanently unpublished while the worker was in fact presenting.
          offscreenAttachedRef.current = attached;
          if (!offscreenFailedRef.current) publishWorkerPresentation(attached);
          if (attached) announcePresented(innerHostRef.current, displayList.pages.length);
          if (!attached) {
            // transient (no worker client yet) — clear the signature so the
            // next pass retries instead of permanently flipping surfaces
            offscreenSignatureRef.current = '';
          }
        }, () => {
          offscreenFailedRef.current = true;
          publishWorkerPresentation(false);
          setOffscreenFailed(true);
        });
      } else if (offscreenAttachedRef.current) {
        // Heal any publish lost to ordering (StrictMode remount, late
        // resolution): the worker is attached and this pass kept it active.
        publishWorkerPresentation(true);
        announcePresented(innerHostRef.current, displayList.pages.length);
      }
      return;
    }
    const glyphCache = glyphCacheRef.current ?? undefined;
    replayState.updateFrame(frame);
    const environment = { dpr, zoom, glyphCache, resolveImage };
    const preparations: CanvasReplayPreparation[] = [];
    for (const [i, page] of displayList.pages.entries()) {
      const retainedPage = frame?.pages[i];
      const pageKey = retainedPage ? retainedPage.pageId.toString() : `index:${page.pageIndex}`;
      const canvas = canvasesRef.current.get(pageKey);
      const ctx = canvas?.getContext('2d');
      if (!canvas || !ctx) continue;
      if (!pageInWindow(i)) {
        // release the off-window bitmap; the CSS-sized element stays for
        // geometry consumers. Dropping the presented mark makes re-entry
        // repaint through the ordinary remount rule below.
        if (canvas.width !== 0 || canvas.height !== 0) {
          canvas.width = 0;
          canvas.height = 0;
          replayState.release(canvas);
        }
        continue;
      }
      // A remounted canvas (surface-mode flip) has no pixels regardless of
      // the retained frame's damage set — always paint it.
      const presentation = replayState.prepare(
        canvas,
        retainedPage?.pageId,
        environment,
        retainedPage ? undefined : { drawn: page, revision: revisionOf(page) }
      );
      if (!presentation) continue;
      const content = near.use(page);
      // Raster off-DOM first. The connected canvas keeps its previous pixels
      // until every damaged page has finished all async image/glyph work.
      const buffer = document.createElement('canvas');
      preparations.push({
        buffer,
        // Sliced faces this page draws are readied first (the frame waits
        // for them up to a guard, then paints and repaints later): their
        // glyph runs paint outlines only, their markers the registered face.
        ready: (prepareSlicedPaint ? prepareSlicedPaint(content) : Promise.resolve(null))
          .then((sliced) => {
            if (sliced && sliced.changed.size > 0) glyphCache?.invalidateFonts(sliced.changed);
            return rasterizeDisplayPageToBackBuffer(buffer, content, {
              resolveImage,
              glyphCache,
              ...(sliced && { outlineOnlyFontIds: sliced.outlineOnlyFontIds, fontFamilies: sliced.fontFamilies }),
            }, dpr, zoom);
          }),
        present() {
          presentDisplayPageBackBuffer(canvas, buffer, content, zoom);
          replayState.didPresent(presentation);
        },
      });
    }
    void presentCanvasReplay(
      preparations,
      () => replayGeneration === replayGenerationRef.current
    ).then((presented) => {
      if (presented && preparations.length > 0) {
        announcePresented(innerHostRef.current, displayList.pages.length);
      }
    }, (error) => {
      if (replayGeneration === replayGenerationRef.current) {
        console.error('[CanvasRenderer] Canvas replay failed', error);
        // As painted as this frame gets: a host waiting on first paint goes on.
        announcePresented(innerHostRef.current, displayList.pages.length);
      }
    });
    return () => {
      replayGenerationRef.current += 1;
    };
    // glyphCacheReady is a redraw trigger (the cache itself is read via ref);
    // zoom re-runs the raster so the enlarged canvas paints at full resolution;
    // windowStart/windowEnd re-run it so pages entering the window paint and
    // the offscreen active set prunes pages that left it
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    displayList,
    frame,
    resolveImage,
    glyphCacheReady,
    lateOutlines,
    prepareSlicedPaint,
    offscreenEligible,
    offscreenFailed,
    offscreenReplay,
    zoom,
    windowPending,
    windowStart,
    windowEnd,
    publishWorkerPresentation,
  ]);

  // The host stays a full-width, un-transformed positioned box so the
  // interactive comment overlays (portalled in by DocxEditorPagedArea) anchor
  // their `50%`-centered X / host-relative Y to the page's un-shifted center.
  // Only the inner page column shifts left when the sidebar opens, mirroring
  // the DOM painter's viewport `translateX(-SIDEBAR_DOCUMENT_SHIFT)`. Pointer
  // routing reads each canvas's live `getBoundingClientRect`, so the transform
  // is factored out for free.
  return (
    <div
      ref={setHostRef}
      className={selectableText ? 'canvas-pages canvas-pages--selectable' : 'canvas-pages'}
      style={{ position: 'relative' }}
    >
      <div
        className="canvas-pages__column"
        style={{
          display: 'flex',
          flexDirection: 'column',
          alignItems: 'center',
          gap: pageGap,
          padding: pagesPadding,
          transform: sidebarOpen ? `translateX(-${SIDEBAR_DOCUMENT_SHIFT}px)` : undefined,
          transition: 'transform 0.2s ease',
        }}
      >
        {displayList.pages.map((page, i) => {
          const retainedPage = frame?.pages[i];
          const pageKey = retainedPage ? retainedPage.pageId.toString() : `index:${page.pageIndex}`;
          const surfaceKey = `${pageKey}:${offscreenEligible && !offscreenFailed ? 'offscreen' : 'dom'}`;
          // per-page wrapper so the mirror positions 1:1 over its canvas.
          // Every page keeps its DOM (canvas element, a11y mirror, SDT
          // overlay); the page window releases bitmap backing stores and
          // swaps the mirror of far pages for its plain-text form, so the
          // accessible document and page geometry never shrink.
          return (
            <CanvasPageSurface
              key={surfaceKey}
              page={page}
              near={near}
              revision={revisionOf(page)}
              pageKey={pageKey}
              zoom={zoom}
              interactive={interactive}
              deferChrome={!chromeInWindow(i)}
              fullMirror={mirrorInWindow(i)}
              selectableText={selectableText}
              flush={flush}
              registerCanvas={registerCanvas}
            />
          );
        })}
      </div>
    </div>
  );
}
