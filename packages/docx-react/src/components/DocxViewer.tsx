import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  openDocumentViewer,
  type DocxViewerAnalysis,
} from '@betteroffice/docx/viewer';
import {
  createCanvasImageResolver,
  type DisplayList,
  type ShownDisplayPage,
} from '@betteroffice/docx/layout/render';
import { CanvasPagesView } from './DocxEditor/CanvasPagesView';
import {
  type DocxZoom,
  fitZoom,
  scrollerOf,
  usePaneWidth,
  usePinchZoom,
} from './DocxEditor/pageZoom';
import { DefaultLoadingIndicator, ParseError } from './DocxEditorHelpers';
import { useTextLayer } from './textLayer';

export interface DocxViewerProps {
  documentBuffer: ArrayBuffer | Uint8Array;
  zoom?: number;
  onAnalysis?: (analysis: DocxViewerAnalysis) => void;
  onError?: (error: Error) => void;
}

export interface DocxDisplayListViewerProps {
  /** A host may keep pages compact (Q864 A): each is decoded when painted or read. */
  displayList: { pages: readonly ShownDisplayPage[] };
  /** 'fit' fits the widest page to the viewer's width, at most 100%. */
  zoom?: DocxZoom;
  /** A two-finger pinch zooms the pages; the level goes to `onZoomChange`. */
  pinchZoom?: boolean;
  onZoomChange?: (zoom: number) => void;
  /** Pages abut with no gap, padding or shadow, as a reading layout's do. */
  flush?: boolean;
  /**
   * While more pages are still to come after `displayList`'s: the widest page
   * of the whole document, which the fit takes so it holds as they arrive.
   * The pages grow as they come, windowed from the first paint.
   */
  morePages?: { width: number };
}

/**
 * Canvas surface for hosts that parse/layout in a disposable worker, with a
 * selectable text layer over the pages (see textLayer.ts).
 */
export function DocxDisplayListViewer({
  displayList,
  zoom = 1,
  pinchZoom = false,
  onZoomChange,
  flush = false,
  morePages,
}: DocxDisplayListViewerProps) {
  const resolveImage = useMemo(() => createCanvasImageResolver(), []);
  const hostRef = useRef<HTMLDivElement>(null);
  useTextLayer(hostRef, displayList.pages);
  // The scroll pane: its width is the fit's (the pages' host is as wide as a
  // zoomed page), and the whole of it takes a pinch, gutters included.
  const paneRef = useRef<HTMLElement | null>(null);
  useLayoutEffect(() => {
    paneRef.current = hostRef.current && scrollerOf(hostRef.current);
  }, []);
  const paneWidth = usePaneWidth(paneRef, zoom === 'fit');
  // The widest page to come counts, so the fit holds as they arrive.
  const comingWidth = morePages?.width ?? 0;
  const pageWidth = useMemo(
    () => Math.max(comingWidth, ...displayList.pages.map((page) => page.width)),
    [displayList, comingWidth]
  );
  // 100% only until the pane is first measured, before anything paints.
  const level = zoom === 'fit' ? (fitZoom(paneWidth, pageWidth) ?? 1) : zoom;
  usePinchZoom({
    target: paneRef,
    content: hostRef,
    enabled: pinchZoom,
    zoom: level,
    onZoom: onZoomChange,
  });
  return (
    <CanvasPagesView
      displayList={displayList}
      flush={flush}
      glyphOutlineProvider={false}
      hostRef={hostRef}
      interactive={false}
      morePages={morePages !== undefined}
      resolveImage={resolveImage}
      selectableText
      zoom={level}
    />
  );
}

/** Read-only DOCX surface. The editing WASM is never imported by this component. */
export function DocxViewer({
  documentBuffer,
  zoom = 1,
  onAnalysis,
  onError,
}: DocxViewerProps) {
  const [displayList, setDisplayList] = useState<DisplayList | null>(null);
  const [error, setError] = useState<Error | null>(null);

  useEffect(() => {
    let cancelled = false;
    let dispose: (() => void) | undefined;
    setDisplayList(null);
    setError(null);
    const bytes =
      documentBuffer instanceof Uint8Array
        ? documentBuffer
        : new Uint8Array(documentBuffer);
    void openDocumentViewer(bytes)
      .then((handle) => {
        dispose = () => handle.dispose();
        if (cancelled) {
          handle.dispose();
          return;
        }
        const list = handle.displayList();
        setDisplayList(list);
        onAnalysis?.({ format: 'docx', pageCount: list.pages.length });
      })
      .catch((value: unknown) => {
        if (cancelled) return;
        const next = value instanceof Error ? value : new Error(String(value));
        setError(next);
        onError?.(next);
      });
    return () => {
      cancelled = true;
      dispose?.();
    };
  }, [documentBuffer, onAnalysis, onError]);

  if (error) return <ParseError message={error.message} />;
  if (!displayList) return <DefaultLoadingIndicator />;
  return <DocxDisplayListViewer displayList={displayList} zoom={zoom} />;
}
