import type { DisplayPage } from './displayList';

/**
 * A page a viewer keeps compact (Q864 A): its box, and `decode`, which builds
 * the page when it is drawn, printed, copied or read. The host picks the form.
 */
export interface CompactDisplayPage {
  pageIndex: number;
  width: number;
  height: number;
  /** The page, decoded afresh while it is kept compact: the caller reads it
   * and drops it when done. */
  decode(): DisplayPage;
}

/** A page as built, or kept compact. */
export type ShownDisplayPage = DisplayPage | CompactDisplayPage;

/** The page, a compact one decoded afresh: for a use that reads it once. */
export function displayPageContent(page: ShownDisplayPage): DisplayPage {
  return 'decode' in page ? page.decode() : page;
}

/**
 * Decodes compact pages through a cache of the last `bound` used, for the
 * pages near the viewport: a page painted again (a zoom, outlines arriving) or
 * given its positioned mirror decodes once, and one used longest ago goes.
 */
export function nearDisplayPages(bound: number): (page: ShownDisplayPage) => DisplayPage {
  const decoded = new Map<CompactDisplayPage, DisplayPage>();
  return (page) => {
    if (!('decode' in page)) return page;
    const content = decoded.get(page) ?? page.decode();
    decoded.delete(page);
    decoded.set(page, content);
    if (decoded.size > bound) decoded.delete(decoded.keys().next().value!);
    return content;
  };
}
