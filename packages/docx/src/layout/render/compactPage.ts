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
 * Compact pages near the viewport, decoded once and kept while among the last
 * `bound` used: a page painted again (a zoom, outlines arriving) or given its
 * positioned mirror decodes once, and one used longest ago goes.
 */
export class NearDisplayPages {
  private readonly decoded = new Map<CompactDisplayPage, DisplayPage>();

  constructor(private readonly bound: number) {}

  /** The page, a compact one decoded unless kept, now the one used last. */
  use(page: ShownDisplayPage): DisplayPage {
    if (!('decode' in page)) return page;
    const content = this.decoded.get(page) ?? page.decode();
    this.decoded.delete(page);
    this.decoded.set(page, content);
    if (this.decoded.size > this.bound) this.decoded.delete(this.decoded.keys().next().value!);
    return content;
  }

  /** The page, a compact one kept or else decoded afresh: what is kept stays as it was. */
  read(page: ShownDisplayPage): DisplayPage {
    return ('decode' in page && this.decoded.get(page)) || displayPageContent(page);
  }

  /** Drops the kept pages `pages` no longer holds at their index: a new layout replaced them. */
  retain(pages: readonly ShownDisplayPage[]): void {
    for (const page of this.decoded.keys()) if (pages[page.pageIndex] !== page) this.decoded.delete(page);
  }
}
