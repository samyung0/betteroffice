import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, test } from 'bun:test';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import {
  type CompactDisplayPage,
  type DisplayPage,
  nearDisplayPages,
} from '@betteroffice/docx/layout/render';
import { DocxDisplayListViewer } from '../DocxViewer';
import { textLayerText } from '../textLayer';

const { act, cleanup, render } = await import('@testing-library/react');

afterEach(() => cleanup());
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

/** Compact pages (Q864 A) whose decodes are watched: a WeakRef to each
 * decoded page's one text run, by page. */
function compactPages(count: number) {
  const decoded: WeakRef<object>[][] = Array.from({ length: count }, () => []);
  const pages: CompactDisplayPage[] = Array.from({ length: count }, (_, pageIndex) => ({
    pageIndex,
    width: 100,
    height: 100,
    decode() {
      const run = {
        kind: 'text',
        text: `Page ${pageIndex}`,
        x: 10,
        baselineY: 20,
        width: 50,
        font: '400 16px Calibri',
        color: '#000000',
        docStart: pageIndex * 10 + 1,
        docEnd: pageIndex * 10 + 7,
        blockId: pageIndex,
        lineIndex: 0,
      };
      decoded[pageIndex]!.push(new WeakRef(run));
      return { pageIndex, width: 100, height: 100, primitives: [run] } as unknown as DisplayPage;
    },
  }));
  return { decoded, pages };
}

/** The decoded runs still alive after a forced collection (a late one may spare two). */
async function alive(decoded: WeakRef<object>[][]): Promise<number[]> {
  await new Promise((resolve) => setTimeout(resolve, 0));
  Bun.gc(true);
  return decoded.flatMap((refs, index) => (refs.some((ref) => ref.deref() !== undefined) ? [index] : []));
}

test('a viewer keeps far pages compact: each is decoded for its screen-reader copy and dropped, the pages near the viewport stay decoded', async () => {
  const { decoded, pages } = compactPages(40);
  const { container } = render(<DocxDisplayListViewer displayList={{ pages }} />);
  // Far pages build their plain-text copy at idle time.
  await act(() => new Promise((resolve) => setTimeout(resolve, 300)));

  const layers = [...container.querySelectorAll<HTMLElement>('.canvas-page-mirror--selectable')];
  expect(layers.map((layer) => layer.textContent)).toEqual(pages.map(({ pageIndex }) => `Page ${pageIndex}`));
  expect(decoded.every((refs) => refs.length > 0)).toBe(true);
  const kept = await alive(decoded);
  // The pages near the top (the viewport and the window around it).
  expect(kept.length).toBeGreaterThan(0);
  expect(kept.length).toBeLessThanOrEqual(16 + 2);
  expect(kept.every((index) => index < 16)).toBe(true);
});

test('copying across far pages reads each from its compact page', async () => {
  const { pages } = compactPages(40);
  const { container } = render(<DocxDisplayListViewer displayList={{ pages }} />);
  await act(() => new Promise((resolve) => setTimeout(resolve, 300)));

  const host = container.querySelector<HTMLElement>('.canvas-pages')!;
  const range = document.createRange();
  range.selectNodeContents(host);
  expect(textLayerText(range, host, pages)).toBe(pages.map(({ pageIndex }) => `Page ${pageIndex}`).join('\n'));
});

test('pages decoded near the viewport stay decoded while among the last 16 used', async () => {
  const { decoded, pages } = compactPages(30);
  const near = nearDisplayPages(16);
  for (const page of pages) near(page);
  // One used lately is the same page again; one used before the last 16 is decoded afresh.
  near(pages[29]!);
  expect(decoded[29]).toHaveLength(1);
  near(pages[0]!);
  expect(decoded[0]).toHaveLength(2);

  expect((await alive(decoded)).length).toBeLessThanOrEqual(16 + 2);
  near(pages[29]!);
  expect(decoded[29]).toHaveLength(1);
});
