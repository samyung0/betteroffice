import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { initWasm, type ImagePrimitive } from '@betteroffice/pptx';
import type { LinkedPictureEvent } from './linkedPictures';
import type { PptxEditorApi, PptxEditorProps } from './PptxEditor';
import { PptxEditor } from './PptxEditor';

const root = resolve(import.meta.dir, '../../..');
const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, createEvent, fireEvent, render, waitFor } = await import(
  '@testing-library/react'
);

let fixture: Uint8Array;
let fonts: { family: string; bytes: Uint8Array }[];
let originalImage: typeof Image;

beforeAll(async () => {
  const [wasm, pptx, font] = await Promise.all([
    readFile(resolve(root, 'packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm')),
    readFile(resolve(root, 'apps/demo/public/betteroffice-demo.pptx')),
    readFile(resolve(root, 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')),
  ]);
  await initWasm(wasm);
  fixture = pptx;
  fonts = [{ family: 'Liberation Sans', bytes: font }];
  originalImage = globalThis.Image;
  class FakeImage {
    onload: (() => void) | null = null;
    naturalWidth = 400;
    naturalHeight = 200;
    set src(_value: string) {
      queueMicrotask(() => this.onload?.());
    }
  }
  globalThis.Image = FakeImage as unknown as typeof Image;
});

afterEach(cleanup);
afterAll(async () => {
  globalThis.Image = originalImage;
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47]);
const FILM = 'https://capy.example/film/1';

/** An editor with a picture linked to `FILM` inserted on slide 1. */
async function openLinked(props: Partial<PptxEditorProps> = {}) {
  const opened: PptxEditorApi[] = [];
  const clicks: LinkedPictureEvent[] = [];
  const errors: Error[] = [];
  const view = render(
    <PptxEditor
      file={fixture}
      fonts={fonts}
      onReady={(api) => opened.push(api)}
      onError={(error) => errors.push(error)}
      onLinkedPicture={(event) => clicks.push(event)}
      {...props}
    />
  );
  await waitFor(() => expect(opened.length).toBe(1), { timeout: 15_000 });
  const api = opened[0];
  await waitFor(() => expect(api.runCommand('view.zoom', 'fit')).toBe(true));
  await act(async () => {
    await api.insertImage(PNG, 'film.png', 'image/png', { link: FILM });
  });
  const shape = api.handle.snapshot().slides[0].shapes.find((item) => item.name === 'film.png')!;
  const frame = api.handle.layoutSlide(0);
  const picture = frame.primitives.find(
    (primitive): primitive is ImagePrimitive =>
      primitive.kind === 'image' && primitive.shapeId === shape.id
  )!;
  const canvas = view.getByTestId('pptx-slide-canvas');
  canvas.getBoundingClientRect = () => new DOMRect(10, 20, frame.width, frame.height);
  const center = { clientX: 10 + picture.x + picture.w / 2, clientY: 20 + picture.y + picture.h / 2 };
  const pointerDown = (init: { ctrlKey?: boolean; metaKey?: boolean } = {}) =>
    fireEvent(
      canvas,
      createEvent.pointerDown(canvas, { pointerId: 1, isPrimary: true, button: 0, ...center, ...init })
    );
  const pointerUp = () =>
    fireEvent(
      canvas,
      createEvent.pointerUp(canvas, { pointerId: 1, isPrimary: true, button: 0, ...center })
    );
  const expected: LinkedPictureEvent = {
    url: FILM,
    rect: { x: 10 + picture.x, y: 20 + picture.y, width: picture.w, height: picture.h },
  };
  return { api, canvas, center, clicks, errors, expected, picture, pointerDown, pointerUp, shape, view };
}

describe('PptxEditor linked pictures', () => {
  it('inserts a picture with its link, which the snapshot and display list carry', async () => {
    const { api, errors, picture, shape } = await openLinked();
    expect(shape.link).toBe(FILM);
    expect(picture.link).toBe(FILM);
    await expect(
      api.insertImage(PNG, 'bad.png', 'image/png', { link: 'javascript:alert(1)' })
    ).rejects.toThrow('picture link');
    expect(errors.length).toBe(1);
  }, 60_000);

  it('opens a link on Ctrl- or Cmd-click without selecting or dragging; a plain click selects', async () => {
    const { api, canvas, clicks, errors, expected, pointerDown, pointerUp, shape } = await openLinked();
    const selected = () => canvas.getAttribute('aria-label')?.includes('film.png');
    act(() => api.clearSelection());
    for (const modifier of [{ ctrlKey: true }, { metaKey: true }]) {
      pointerDown(modifier);
      pointerUp();
    }
    expect(clicks).toEqual([expected, expected]);
    expect(selected()).toBe(false);
    expect(api.handle.snapshot().slides[0].shapes.find((item) => item.id === shape.id)).toEqual(shape);

    pointerDown();
    pointerUp();
    expect(clicks.length).toBe(2);
    expect(selected()).toBe(true);
    expect(errors).toEqual([]);
  }, 60_000);

  it("offers the host's context menu item on a linked picture it is asked about", async () => {
    const asked: ImagePrimitive[] = [];
    const { canvas, center, clicks, errors, expected, picture, view } = await openLinked({
      linkedPictureAction: (candidate) => {
        asked.push(candidate);
        return candidate.link === FILM ? 'Play film' : null;
      },
    });
    fireEvent.contextMenu(canvas, { button: 2, ...center });
    expect(asked).toEqual([picture]);
    fireEvent.click(view.getByRole('menuitem', { name: 'Play film' }));
    expect(clicks).toEqual([expected]);
    expect(view.queryByRole('menuitem', { name: 'Play film' })).toBeNull();
    expect(canvas.getAttribute('aria-label')).toContain('film.png');
    expect(errors).toEqual([]);
  }, 60_000);

  it('treats a linked picture the host refuses as an ordinary picture', async () => {
    const { api, canvas, center, clicks, pointerDown, pointerUp, view } = await openLinked({
      linkedPictureAction: () => null,
    });
    fireEvent.contextMenu(canvas, { button: 2, ...center });
    expect(view.queryByRole('menu')).toBeNull();
    act(() => api.clearSelection());
    pointerDown({ ctrlKey: true });
    pointerUp();
    expect(clicks).toEqual([]);
    expect(canvas.getAttribute('aria-label')).toContain('film.png');
  }, 60_000);

  it("passes the host's full screen to its show", async () => {
    let requests = 0;
    const { api, view } = await openLinked({
      presentationFullscreen: { active: false, request: () => requests++ },
    });
    act(() => {
      api.runCommand('view.present');
    });
    fireEvent.click(view.getByRole('button', { name: 'Full screen' }));
    expect(requests).toBe(1);
  }, 60_000);
});
