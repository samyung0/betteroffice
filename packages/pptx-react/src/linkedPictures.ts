import type { ImagePrimitive, SlideDisplayList } from '@betteroffice/pptx';
import { type SlidePoint, farEdge, localPoint } from './interactions';

/** A click on a picture with a link. */
export interface LinkedPictureEvent {
  url: string;
  /** The picture's box in its document's viewport, CSS px. */
  rect: { x: number; y: number; width: number; height: number };
}

type LinkedPicture = ImagePrimitive & { link: string };

/** The topmost picture with a link under a frame point. */
export function linkedPictureAt(
  frame: Pick<SlideDisplayList, 'primitives'>,
  point: SlidePoint
): LinkedPicture | null {
  for (let index = frame.primitives.length - 1; index >= 0; index -= 1) {
    const primitive = frame.primitives[index];
    if (primitive.kind !== 'image' || !primitive.link) continue;
    const local = localPoint(primitive, point);
    if (
      local.x >= Math.fround(primitive.x) &&
      local.x <= farEdge(primitive.x, primitive.w) &&
      local.y >= Math.fround(primitive.y) &&
      local.y <= farEdge(primitive.y, primitive.h)
    ) {
      return primitive as LinkedPicture;
    }
  }
  return null;
}

/** The event for a picture drawn in `frame` on a canvas at `canvas` (client px). */
export function linkedPictureEvent(
  picture: LinkedPicture,
  frame: Pick<SlideDisplayList, 'width' | 'height'>,
  canvas: { left: number; top: number; width: number; height: number }
): LinkedPictureEvent {
  const angle = ((picture.transform?.rotationDeg ?? 0) * Math.PI) / 180;
  const width = Math.abs(picture.w * Math.cos(angle)) + Math.abs(picture.h * Math.sin(angle));
  const height = Math.abs(picture.w * Math.sin(angle)) + Math.abs(picture.h * Math.cos(angle));
  const scaleX = canvas.width / frame.width;
  const scaleY = canvas.height / frame.height;
  return {
    url: picture.link,
    rect: {
      x: canvas.left + (picture.x + (picture.w - width) / 2) * scaleX,
      y: canvas.top + (picture.y + (picture.h - height) / 2) * scaleY,
      width: width * scaleX,
      height: height * scaleY,
    },
  };
}
