import { useEffect, useRef } from 'react';
import type { LinkedPictureEvent } from '../linkedPictures';
import { ToolbarMenuItem, popoverStyle } from './ui/ToolbarPrimitives';

export interface LinkedPictureMenuState {
  label: string;
  /** The right-click, client px. */
  x: number;
  y: number;
  picture: LinkedPictureEvent;
}

const MENU_WIDTH = 200;

/** A linked picture's context menu: the host's one item. */
export function LinkedPictureMenu({
  menu,
  onChoose,
  onClose,
}: {
  menu: LinkedPictureMenuState;
  onChoose: () => void;
  onClose: () => void;
}) {
  const menuRef = useRef<HTMLDivElement>(null);
  const closeRef = useRef(onClose);
  closeRef.current = onClose;

  useEffect(() => {
    menuRef.current?.querySelector('button')?.focus();
    const close = () => closeRef.current();
    const onPointerDown = (event: MouseEvent) => {
      if (!menuRef.current?.contains(event.target as Node)) close();
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') close();
    };
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    window.addEventListener('scroll', close, true);
    window.addEventListener('resize', close);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('scroll', close, true);
      window.removeEventListener('resize', close);
    };
  }, []);

  return (
    <div
      ref={menuRef}
      role="menu"
      aria-label={menu.label}
      onContextMenu={(event) => event.preventDefault()}
      style={{
        position: 'fixed',
        top: menu.y,
        left: Math.max(8, Math.min(menu.x, window.innerWidth - MENU_WIDTH - 8)),
        zIndex: 10000,
        width: MENU_WIDTH,
        ...popoverStyle,
      }}
    >
      <ToolbarMenuItem label={menu.label} onClick={onChoose} close={onClose} />
    </div>
  );
}
