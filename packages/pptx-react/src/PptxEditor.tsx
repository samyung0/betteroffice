import {
  initWasm,
  installEmbeddedFonts,
  metafileImageBytes,
  openPresentation,
  paintSlide,
  presentationImageBlob,
  PRESENCE_LABEL_DURATION_MS,
  sizeCanvasForSlide,
  slideToPng,
  EquationTextError,
  StaleProposalError,
} from '@betteroffice/pptx';
import type {
  CanvasImageResolver,
  CollaborationReplica,
  DeckSnapshot,
  HitTestResult,
  ParagraphAlignment,
  PptxPresence,
  PptxPresencePeer,
  PptxFontFace,
  PresentationHandle,
  Proposal,
  ProposalDiffSlide,
  SlideDisplayList,
  RunAttribute,
  ShapeSnapshot,
  StorySnapshot,
  TextAnchorValue,
  TextBoxPrimitive,
  TextStylePatch,
} from '@betteroffice/pptx';
import type { Translations } from '@betteroffice/pptx-i18n';
import { LocaleProvider, useTranslation } from './i18n';
import { ProposalsPanel } from './components/ProposalsPanel';
import { ProposalCanvasOverlay, ProposalCanvasToolbar, ProposalNotesDiff, useProposalCanvas } from './components/ProposalCanvas';
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from 'react';
import type {
  CSSProperties,
  KeyboardEvent,
  MouseEvent,
  PointerEvent,
} from 'react';
import { EditorToolbar } from './components/EditorToolbar';
import { PresentationOverlay } from './components/PresentationOverlay';
import { LinkedPictureMenu, type LinkedPictureMenuState } from './components/LinkedPictureMenu';
import {
  type LinkedPictureAction,
  type LinkedPictureEvent,
  linkedPictureAt,
  linkedPictureEvent,
} from './linkedPictures';
import { type NotesWindow, ownNotesWindow } from './notesWindow';
import type {
  FormattingAction,
  PptxEditorTool,
  PptxShapePreset,
  PptxZoom,
  SelectionFormatting,
  ShapeFormattingAction,
  ShapeZOrder,
  SlideLayoutOption,
  ToolbarProps,
} from './components/Toolbar';
import { SHAPE_PRESETS } from './components/Toolbar';
import { ToolbarButton, toolbarFont } from './components/ui/ToolbarPrimitives';
import { IconSetContext, type IconSet, ToolbarIcon } from './components/ui/ToolbarIcon';
import { PPTX_COMMAND_IDS, type PptxCommandId, type PptxCommandState } from './commands';
import {
  RESIZE_HANDLES,
  canResizeShape,
  canMoveShape,
  findShape,
  findTopLevelShape,
  frameBoundsForShape,
  gestureOwnsPointer,
  pointerTargetAtPoint,
  indexShapes,
  movedShapePosition,
  passedDragThreshold,
  handleAnchor,
  resizeCommitDelta,
  resizeCursor,
  resizedShapeBox,
  resizedShapeBounds,
  shapeTargetExists,
  slidePoint,
  textLocationAtPoint,
} from './interactions';
import type { FrameBounds, HoverTarget, ResizeHandle, SlidePoint } from './interactions';
import {
  groupPresenceBySlide,
  groupShapePresence,
  limitPresence,
  type BoundedPresence,
} from './presence-rendering';
import {
  effectiveStyleFromSelection,
  paragraphAlignmentFromSelection,
  selectionFormattingFromStory,
  storyFormattingFromStory,
  storyTextRanges,
  typingStyle,
} from './textFormatting';
import type { EffectiveTextStyle } from './textFormatting';
import {
  BULLET_PRESETS,
  NUMBER_PRESETS,
  indentLevels,
  paragraphFormatting,
  presetLevels,
  selectedParagraphs,
  type ListKind,
  type ListPresetId,
  type ParagraphFormatting,
} from './paragraphFormatting';
import { DEFAULT_FONT_SIZES, LINE_SPACINGS, nextFontSize } from './components/Toolbar';
import { shapeFormattingFromShape } from './shapeFormatting';
import { joinedClipboard, shapeClipboard, storyClipboard, type ClipboardText } from './clipboard';
import { imageCache } from './imageCache';
import { caretColors } from './caretColors';
import {
  caretGoalX,
  caretLineIndex,
  extendTextRange,
  lineEdge,
  sameCaretGoalKey,
  textRangeAt,
  verticalCaretMove,
  wordBoundary,
} from './textSelection';
import type { CaretLine, TextSelectionGranularity } from './textSelection';

export interface PptxTextSelection {
  shapeId: string;
  storyId: string;
  anchor: number;
  focus: number;
  focusLine?: number;
}

export interface PptxTextSelectionTarget {
  /** 1-based slide number. */
  slide: number;
  shapeId: string;
  storyId: string;
  start: number;
  end: number;
}

export type PptxPointPosition = HitTestResult & { slide: number; slideId: string };

export interface PptxEditorApi {
  /** Waits for accepted input; rejects during unfinished pointer gestures. */
  flushPendingInput: () => Promise<void>;
  /** Client coordinates; returns null outside slide content. */
  getPositionAtPoint: (clientX: number, clientY: number) => PptxPointPosition | null;
  clearSelection: () => void;
  focus: () => void;
  /** Accepts a 1-based slide number. */
  goToSlide: (slide: number) => boolean;
  handle: PresentationHandle;
  refresh: () => void;
  refreshProposals: () => void;
  /** Serialize the presentation back to .pptx bytes, edits included. */
  save: () => Uint8Array;
  /** Also navigates to the slide. */
  selectText: (target: PptxTextSelectionTarget) => boolean;
  /** Runs a host menu command; false when it is unavailable now. */
  runCommand: (id: PptxCommandId, value?: string) => boolean;
  /**
   * Inserts an image a host picked, as the toolbar's image button does, with
   * the picked file's MIME `type` (without it, the name's extension gives the
   * type). `link` gives the picture an http(s) click link. Rejects when
   * inserting is unavailable or the link is refused.
   */
  insertImage: (
    bytes: Uint8Array,
    name: string,
    type?: string,
    options?: { link?: string }
  ) => Promise<void>;
}

export interface PptxEditorCollaborationOptions {
  clientId: number;
  initialUpdate?: Uint8Array;
  onReplica?: (replica: CollaborationReplica | null) => void;
  presence?: PptxPresence;
}

export interface PptxEditorProps {
  file?: Uint8Array;
  /** Font faces; equivalent inline arrays do not reopen the presentation. */
  fonts: ReadonlyArray<PptxFontFace>;
  clientId?: number;
  collaboration?: PptxEditorCollaborationOptions;
  i18n?: Translations;
  className?: string;
  /** Download name for the save button; falls back to `presentation.pptx`. */
  fileName?: string;
  /** 1-based; clamped to the deck. */
  initialSlide?: number;
  onReady?: (api: PptxEditorApi) => void;
  /**
   * Called once per opened deck, once its first slide is painted (pictures
   * included), with the deck the editor holds: read it there, do not keep it.
   */
  onFirstPaint?: (snapshot: Readonly<DeckSnapshot>) => void;
  onChange?: (snapshot: DeckSnapshot) => void;
  onError?: (error: Error) => void;
  onPendingChange?: (pending: boolean) => void;
  /** Receives the saved bytes; without it, saving downloads the file. */
  onSave?: (bytes: Uint8Array) => void;
  /** Return true for built-in saving; false or void handles/cancels the request. */
  onSaveRequest?: () => boolean | void | Promise<boolean | void>;
  /** Turns each inserted image file into the one the deck gets (e.g. a size cap); a rejection cancels the insert and reaches onError. */
  prepareImage?: (file: File) => Promise<File>;
  /** Blocks user edits; navigation and selection remain available. */
  readOnly?: boolean;
  /** A flat toolbar row of `--pptx-toolbar-height` (40px) instead of the rounded rail. */
  singleRowToolbar?: boolean;
  /** The toolbar as a ribbon the host lays out (`ToolbarProps.ribbon`). */
  ribbon?: ToolbarProps['ribbon'];
  /** Replaces every toolbar icon; without it the built-in drawings stay. */
  icons?: IconSet;
  /** The agent proposals button and panel, when the engine supports them. */
  showProposals?: boolean;
  /** The toolbar's Present button; hosts with their own run `view.present`. */
  showPresentButton?: boolean;
  /** Single-row toolbar controls hosts hide on narrow screens. */
  showFontPicker?: boolean;
  showFontSizePicker?: boolean;
  showZoomControl?: boolean;
  /** Puts the slide strip under the slide at any width, as an editor under 640px has it. */
  stripBelow?: boolean;
  /** The zoom it opens at (default 'fit'); the toolbar and `view.zoom` change it. */
  initialZoom?: PptxZoom;
  /** Called whenever what `runCommand` can do changes, for host menus. */
  onCommandState?: (state: PptxCommandState) => void;
  /** Whether the speaker notes panel starts open; it starts hidden. */
  defaultSpeakerNotes?: boolean;
  /** Called when the Notes button or `view.speakerNotes` shows or hides the notes. */
  onSpeakerNotesChange?: (visible: boolean) => void;
  /**
   * Presenter view's speaker notes window; by default the editor opens its
   * own pop-up (`ownNotesWindow`). A sandboxed host hands over the one it opened.
   */
  notesWindow?: NotesWindow;
  /** The notes window's text size in px (`NOTES_SIZES`); 24 by default. */
  defaultPresenterNotesSize?: number;
  onPresenterNotesSizeChange?: (size: number) => void;
  /** Called as a show starts and ends, e.g. for a host to give its frame the page. */
  onPresentingChange?: (presenting: boolean) => void;
  /**
   * A text story the host marks (a citation): its lines on the slide on screen
   * are filled in `color` while its text still `holds` what it marks (checked
   * on every change; the mark never moves with the text), and a zoomed slide
   * scrolls the first into view once per mark. Display only: no edit, no
   * selection, nothing peers see.
   */
  textMark?: { storyId: string; color: string; holds: (text: string) => boolean } | null;
  /**
   * A Ctrl- or Cmd-click on a linked picture the host plays, its context menu
   * item, or a click on one in the show.
   */
  onLinkedPicture?: (event: LinkedPictureEvent) => void;
  /**
   * Given the topmost linked picture under the pointer, the label of its
   * context menu item, or null for an ordinary picture. Without it, every
   * http(s) link plays and pictures get no menu item.
   */
  linkedPictureAction?: LinkedPictureAction;
  /** Full screen the host owns for the show (`PresentationOverlay`'s `fullscreen`). */
  presentationFullscreen?: { active: boolean; request: () => void };
}

interface EditorModel {
  snapshot: DeckSnapshot;
  slideIndex: number;
  frame: SlideDisplayList | null;
  thumbnails: Map<string, SlideDisplayList>;
  /** The layout key each thumbnail was laid out under; none for the active slide's frame. */
  thumbnailKeys: Map<string, string>;
}

interface PptxShapeSelection {
  slideId: string;
  shapeId: string;
}

type PointerGesture =
  | {
      kind: 'text';
      pointerId: number;
      slideId: string;
      shapeId: string;
      storyId: string;
      anchor: number;
      focus: number;
      focusLine?: number;
      granularity: 'character' | TextSelectionGranularity;
      clickCount: number;
      clickShapeId: string;
      startClientX: number;
      startClientY: number;
      dragging: boolean;
    }
  | {
      kind: 'shape';
      pointerId: number;
      slideId: string;
      shapeId: string;
      /** Select all's objects, dragged together. */
      shapeIds?: string[];
      startClientX: number;
      startClientY: number;
      start: SlidePoint;
      last: SlidePoint;
      dragThreshold: number;
      clickCount: number;
      dragging: boolean;
    }
  | {
      kind: 'textBox';
      pointerId: number;
      slideId: string;
      start: SlidePoint;
      last: SlidePoint;
    }
  | {
      kind: 'shapeInsert';
      pointerId: number;
      slideId: string;
      geometry: PptxShapePreset;
      start: SlidePoint;
      last: SlidePoint;
    };

interface ShapeDragPreview {
  shapeIds: string[];
  delta: SlidePoint;
}

interface RemoteShapePresence {
  peer: PptxPresencePeer;
  peerCount: number;
  shapeId: string;
  bounds: FrameBounds;
}

interface TextBoxPreview {
  start: SlidePoint;
  end: SlidePoint;
}

interface RecentCanvasClick {
  slideId: string;
  shapeId: string;
  clientX: number;
  clientY: number;
  timeStamp: number;
  count: number;
}

const PPTX_MIME =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation';

// the png download name derived from the deck name: swap .pptx for the slide.
// A picture's bytes for display: EMF and WMF pictures the browser cannot draw
// go through the engine's SVG replay (upstream #1820); a refused replay paints
// nothing, as the undecodable original would.
function displayBytes(handle: PresentationHandle, assetId: string): Uint8Array | undefined {
  const bytes = metafileImageBytes(handle.mediaBytes(assetId), () => handle.metafileSvg(assetId));
  return bytes.byteLength ? bytes : undefined;
}

function pngName(fileName: string | undefined, slideIndex: number): string {
  const stem = (fileName ?? 'presentation.pptx').replace(/\.pptx$/i, '');
  return `${stem}-slide-${slideIndex + 1}.png`;
}

// trigger a browser download of a byte blob under the given name and mime type.
function downloadBytes(bytes: Uint8Array, name: string, mime: string): void {
  const blob = new Blob([new Uint8Array(bytes)], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

/** Reads a file as a `data:` URL, e.g. for handing an image to `<img>`/`Image`. */
function readFileAsDataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = () => reject(reader.error ?? new Error('failed to read the file'));
    reader.readAsDataURL(file);
  });
}

/** The pixel size a `data:` image URL decodes to. */
function loadImageSize(dataUrl: string): Promise<{ width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve({ width: image.naturalWidth, height: image.naturalHeight });
    image.onerror = () => reject(new Error('failed to decode the image'));
    image.src = dataUrl;
  });
}

const MAX_INSERT_IMAGE_BYTES = 8 * 1024 * 1024;
const INSERT_IMAGE_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp', svg: 'image/svg+xml',
};

/** Windows/Office caret phase. */
const CARET_BLINK_MS = 530;

/** Thumbnails paint at the strip's room beside the slide number and show at the width the button leaves, less beside the strip's scrollbar. */
const THUMBNAIL_WIDTH = 126;
/** Below this editor width the strip is a row of smaller thumbnails under the slide. */
const NARROW_LAYOUT_WIDTH = 640;
const NARROW_THUMBNAIL_WIDTH = 96;

/** Screen-space diameter of a resize grip. */
const HANDLE_SIZE = 9;

const initialStyle: EffectiveTextStyle = {
  bold: false,
  italic: false,
  underline: 'none',
  fontSizePt: 24,
  color: '#111827',
  fontFamily: 'Arial',
  strike: null,
  highlight: null,
  baselinePct: null,
};

/** Google Slides' "Add space before/after paragraph". */
const PARAGRAPH_SPACE_PT = 10;
/** Superscript and subscript baselines, as PowerPoint writes them. */
const SUPERSCRIPT_PCT = 30;
const SUBSCRIPT_PCT = -25;
const DEFAULT_LIST_PRESETS: Record<ListKind, ListPresetId> = { bullet: 'disc', number: 'decimal' };

export function PptxEditor({
  i18n,
  icons,
  ...props
}: PptxEditorProps) {
  return (
    <LocaleProvider i18n={i18n}>
      <IconSetContext.Provider value={icons ?? null}>
        <PptxEditorContent {...props} />
      </IconSetContext.Provider>
    </LocaleProvider>
  );
}

function PptxEditorContent({
  file,
  fonts,
  clientId,
  collaboration,
  className,
  fileName,
  initialSlide,
  onReady,
  onFirstPaint,
  onChange,
  onError,
  onPendingChange,
  onSave,
  onSaveRequest,
  prepareImage,
  readOnly = false,
  singleRowToolbar = false,
  ribbon,
  showProposals = true,
  showPresentButton = true,
  showFontPicker = true,
  showFontSizePicker = true,
  showZoomControl = true,
  stripBelow = false,
  initialZoom = 'fit',
  onCommandState,
  defaultSpeakerNotes = false,
  onSpeakerNotesChange,
  notesWindow: hostNotesWindow,
  defaultPresenterNotesSize,
  onPresenterNotesSizeChange,
  onPresentingChange,
  textMark,
  onLinkedPicture,
  linkedPictureAction,
  presentationFullscreen,
}: Omit<PptxEditorProps, 'i18n' | 'icons'>) {
  const { t } = useTranslation();
  const decodeImageError = t('errors.decodeSlideImage');
  const collaborationClientId = collaboration?.clientId ?? clientId;
  const collaborationInitialUpdate = collaboration?.initialUpdate;
  const collaborationOnReplica = collaboration?.onReplica;
  const collaborationPresence = collaboration?.presence;
  const handleRef = useRef<PresentationHandle | null>(null);
  const modelRef = useRef<EditorModel | null>(null);
  const pendingInputRef = useRef(new Set<Promise<void>>());
  const pendingSaveRef = useRef<Promise<void> | null>(null);
  const textInputRef = useRef<HTMLTextAreaElement>(null);
  const inputFailureRef = useRef<Error | null>(null);
  const compositionRef = useRef<{
    handle: PresentationHandle | null;
    selection: PptxTextSelection;
    done: Promise<void>;
    finish: () => void;
    ending: boolean;
  } | null>(null);
  const hostPointRef = useRef<(x: number, y: number) => PptxPointPosition | null>(() => null);
  const flushPendingInput = useCallback(async (opened: PresentationHandle) => {
    if (handleRef.current !== opened) throw new Error('Presentation is no longer open');
    if (inputFailureRef.current) throw inputFailureRef.current;
    while (compositionRef.current) {
      await compositionRef.current.done;
      if (handleRef.current !== opened) throw new Error('Presentation changed while composing');
    }
    if (inputFailureRef.current) throw inputFailureRef.current;
    while (pendingInputRef.current.size) {
      await Promise.all([...pendingInputRef.current]);
      if (handleRef.current !== opened) throw new Error('Presentation changed while flushing input');
    }
    if (pointerGestureRef.current || resizeRef.current) {
      throw new Error('Finish the pointer gesture before flushing input');
    }
  }, []);
  const initialSlideRef = useRef(initialSlide);
  const onReadyRef = useRef(onReady);
  const onFirstPaintRef = useRef(onFirstPaint);
  onFirstPaintRef.current = onFirstPaint;
  const firstPaintPendingRef = useRef(false);
  const runCommandRef = useRef<(id: PptxCommandId, value?: string) => boolean>(() => false);
  const insertImageRef = useRef<PptxEditorApi['insertImage']>(() => Promise.resolve());
  const onCommandStateRef = useRef(onCommandState);
  onCommandStateRef.current = onCommandState;
  const onChangeRef = useRef(onChange);
  const onErrorRef = useRef(onError);
  const onPendingChangeRef = useRef(onPendingChange);
  onPendingChangeRef.current = onPendingChange;
  const stageRef = useRef<HTMLDivElement>(null);
  const canvasHostRef = useRef<HTMLDivElement>(null);
  const rootRef = useRef<HTMLDivElement>(null);
  const [narrowEditor, setNarrowEditor] = useState(false);
  const narrowLayout = stripBelow || narrowEditor;
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const pictureInputRef = useRef<HTMLInputElement>(null);
  const [stageFocused, setStageFocused] = useState(false);
  const caretGoalRef = useRef<{
    shapeId: string;
    position: number;
    lineIndex?: number;
    goalX: number;
  } | null>(null);
  const resizeRef = useRef<{
    pointerId: number;
    handle: ResizeHandle;
    start: SlidePoint;
    slideId: string;
    shapeId: string;
    delta: SlidePoint;
  } | null>(null);
  const [resizeDelta, setResizeDelta] = useState<SlidePoint | null>(null);
  const pointerGestureRef = useRef<PointerGesture | null>(null);
  const recentClickRef = useRef<RecentCanvasClick | null>(null);
  const imageCacheRef = useRef(imageCache());
  const stableFonts = useStableFontFaces(fonts);
  const [model, setModel] = useState<EditorModel | null>(null);
  const [selection, setSelection] = useState<PptxTextSelection | null>(null);
  const selectionRef = useRef(selection);
  selectionRef.current = selection;
  /** The selection the last text edit left; a different one means the caret moved. */
  const editedSelectionRef = useRef<PptxTextSelection | null>(null);
  const [shapeSelection, setShapeSelection] = useState<PptxShapeSelection | null>(null);
  /** Select all's objects; a text or single-object selection replaces it. */
  const [multiSelection, setMultiSelection] = useState<{
    slideId: string;
    shapeIds: string[];
  } | null>(null);
  useEffect(() => {
    if (selection || shapeSelection) setMultiSelection(null);
  }, [selection, shapeSelection]);
  /** The empty caret paragraph the current frame draws a marker for. */
  const frameCaretRef = useRef<string | null>(null);
  // The input holds focus for a shape too, so a copy event reaches it.
  useEffect(() => {
    if ((selection || shapeSelection || multiSelection) && document.activeElement === stageRef.current) textInputRef.current?.focus({ preventScroll: true });
  }, [selection, shapeSelection, multiSelection]);
  const [dragPreview, setDragPreview] = useState<ShapeDragPreview | null>(null);
  const [textBoxPreview, setTextBoxPreview] = useState<TextBoxPreview | null>(null);
  const [textStyle, setTextStyle] = useState(initialStyle);
  const [historyState, setHistoryState] = useState({ canUndo: false, canRedo: false });
  const [zoom, setZoom] = useState<PptxZoom>(initialZoom);
  const [activeTool, setActiveTool] = useState<PptxEditorTool>('select');
  const [hoverTarget, setHoverTarget] = useState<HoverTarget | null>(null);
  const [linkHover, setLinkHover] = useState(false);
  const [linkMenu, setLinkMenu] = useState<LinkedPictureMenuState | null>(null);
  const [viewport, setViewport] = useState({ width: 0, height: 0 });
  const [error, setError] = useState<string | null>(null);
  const [loading, setLoading] = useState(false);
  const [collaborationReplica, setCollaborationReplica] =
    useState<CollaborationReplica | null>(null);
  const [remotePeers, setRemotePeers] = useState<readonly PptxPresencePeer[]>([]);
  // The slide a show starts from; null while not presenting.
  const [presenting, setPresenting] = useState<number | null>(null);
  const [ownNotes] = useState(() => ownNotesWindow());
  const notesWindow = hostNotesWindow ?? ownNotes;
  const presentingChangeRef = useRef(onPresentingChange);
  presentingChangeRef.current = onPresentingChange;
  const isPresenting = presenting !== null;
  useEffect(() => {
    if (isPresenting) presentingChangeRef.current?.(true);
    return () => {
      if (isPresenting) presentingChangeRef.current?.(false);
    };
  }, [isPresenting]);
  const [speakerNotes, setSpeakerNotes] = useState(defaultSpeakerNotes);
  const [proposals, setProposals] = useState<Proposal[]>([]);
  const [proposalsOpen, setProposalsOpen] = useState(false);
  const proposalButtonRef = useRef<HTMLButtonElement>(null);
  const canvasReview = useProposalCanvas(
    handleRef.current,
    readOnly ? [] : proposals,
    model?.snapshot,
    model?.slideIndex ?? 0
  );
  const [paintedReview, setPaintedReview] = useState<ProposalDiffSlide | null>(null);
  const resolveDeckImage = useMemo(() => imageCacheRef.current.resolver(
    (assetId) => {
      const handle = handleRef.current;
      return handle ? displayBytes(handle, assetId) : undefined;
    }, decodeImageError), [decodeImageError]);

  useEffect(() => {
    if (!canvasReview.reviewing) return;
    setSelection(null);
    setShapeSelection(null);
    pointerGestureRef.current = null;
    resizeRef.current = null;
    setResizeDelta(null);
    setDragPreview(null);
    setTextBoxPreview(null);
  }, [canvasReview.reviewing]);

  useEffect(() => {
    if (!readOnly) return;
    setActiveTool('select');
    setProposalsOpen(false);
    pointerGestureRef.current = null;
    resizeRef.current = null;
    recentClickRef.current = null;
    setResizeDelta(null);
    setDragPreview(null);
    setTextBoxPreview(null);
  }, [readOnly]);

  useEffect(() => {
    const pending = compositionRef.current;
    if (!pending || (!readOnly && !canvasReview.reviewing && selection === pending.selection)) return;
    inputFailureRef.current = new Error('Composition interrupted by an unavailable text selection');
    compositionRef.current = null;
    if (textInputRef.current) textInputRef.current.value = '';
    pending.finish();
  }, [readOnly, canvasReview.reviewing, selection]);

  onReadyRef.current = onReady;
  initialSlideRef.current = initialSlide;
  onChangeRef.current = onChange;
  onErrorRef.current = onError;
  modelRef.current = model;
  const imageInsertAllowedRef = useRef(false);
  imageInsertAllowedRef.current = !readOnly && !canvasReview.reviewing;

  /** `refused`: the host turned the input down (prepareImage) and shows it. */
  const reportError = useCallback((value: unknown, refused = false) => {
    const next = value instanceof Error ? value : new Error(String(value));
    // A refusal is the host's to show; the editor's own box is for failures.
    if (!(refused || next instanceof EquationTextError)) setError(next.message);
    onErrorRef.current?.(next);
  }, []);

  /** `refreshAll` lays out every other slide's thumbnail again; `'changed'`
   *  only those whose layout key moved, as after a remote update; `'active'`
   *  none, and reads only the active slide, which a key alone edited. */
  const refreshAt = useCallback(
    (
      requestedIndex?: number,
      notify = false,
      refreshAll: boolean | 'changed' | 'active' = false
    ): EditorModel | null => {
      const handle = handleRef.current;
      if (!handle) return null;
      try {
        caretGoalRef.current = null;
        const previous = modelRef.current;
        let snapshot: DeckSnapshot;
        let keys: Record<string, string> | undefined;
        if (refreshAll === 'active' && previous?.snapshot.slides[previous.slideIndex]) {
          const slides = [...previous.snapshot.slides];
          slides[previous.slideIndex] = handle.slideSnapshot(previous.slideIndex);
          snapshot = { ...previous.snapshot, slides };
        } else if (refreshAll === true || refreshAll === 'changed' || !previous) {
          // Laying thumbnails out: learn the key each is laid out under.
          ({ snapshot, keys } = handle.snapshotWithLayoutKeys());
        } else {
          snapshot = handle.snapshot();
        }
        const index = clampSlideIndex(
          requestedIndex ?? previous?.slideIndex ?? 0,
          snapshot.slides.length
        );
        const thumbnails = new Map<string, SlideDisplayList>();
        const thumbnailKeys = new Map<string, string>();
        for (let slideIndex = 0; slideIndex < snapshot.slides.length; slideIndex += 1) {
          if (slideIndex === index) continue;
          const { id } = snapshot.slides[slideIndex];
          const cached = previous?.thumbnails.get(id);
          const cachedKey = previous?.thumbnailKeys.get(id);
          const unchanged =
            refreshAll === 'changed' && cachedKey !== undefined && keys?.[id] === cachedKey;
          if (cached && (!refreshAll || refreshAll === 'active' || unchanged)) {
            thumbnails.set(id, cached);
            if (cachedKey !== undefined) thumbnailKeys.set(id, cachedKey);
          } else {
            thumbnails.set(id, handle.layoutSlide(slideIndex));
            if (keys?.[id] !== undefined) thumbnailKeys.set(id, keys[id]);
          }
        }
        let caret = null;
        try {
          caret = emptyCaretParagraph(handle, selectionRef.current);
        } catch {
          // A selection whose story went away has no caret paragraph.
        }
        const frame = snapshot.slides.length > 0 ? handle.layoutSlide(index, caret) : null;
        frameCaretRef.current = caretKey(caret);
        if (frame) thumbnails.set(snapshot.slides[index].id, frame);
        const next = { snapshot, slideIndex: index, frame, thumbnails, thumbnailKeys };
        const activeSlide = snapshot.slides[index];
        setSelection((current) =>
          current && activeSlide && findShape(activeSlide.shapes, current.shapeId) ? current : null
        );
        setShapeSelection((current) =>
          current &&
          activeSlide?.id === current.slideId &&
          findShape(activeSlide.shapes, current.shapeId)
            ? current
            : null
        );
        setMultiSelection((current) => {
          if (!current || activeSlide?.id !== current.slideId) return null;
          const shapeIds = current.shapeIds.filter((id) =>
            activeSlide.shapes.some((shape) => shape.id === id)
          );
          return shapeIds.length > 0 ? { ...current, shapeIds } : null;
        });
        const gesture = pointerGestureRef.current;
        if (
          gesture &&
          (!activeSlide ||
            activeSlide.id !== gesture.slideId ||
            (gesture.kind !== 'textBox' &&
              gesture.kind !== 'shapeInsert' &&
              !findShape(activeSlide.shapes, gesture.shapeId)))
        ) {
          pointerGestureRef.current = null;
          recentClickRef.current = null;
          setDragPreview(null);
          setTextBoxPreview(null);
        }
        const resize = resizeRef.current;
        if (resize && !shapeTargetExists(activeSlide, resize)) {
          resizeRef.current = null;
          setResizeDelta(null);
        }
        modelRef.current = next;
        setModel(next);
        setHistoryState({ canUndo: handle.canUndo(), canRedo: handle.canRedo() });
        setProposals(handle.listProposals());
        setError(null);
        if (notify) onChangeRef.current?.(snapshot);
        return next;
      } catch (value) {
        reportError(value);
        return null;
      }
    },
    [reportError]
  );

  const refresh = useCallback(() => {
    refreshAt(undefined, false, true);
  }, [refreshAt]);

  const clearSelection = useCallback(() => {
    caretGoalRef.current = null;
    resizeRef.current = null;
    pointerGestureRef.current = null;
    recentClickRef.current = null;
    setResizeDelta(null);
    setSelection(null);
    setShapeSelection(null);
    setMultiSelection(null);
    setDragPreview(null);
    setTextBoxPreview(null);
  }, []);

  const goToSlide = useCallback(
    (slide: number): boolean => {
      const current = modelRef.current;
      if (
        !current ||
        !Number.isInteger(slide) ||
        slide < 1 ||
        slide > current.snapshot.slides.length
      ) {
        return false;
      }
      clearSelection();
      if (!refreshAt(slide - 1)) return false;
      // A host's move (a citation from the app) leaves the focus where it is.
      if (document.hasFocus()) stageRef.current?.focus();
      return true;
    },
    [clearSelection, refreshAt]
  );

  const selectText = useCallback(
    (target: PptxTextSelectionTarget): boolean => {
      const handle = handleRef.current;
      const current = modelRef.current;
      if (
        !handle ||
        !current ||
        !Number.isInteger(target.slide) ||
        !Number.isInteger(target.start) ||
        !Number.isInteger(target.end) ||
        target.start < 0 ||
        target.end < target.start
      ) {
        return false;
      }
      const slide = current.snapshot.slides[target.slide - 1];
      const shape = slide ? findShape(slide.shapes, target.shapeId) : null;
      if (!shape?.textStories.some((story) => story.id === target.storyId)) return false;
      try {
        const story = handle.story(target.storyId);
        if (target.end > story.length) return false;
        clearSelection();
        if (!refreshAt(target.slide - 1)) return false;
        setSelection({
          shapeId: target.shapeId,
          storyId: target.storyId,
          anchor: target.start,
          focus: target.end,
        });
        stageRef.current?.focus();
        return true;
      } catch {
        return false;
      }
    },
    [clearSelection, refreshAt]
  );

  const navigateProposalTarget = useCallback((slideId: string, shapeId: string | null, proposalId?: string) => {
    const index = modelRef.current?.snapshot.slides.findIndex((slide) => slide.id === slideId) ?? -1;
    if (index < 0) return;
    const refreshed = refreshAt(index);
    const slide = refreshed?.snapshot.slides[refreshed.slideIndex];
    setSelection(null);
    setShapeSelection(shapeId && slide && findShape(slide.shapes, shapeId) ? { slideId, shapeId } : null);
    if (proposalId) canvasReview.select(proposalId);
    canvasReview.setEnabled(true);
  }, [refreshAt, canvasReview.select, canvasReview.setEnabled]);

  const refreshProposals = useCallback(() => {
    try {
      setProposals(handleRef.current?.listProposals() ?? []);
    } catch (value) {
      reportError(value);
    }
  }, [reportError]);

  const acceptProposal = useCallback((id: string, force = false) => {
    if (readOnly) return;
    try {
      handleRef.current?.acceptProposal(id, { force });
      refreshAt(undefined, true, true);
    } catch (value) {
      refreshProposals();
      if (!(value instanceof StaleProposalError)) reportError(value);
    }
  }, [readOnly, refreshAt, refreshProposals, reportError]);

  const rejectProposal = useCallback((id: string) => {
    if (readOnly) return;
    try {
      handleRef.current?.rejectProposal(id);
      refreshProposals();
    } catch (value) {
      reportError(value);
    }
  }, [readOnly, refreshProposals, reportError]);

  useEffect(() => {
    let disposed = false;
    let handle: PresentationHandle | null = null;
    let browserFaces: FontFace[] = [];
    let unsubscribeUpdates = () => {};
    handleRef.current?.dispose();
    handleRef.current = null;
    setCollaborationReplica(null);
    modelRef.current = null;
    setModel(null);
    setSelection(null);
    setShapeSelection(null);
    setDragPreview(null);
    setTextBoxPreview(null);
    setResizeDelta(null);
    setHistoryState({ canUndo: false, canRedo: false });
    setActiveTool('select');
    setPresenting(null);
    setProposals([]);
    setProposalsOpen(false);
    pointerGestureRef.current = null;
    resizeRef.current = null;
    caretGoalRef.current = null;
    recentClickRef.current = null;
    setError(null);
    pendingInputRef.current = new Set();
    onPendingChangeRef.current?.(false);
    inputFailureRef.current = null;
    pendingSaveRef.current = null;
    imageCacheRef.current.clear();
    if (!file) return;
    setLoading(true);
    void Promise.all([initWasm(), installBrowserFonts(stableFonts)]).then(
      async ([, installed]) => {
        browserFaces = installed;
        if (disposed) {
          removeBrowserFonts(browserFaces);
          return;
        }
        try {
          handle = openPresentation(file, {
            clientId: collaborationClientId,
            fonts: stableFonts,
            initialUpdate: collaborationInitialUpdate,
          });
          // The deck's own faces, so the page paints what layout measured.
          const embedded = await installEmbeddedFonts(handle);
          if (disposed) {
            removeBrowserFonts(embedded);
            return;
          }
          browserFaces = [...browserFaces, ...embedded];
          handleRef.current = handle;
          firstPaintPendingRef.current = true;
          unsubscribeUpdates = handle.onUpdate((_update, origin) => {
            if (origin === 'remote') refreshAt(undefined, true, 'changed');
          });
          const requestedSlide = initialSlideRef.current;
          refreshAt(
            typeof requestedSlide === 'number' && Number.isInteger(requestedSlide)
              ? requestedSlide - 1
              : 0
          );
          setLoading(false);
          setCollaborationReplica(handle);
          const opened = handle;
          onReadyRef.current?.({
            clearSelection,
            goToSlide,
            handle: opened,
            refresh,
            refreshProposals,
            flushPendingInput: () => flushPendingInput(opened),
            getPositionAtPoint: (x, y) => handleRef.current === opened ? hostPointRef.current(x, y) : null,
            save: () => {
              if (handleRef.current !== opened) throw new Error('Presentation is no longer open');
              if (inputFailureRef.current) throw inputFailureRef.current;
              if (compositionRef.current || pendingInputRef.current.size || pointerGestureRef.current || resizeRef.current) {
                throw new Error('Await flushPendingInput before saving pending input');
              }
              return opened.save();
            },
            selectText,
            focus: () => stageRef.current?.focus(),
            runCommand: (id, value) =>
              handleRef.current === opened && runCommandRef.current(id, value),
            insertImage: (bytes, name, type, options) =>
              handleRef.current === opened
                ? insertImageRef.current(bytes, name, type, options)
                : Promise.reject(new Error('Presentation is no longer open')),
          });
        } catch (value) {
          setLoading(false);
          reportError(value);
        }
      },
      (value: unknown) => {
        if (disposed) return;
        setLoading(false);
        reportError(value);
      }
    );
    return () => {
      disposed = true;
      pendingInputRef.current = new Set();
      onPendingChangeRef.current?.(false);
      compositionRef.current?.finish();
      compositionRef.current = null;
      if (textInputRef.current) textInputRef.current.value = '';
      unsubscribeUpdates();
      handle?.dispose();
      if (handleRef.current === handle) handleRef.current = null;
      removeBrowserFonts(browserFaces);
    };
  }, [
    collaborationClientId,
    collaborationInitialUpdate,
    clearSelection,
    file,
    goToSlide,
    stableFonts,
    refresh,
    refreshAt,
    reportError,
    selectText,
  ]);

  useEffect(() => {
    if (!collaborationOnReplica || !collaborationReplica) return;
    collaborationOnReplica(collaborationReplica);
    return () => collaborationOnReplica(null);
  }, [collaborationOnReplica, collaborationReplica]);

  // hover goes untracked under a non-select tool, so drop it rather than let a
  // stale target paint the cursor when the tool switches back
  useEffect(() => setHoverTarget(null), [activeTool]);

  useEffect(() => {
    if (!collaborationPresence) {
      setRemotePeers([]);
      return;
    }
    setRemotePeers(collaborationPresence.peers);
    return collaborationPresence.onPresence(setRemotePeers);
  }, [collaborationPresence]);

  useEffect(() => {
    const host = canvasHostRef.current;
    if (!host) return;
    const update = () => setViewport({ width: host.clientWidth, height: host.clientHeight });
    update();
    const observer = new ResizeObserver(update);
    observer.observe(host);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    const root = rootRef.current;
    if (!root) return;
    const update = () => setNarrowEditor(root.clientWidth < NARROW_LAYOUT_WIDTH);
    update();
    const observer = new ResizeObserver(update);
    observer.observe(root);
    return () => observer.disconnect();
  }, []);

  const fitScale = useMemo(() => {
    if (!model?.frame || viewport.width <= 0 || viewport.height <= 0) return 1;
    return Math.min(
      (viewport.width - 40) / model.frame.width,
      (viewport.height - 40) / model.frame.height,
      1
    );
  }, [model?.frame, viewport]);
  const scale = zoom === 'fit' ? fitScale : zoom;

  useEffect(() => {
    const canvas = canvasRef.current;
    const frame = model?.frame;
    if (!canvas || !frame) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const dpr = window.devicePixelRatio || 1;
    sizeCanvasForSlide(canvas, frame, dpr, scale);
    let cancelled = false;
    void paintSlide(ctx, frame, dpr, scale, { resolveImage: resolveDeckImage }).then(
      () => {
        const snapshot = modelRef.current?.snapshot;
        if (cancelled || !firstPaintPendingRef.current || !snapshot) return;
        firstPaintPendingRef.current = false;
        onFirstPaintRef.current?.(snapshot);
      },
      (value: unknown) => {
        if (!cancelled) reportError(value);
      }
    );
    return () => {
      cancelled = true;
    };
  }, [model?.frame, reportError, resolveDeckImage, scale]);

  const selectedShape = useMemo(() => {
    if (!model?.frame || !shapeSelection) return null;
    const slide = model.snapshot.slides[model.slideIndex];
    if (!slide || slide.id !== shapeSelection.slideId) return null;
    return findShape(slide.shapes, shapeSelection.shapeId);
  }, [model, shapeSelection]);
  const selectedShapeStoryId = selectedShape?.textStories[0]?.id ?? null;
  const selectedShapeFormatting = useMemo(
    () => shapeFormattingFromShape(selectedShape),
    [selectedShape]
  );

  const selectedShapeBounds = useMemo<FrameBounds | null>(
    () =>
      model?.frame && selectedShape
        ? frameBoundsForShape(model.snapshot, model.frame, selectedShape)
        : null,
    [model, selectedShape]
  );

  const editedShapeBounds = useMemo<FrameBounds | null>(() => {
    if (!model?.frame || !selection || selectedShapeBounds) return null;
    const slide = model.snapshot.slides[model.slideIndex];
    const shape = slide ? findShape(slide.shapes, selection.shapeId) : null;
    return shape ? frameBoundsForShape(model.snapshot, model.frame, shape) : null;
  }, [model, selectedShapeBounds, selection]);

  // The marked story's lines on the slide on screen; each new mark scrolls
  // its first line into view once, unless it already shows (as the viewer).
  const markLines = useMemo(
    () =>
      textMark && model?.frame
        ? model.frame.primitives.flatMap((primitive) =>
            primitive.kind === 'textBox' &&
            primitive.storyId === textMark.storyId &&
            textMark.holds(
              primitive.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n')
            )
              ? primitive.lines
              : []
          )
        : [],
    [model?.frame, textMark]
  );
  const firstMarkRef = useRef<HTMLSpanElement>(null);
  const scrolledMarkRef = useRef<unknown>(null);
  useLayoutEffect(() => {
    const host = canvasHostRef.current;
    const first = firstMarkRef.current;
    if (!host || !first || scrolledMarkRef.current === textMark) return;
    scrolledMarkRef.current = textMark;
    const box = first.getBoundingClientRect();
    const view = host.getBoundingClientRect();
    const left = box.left - view.left;
    const top = box.top - view.top;
    if (
      left < 0 ||
      top < 0 ||
      left + box.width > host.clientWidth ||
      top + box.height > host.clientHeight
    )
      host.scrollTo(
        host.scrollLeft + left + box.width / 2 - host.clientWidth / 2,
        host.scrollTop + top + box.height / 2 - host.clientHeight / 2
      );
  }, [markLines, scale, textMark]);

  const activeSlide = model?.snapshot.slides[model.slideIndex];
  const currentSlideId = activeSlide?.id;
  const localPresenceShapeId = useMemo(() => {
    if (!activeSlide) return undefined;
    if (shapeSelection?.slideId === activeSlide.id) return shapeSelection.shapeId;
    if (!selection) return undefined;
    return findTopLevelShape(activeSlide, selection.shapeId)?.id;
  }, [activeSlide, selection, shapeSelection]);

  useEffect(() => {
    if (!collaborationPresence) return;
    collaborationPresence.setCursor(
      currentSlideId
        ? {
            slideId: currentSlideId,
            ...(localPresenceShapeId ? { shapeId: localPresenceShapeId } : {}),
          }
        : null
    );
  }, [collaborationPresence, currentSlideId, localPresenceShapeId]);

  useEffect(
    () => () => {
      collaborationPresence?.setCursor(null);
    },
    [collaborationPresence]
  );

  const toolbarPresence = useMemo(() => limitPresence(remotePeers), [remotePeers]);

  const remoteShapePresence = useMemo<BoundedPresence<RemoteShapePresence>>(() => {
    if (!model?.frame || !activeSlide) return { visible: [], overflow: 0 };
    const shapeIndex = indexShapes(activeSlide.shapes);
    const grouped = groupShapePresence(remotePeers, activeSlide.id, shapeIndex);
    const visible: RemoteShapePresence[] = [];
    let overflow = grouped.overflow;
    for (const group of grouped.visible) {
      const shape = shapeIndex.get(group.shapeId);
      if (!shape) continue;
      const bounds = frameBoundsForShape(model.snapshot, model.frame, shape);
      if (bounds) {
        visible.push({
          peer: group.peer,
          peerCount: group.count,
          shapeId: group.shapeId,
          bounds,
        });
      } else {
        overflow += group.count;
      }
    }
    return { visible, overflow };
  }, [activeSlide, model, remotePeers]);

  const remotePeersBySlide = useMemo(() => {
    const slideIds = new Set(model?.snapshot.slides.map((slide) => slide.id));
    return groupPresenceBySlide(remotePeers, slideIds);
  }, [model, remotePeers]);

  useEffect(() => {
    const handle = handleRef.current;
    if (!handle || !selection) return;
    try {
      const story = handle.story(selection.storyId);
      const next = effectiveStyleFromSelection(
        story,
        selection.anchor,
        selection.focus,
        initialStyle
      );
      // Compare every key so a new style field cannot trigger render loops.
      const keys = Object.keys(next) as Array<keyof EffectiveTextStyle>;
      if (keys.some((key) => textStyle[key] !== next[key])) setTextStyle(next);
    } catch (value) {
      reportError(value);
    }
  }, [model, reportError, selection]);

  // An empty list item shows its marker only while the caret is in it, so the
  // frame is laid out again when the caret enters or leaves one.
  useEffect(() => {
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!handle || !current?.frame) return;
    let caret = null;
    try {
      caret = emptyCaretParagraph(handle, selection);
    } catch {
      return;
    }
    const key = caretKey(caret);
    if (key === frameCaretRef.current) return;
    try {
      frameCaretRef.current = key;
      const next = { ...current, frame: handle.layoutSlide(current.slideIndex, caret) };
      modelRef.current = next;
      setModel(next);
    } catch (value) {
      reportError(value);
    }
  }, [reportError, selection]);

  const selectionFormatting = useMemo<SelectionFormatting>(() => {
    if (selection && selection.anchor === selection.focus) {
      return selectionFormattingFromStyle(textStyle);
    }
    const handle = handleRef.current;
    if (!handle) return selectionFormattingFromStyle(textStyle);
    try {
      if (!selection) {
        return selectedShapeStoryId
          ? storyFormattingFromStory(handle.story(selectedShapeStoryId), initialStyle)
          : selectionFormattingFromStyle(textStyle);
      }
      return selectionFormattingFromStory(
        handle.story(selection.storyId),
        selection.anchor,
        selection.focus,
        initialStyle
      );
    } catch {
      return selectionFormattingFromStyle(textStyle);
    }
  }, [model, selectedShapeStoryId, selection, textStyle]);

  const selectionAlignment = useMemo<ParagraphAlignment | undefined>(() => {
    const handle = handleRef.current;
    const storyId = selection?.storyId ?? selectedShapeStoryId;
    if (!handle || !storyId) return undefined;
    try {
      const story = handle.story(storyId);
      const textBox = model?.frame?.primitives.find(
        (primitive): primitive is TextBoxPrimitive =>
          primitive.kind === 'textBox' && primitive.storyId === storyId
      );
      return selection
        ? paragraphAlignmentFromSelection(story, textBox, selection.anchor, selection.focus)
        : paragraphAlignmentFromSelection(story, textBox, 0, story.length);
    } catch {
      return undefined;
    }
  }, [model, selectedShapeStoryId, selection]);

  const paragraphState = useMemo<ParagraphFormatting | undefined>(() => {
    const handle = handleRef.current;
    const storyId = selection?.storyId ?? selectedShapeStoryId;
    if (!handle || !storyId) return undefined;
    try {
      const story = handle.story(storyId);
      const textBox = model?.frame?.primitives.find(
        (primitive): primitive is TextBoxPrimitive =>
          primitive.kind === 'textBox' && primitive.storyId === storyId
      );
      const indices = selection
        ? selectedParagraphs(story, selection.anchor, selection.focus)
        : story.paragraphs.map((_, index) => index);
      return paragraphFormatting(story, textBox, indices);
    } catch {
      return undefined;
    }
  }, [model, selectedShapeStoryId, selection]);

  /** The top-level text shape whose `a:bodyPr@anchor` vertical alignment sets. */
  const anchorTarget = useMemo(() => {
    const slide = model?.snapshot.slides[model.slideIndex];
    const shapeId = selection?.shapeId ?? shapeSelection?.shapeId;
    const shape = slide?.shapes.find((candidate) => candidate.id === shapeId);
    return slide && shape?.kind === 'shape' && shape.textStories.length > 0
      ? { slideId: slide.id, shapeId: shape.id }
      : null;
  }, [model, selection, shapeSelection]);

  const multiShapes = useMemo(() => {
    const slide = model?.snapshot.slides[model.slideIndex];
    if (!slide || !multiSelection || slide.id !== multiSelection.slideId) return [];
    return slide.shapes.filter((shape) => multiSelection.shapeIds.includes(shape.id));
  }, [model, multiSelection]);

  const slideLayouts = useMemo<SlideLayoutOption[]>(() => {
    const unique = new Set<string | null>();
    for (const slide of model?.snapshot.slides ?? []) unique.add(slide.layoutPartPath);
    return [...unique].map((partPath) => ({ partPath }));
  }, [model?.snapshot]);

  const selectSlide = (index: number) => {
    goToSlide(index + 1);
  };

  const createTextBox = (start: SlidePoint, end: SlidePoint) => {
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!handle || !current?.frame || readOnly) return;
    const slide = current.snapshot.slides[current.slideIndex];
    if (!slide) return;
    const dragged = Math.abs(end.x - start.x) >= 6 || Math.abs(end.y - start.y) >= 6;
    const width = dragged ? Math.abs(end.x - start.x) : current.frame.width * 0.36;
    const height = dragged ? Math.abs(end.y - start.y) : current.frame.height * 0.12;
    const x = Math.max(
      0,
      Math.min(
        dragged ? Math.min(start.x, end.x) : start.x,
        current.frame.width - width
      )
    );
    const y = Math.max(
      0,
      Math.min(
        dragged ? Math.min(start.y, end.y) : start.y,
        current.frame.height - height
      )
    );
    try {
      const receipt = handle.addTextBox(slide.id, {
        name: t('objects.defaultTextBoxName'),
        rect: {
          x: Math.round((x * current.snapshot.widthEmu) / current.frame.width),
          y: Math.round((y * current.snapshot.heightEmu) / current.frame.height),
          width: Math.round(
            (Math.max(12, width) * current.snapshot.widthEmu) / current.frame.width
          ),
          height: Math.round(
            (Math.max(12, height) * current.snapshot.heightEmu) / current.frame.height
          ),
        },
        text: '',
        style: typingStyle(textStyle),
      });
      const next = refreshAt(undefined, true);
      setActiveTool('select');
      setShapeSelection(null);
      setDragPreview(null);
      setTextBoxPreview(null);
      pointerGestureRef.current = null;
      recentClickRef.current = null;
      const shape = next?.snapshot.slides[next.slideIndex]?.shapes.find(
        (candidate) => candidate.id === receipt.shapeId
      );
      const story = shape?.textStories[0];
      if (story) {
        setSelection({
          shapeId: shape.id,
          storyId: story.id,
          anchor: 0,
          focus: 0,
          focusLine: 0,
        });
        stageRef.current?.focus();
      }
    } catch (value) {
      reportError(value);
    }
  };

  const createShape = (
    geometry: PptxShapePreset,
    start: SlidePoint,
    end: SlidePoint
  ) => {
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!handle || !current?.frame || readOnly) return;
    const slide = current.snapshot.slides[current.slideIndex];
    const preset = SHAPE_PRESETS.find((candidate) => candidate.geometry === geometry);
    if (!slide || !preset) return;
    const dragged = Math.abs(end.x - start.x) >= 6 || Math.abs(end.y - start.y) >= 6;
    const width = dragged ? Math.abs(end.x - start.x) : current.frame.width * 0.22;
    const height = dragged ? Math.abs(end.y - start.y) : current.frame.height * 0.18;
    const x = Math.max(
      0,
      Math.min(
        dragged ? Math.min(start.x, end.x) : start.x - width / 2,
        current.frame.width - width
      )
    );
    const y = Math.max(
      0,
      Math.min(
        dragged ? Math.min(start.y, end.y) : start.y - height / 2,
        current.frame.height - height
      )
    );
    try {
      const receipt = handle.addShape(slide.id, {
        name: t(preset.labelKey),
        geometry,
        rect: {
          x: Math.round((x * current.snapshot.widthEmu) / current.frame.width),
          y: Math.round((y * current.snapshot.heightEmu) / current.frame.height),
          width: Math.round(
            (Math.max(12, width) * current.snapshot.widthEmu) / current.frame.width
          ),
          height: Math.round(
            (Math.max(12, height) * current.snapshot.heightEmu) / current.frame.height
          ),
        },
        fill: '#d9eaf7',
      });
      const next = refreshAt(undefined, true);
      setActiveTool('select');
      setSelection(null);
      setShapeSelection({ slideId: slide.id, shapeId: receipt.shapeId });
      setDragPreview(null);
      setTextBoxPreview(null);
      pointerGestureRef.current = null;
      recentClickRef.current = null;
      if (next) stageRef.current?.focus();
    } catch (value) {
      reportError(value);
    }
  };

  const insertPicture = async (picked: File, link?: string) => {
    const handle = handleRef.current;
    if (!handle || !imageInsertAllowedRef.current) return;
    let file = picked;
    if (prepareImage) {
      try {
        file = await prepareImage(picked);
      } catch (value) {
        if (handleRef.current === handle && imageInsertAllowedRef.current) {
          reportError(value, true);
        }
        throw value;
      }
    }
    try {
      if (file.size > MAX_INSERT_IMAGE_BYTES) {
        throw new Error(
          `image is ${file.size} bytes, exceeds the ${MAX_INSERT_IMAGE_BYTES}-byte limit`
        );
      }
      const extension = file.name.split('.').pop()?.toLowerCase() ?? '';
      const contentType = file.type === 'image/jpg' ? 'image/jpeg' : file.type || INSERT_IMAGE_TYPES[extension];
      if (!Object.values(INSERT_IMAGE_TYPES).includes(contentType)) {
        throw new Error(`unsupported image type ${file.type || extension}`);
      }
      const dataUrl = await readFileAsDataUrl(file);
      const mediaBase64 = dataUrl.slice(dataUrl.indexOf(',') + 1);
      let previewUrl = `data:${contentType};base64,${mediaBase64}`;
      if (contentType === 'image/tiff') {
        const bytes = Uint8Array.from(atob(mediaBase64), (char) => char.charCodeAt(0));
        previewUrl = await readFileAsDataUrl(presentationImageBlob(bytes));
      }
      const natural = await loadImageSize(previewUrl);
      const current = modelRef.current;
      if (handleRef.current !== handle || !imageInsertAllowedRef.current || !current?.frame) return;
      if (natural.width <= 0 || natural.height <= 0) throw new Error('image dimensions must be positive');
      const slide = current.snapshot.slides[current.slideIndex];
      if (!slide) return;
      const maxWidth = current.frame.width * 0.5;
      const maxHeight = current.frame.height * 0.5;
      const scale = Math.min(maxWidth / natural.width, maxHeight / natural.height, 1);
      const width = Math.max(1, natural.width * scale);
      const height = Math.max(1, natural.height * scale);
      const x = (current.frame.width - width) / 2;
      const y = (current.frame.height - height) / 2;
      const receipt = handle.addPicture(slide.id, {
        name: file.name || t('objects.defaultPictureName'),
        rect: {
          x: Math.round((x * current.snapshot.widthEmu) / current.frame.width),
          y: Math.round((y * current.snapshot.heightEmu) / current.frame.height),
          width: Math.round((width * current.snapshot.widthEmu) / current.frame.width),
          height: Math.round((height * current.snapshot.heightEmu) / current.frame.height),
        },
        contentType,
        mediaBase64,
        link,
      });
      const next = refreshAt(undefined, true);
      setActiveTool('select');
      setSelection(null);
      setShapeSelection({ slideId: slide.id, shapeId: receipt.shapeId });
      setDragPreview(null);
      setTextBoxPreview(null);
      pointerGestureRef.current = null;
      recentClickRef.current = null;
      // A slow prepareImage: focus stays wherever the user went meanwhile.
      if (next && document.hasFocus()) stageRef.current?.focus();
    } catch (value) {
      if (handleRef.current === handle && imageInsertAllowedRef.current) {
        reportError(value);
      }
      throw value;
    }
  };

  /** Inserts a picked image, reported as pending input until it lands. */
  const insertPictureFile = (file: File, link?: string) => {
    const pending = pendingInputRef.current;
    onPendingChangeRef.current?.(true);
    const operation = insertPicture(file, link);
    pending.add(operation);
    void operation.catch(() => {}).finally(() => {
      pending.delete(operation);
      if (pendingInputRef.current === pending && !pending.size) {
        onPendingChangeRef.current?.(false);
      }
    });
    return operation;
  };

  const pointerDown = (event: PointerEvent<HTMLCanvasElement>) => {
    if (!event.isPrimary || event.button !== 0) return;
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!handle || !current?.frame) return;
    const point = slidePoint(
      event.currentTarget.getBoundingClientRect(),
      current.frame,
      event.clientX,
      event.clientY
    );
    if (!point) return;
    if (onLinkedPicture && (event.ctrlKey || event.metaKey)) {
      const linked = linkedPictureAt(current.frame, point, linkedPictureAction);
      if (linked) {
        event.preventDefault();
        onLinkedPicture(
          linkedPictureEvent(linked.picture, current.frame, event.currentTarget.getBoundingClientRect())
        );
        return;
      }
    }
    caretGoalRef.current = null;
    resizeRef.current = null;
    setResizeDelta(null);
    const slide = current.snapshot.slides[current.slideIndex];
    const shapePreset = shapePresetFromTool(activeTool);
    if (!readOnly && (activeTool === 'textBox' || shapePreset) && slide) {
      setSelection(null);
      setShapeSelection(null);
      setDragPreview(null);
      setTextBoxPreview({ start: point, end: point });
      recentClickRef.current = null;
      pointerGestureRef.current = shapePreset
        ? {
            kind: 'shapeInsert',
            pointerId: event.pointerId,
            slideId: slide.id,
            geometry: shapePreset,
            start: point,
            last: point,
          }
        : {
            kind: 'textBox',
            pointerId: event.pointerId,
            slideId: slide.id,
            start: point,
            last: point,
          };
      event.currentTarget.setPointerCapture(event.pointerId);
      stageRef.current?.focus();
      event.preventDefault();
      return;
    }
    try {
      handle.layoutSlide(current.slideIndex);
      const engineHit = handle.hitTest(point.x, point.y);
      // The edge band grabs the box rather than typing in it, so a click there
      // reads as a shape hit and matches the cursor the pointer showed.
      const hit =
        engineHit?.kind === 'text' &&
        pointerTargetAtPoint(current.frame, point, scale) === 'shape'
          ? { kind: 'shape' as const, shapeId: engineHit.shapeId }
          : engineHit;
      const shape = slide && hit ? findTopLevelShape(slide, hit.shapeId) : null;
      const recentClick = recentClickRef.current;
      const repeatedClick = Boolean(
        slide &&
          shape &&
          recentClick?.slideId === slide.id &&
          recentClick.shapeId === shape.id &&
          event.timeStamp - recentClick.timeStamp <= 600 &&
          Math.hypot(
            event.clientX - recentClick.clientX,
            event.clientY - recentClick.clientY
          ) <= 6
      );
      const clickCount =
        repeatedClick && recentClick ? Math.min(recentClick.count + 1, 3) : 1;
      if (
        multiSelection &&
        slide &&
        shape &&
        !readOnly &&
        multiSelection.slideId === slide.id &&
        multiSelection.shapeIds.includes(shape.id)
      ) {
        recentClickRef.current = null;
        pointerGestureRef.current = {
          kind: 'shape',
          pointerId: event.pointerId,
          slideId: slide.id,
          shapeId: shape.id,
          shapeIds: multiSelection.shapeIds,
          startClientX: event.clientX,
          startClientY: event.clientY,
          start: point,
          last: point,
          dragThreshold: 4,
          clickCount: 1,
          dragging: false,
        };
        event.currentTarget.setPointerCapture(event.pointerId);
        stageRef.current?.focus();
        event.preventDefault();
        return;
      }
      setMultiSelection(null);
      const hitLocation =
        hit?.kind === 'text'
          ? textLocationAtPoint(current.frame, hit.shapeId, hit.storyId, point)
          : null;
      recentClickRef.current = null;
      if (
        slide &&
        hit?.kind === 'text' &&
        shape &&
        clickCount >= 2
      ) {
        const story = handle.story(hit.storyId);
        const granularity = clickCount >= 3 ? 'paragraph' : 'word';
        const range = textRangeAt(storyText(story), hit.position, granularity);
        setSelection({
          shapeId: hit.shapeId,
          storyId: hit.storyId,
          anchor: range.start,
          focus: range.end,
          focusLine: hitLocation?.lineIndex,
        });
        setShapeSelection(null);
        setDragPreview(null);
        pointerGestureRef.current = {
          kind: 'text',
          pointerId: event.pointerId,
          slideId: slide.id,
          shapeId: hit.shapeId,
          storyId: hit.storyId,
          anchor: range.start,
          focus: range.end,
          focusLine: hitLocation?.lineIndex,
          granularity,
          clickCount,
          clickShapeId: shape.id,
          startClientX: event.clientX,
          startClientY: event.clientY,
          dragging: false,
        };
        event.currentTarget.setPointerCapture(event.pointerId);
      } else if (
        slide &&
        selection &&
        hit?.kind === 'text' &&
        hit.shapeId === selection.shapeId &&
        hit.storyId === selection.storyId
      ) {
        handle.story(hit.storyId);
        const anchor = event.shiftKey ? selection.anchor : hit.position;
        setSelection({
          shapeId: hit.shapeId,
          storyId: hit.storyId,
          anchor,
          focus: hit.position,
          focusLine: hitLocation?.lineIndex,
        });
        setShapeSelection(null);
        setDragPreview(null);
        pointerGestureRef.current = {
          kind: 'text',
          pointerId: event.pointerId,
          slideId: slide.id,
          shapeId: hit.shapeId,
          storyId: hit.storyId,
          anchor,
          focus: hit.position,
          focusLine: hitLocation?.lineIndex,
          granularity: 'character',
          clickCount,
          clickShapeId: shape?.id ?? hit.shapeId,
          startClientX: event.clientX,
          startClientY: event.clientY,
          dragging: false,
        };
        event.currentTarget.setPointerCapture(event.pointerId);
      } else if (slide && hit) {
        if (shape) {
          setSelection(null);
          setShapeSelection({ slideId: slide.id, shapeId: shape.id });
          setDragPreview(null);
          if (!readOnly && canMoveShape(shape)) {
            pointerGestureRef.current = {
              kind: 'shape',
              pointerId: event.pointerId,
              slideId: slide.id,
              shapeId: shape.id,
              startClientX: event.clientX,
              startClientY: event.clientY,
              start: point,
              last: point,
              dragThreshold: repeatedClick ? 8 : 4,
              clickCount,
              dragging: false,
            };
            event.currentTarget.setPointerCapture(event.pointerId);
          } else {
            // Only a drag gesture counts its click on pointerup; count this one now so a read-only double-click still reaches the text.
            pointerGestureRef.current = null;
            recentClickRef.current = {
              slideId: slide.id,
              shapeId: shape.id,
              clientX: event.clientX,
              clientY: event.clientY,
              timeStamp: event.timeStamp,
              count: clickCount,
            };
          }
        } else {
          setSelection(null);
          setShapeSelection(null);
          recentClickRef.current = null;
          pointerGestureRef.current = null;
        }
      } else {
        setSelection(null);
        setShapeSelection(null);
        setDragPreview(null);
        recentClickRef.current = null;
        pointerGestureRef.current = null;
      }
      stageRef.current?.focus();
      event.preventDefault();
    } catch (value) {
      reportError(value);
    }
  };

  const updatePointerGesture = (event: PointerEvent<HTMLCanvasElement>): boolean => {
    const gesture = pointerGestureRef.current;
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!gesture || gesture.pointerId !== event.pointerId || !handle || !current?.frame) {
      return false;
    }
    const point = slidePoint(
      event.currentTarget.getBoundingClientRect(),
      current.frame,
      event.clientX,
      event.clientY
    );
    if (!point || current.snapshot.slides[current.slideIndex]?.id !== gesture.slideId) return false;
    if (gesture.kind === 'text') {
      if (
        !gesture.dragging &&
        passedDragThreshold(
          gesture.startClientX,
          gesture.startClientY,
          event.clientX,
          event.clientY
        )
      ) {
        gesture.dragging = true;
      }
      const focus = textLocationAtPoint(
        current.frame,
        gesture.shapeId,
        gesture.storyId,
        point
      );
      if (focus) {
        const range =
          gesture.granularity === 'character'
            ? { anchor: gesture.anchor, focus: focus.position }
            : extendTextRange(
                { start: gesture.anchor, end: gesture.focus },
                textRangeAt(
                  storyText(handle.story(gesture.storyId)),
                  focus.position,
                  gesture.granularity
                )
              );
        setSelection({
          shapeId: gesture.shapeId,
          storyId: gesture.storyId,
          ...range,
          focusLine: focus.lineIndex,
        });
      }
    } else if (gesture.kind === 'shape') {
      gesture.last = point;
      if (
        !gesture.dragging &&
        passedDragThreshold(
          gesture.startClientX,
          gesture.startClientY,
          event.clientX,
          event.clientY,
          gesture.dragThreshold
        )
      ) {
        gesture.dragging = true;
      }
      if (gesture.dragging) {
        setDragPreview({
          shapeIds: gesture.shapeIds ?? [gesture.shapeId],
          delta: { x: point.x - gesture.start.x, y: point.y - gesture.start.y },
        });
      }
    } else {
      gesture.last = point;
      setTextBoxPreview({ start: gesture.start, end: point });
    }
    return true;
  };

  const pointerMove = (event: PointerEvent<HTMLCanvasElement>) => {
    if (updatePointerGesture(event)) {
      event.preventDefault();
      return;
    }
    // a non-select tool paints its own cursor, and a live gesture holds the one it started with
    if (pointerGestureRef.current || activeTool !== 'select') return;
    const current = modelRef.current;
    if (!current?.frame) return;
    const point = slidePoint(
      event.currentTarget.getBoundingClientRect(),
      current.frame,
      event.clientX,
      event.clientY
    );
    setHoverTarget(point ? pointerTargetAtPoint(current.frame, point, scale) : null);
    setLinkHover(
      Boolean(
        onLinkedPicture &&
          (event.ctrlKey || event.metaKey) &&
          point &&
          linkedPictureAt(current.frame, point, linkedPictureAction)
      )
    );
  };

  const pointerLeave = () => {
    if (!pointerGestureRef.current) setHoverTarget(null);
    setLinkHover(false);
  };

  /** A right-click on a linked picture selects it and offers the host's item. */
  const contextMenu = (event: MouseEvent<HTMLCanvasElement>) => {
    const current = modelRef.current;
    if (!onLinkedPicture || !current?.frame || activeTool !== 'select') return;
    const canvas = event.currentTarget.getBoundingClientRect();
    const point = slidePoint(canvas, current.frame, event.clientX, event.clientY);
    const linked = point ? linkedPictureAt(current.frame, point, linkedPictureAction) : null;
    if (!linked) return;
    if (event.button === 0 && event.ctrlKey) {
      event.preventDefault();
      return;
    }
    if (linked.label === null) return;
    event.preventDefault();
    const slide = current.snapshot.slides[current.slideIndex];
    const shape =
      slide && linked.picture.shapeId ? findTopLevelShape(slide, linked.picture.shapeId) : null;
    if (slide && shape) {
      setSelection(null);
      setMultiSelection(null);
      setShapeSelection({ slideId: slide.id, shapeId: shape.id });
    }
    setLinkMenu({
      label: linked.label,
      x: event.clientX,
      y: event.clientY,
      picture: linkedPictureEvent(linked.picture, current.frame, canvas),
    });
  };

  const pointerUp = (event: PointerEvent<HTMLCanvasElement>) => {
    updatePointerGesture(event);
    const gesture = pointerGestureRef.current;
    if (!gesture || gesture.pointerId !== event.pointerId) return;
    pointerGestureRef.current = null;
    setDragPreview(null);
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    if (gesture.kind === 'textBox') {
      setTextBoxPreview(null);
      createTextBox(gesture.start, gesture.last);
      event.preventDefault();
      return;
    }
    if (gesture.kind === 'shapeInsert') {
      setTextBoxPreview(null);
      createShape(gesture.geometry, gesture.start, gesture.last);
      event.preventDefault();
      return;
    }
    if (gesture.kind === 'text') {
      recentClickRef.current = gesture.dragging
        ? null
        : {
            slideId: gesture.slideId,
            shapeId: gesture.clickShapeId,
            clientX: event.clientX,
            clientY: event.clientY,
            timeStamp: event.timeStamp,
            count: gesture.clickCount,
          };
      return;
    }
    if (gesture.kind !== 'shape') return;
    if (gesture.shapeIds) {
      // A click selects that object alone; a drag moves them all.
      if (!gesture.dragging) {
        setShapeSelection({ slideId: gesture.slideId, shapeId: gesture.shapeId });
        return;
      }
      moveShapes(gesture.slideId, gesture.shapeIds, {
        x: gesture.last.x - gesture.start.x,
        y: gesture.last.y - gesture.start.y,
      });
      event.preventDefault();
      return;
    }
    if (!gesture.dragging) {
      recentClickRef.current = {
        slideId: gesture.slideId,
        shapeId: gesture.shapeId,
        clientX: event.clientX,
        clientY: event.clientY,
        timeStamp: event.timeStamp,
        count: gesture.clickCount,
      };
      return;
    }
    recentClickRef.current = null;
    const handle = handleRef.current;
    const current = modelRef.current;
    const slide = current?.snapshot.slides[current.slideIndex];
    if (!handle || !current?.frame || slide?.id !== gesture.slideId || readOnly) return;
    const shape = findShape(slide.shapes, gesture.shapeId);
    if (!shape) return;
    try {
      const position = movedShapePosition(current.snapshot, current.frame, shape, {
        x: gesture.last.x - gesture.start.x,
        y: gesture.last.y - gesture.start.y,
      });
      if (position.x !== shape.x || position.y !== shape.y) {
        handle.moveShape(slide.id, shape.id, position.x, position.y);
        refreshAt(undefined, true);
      }
      setShapeSelection({ slideId: slide.id, shapeId: shape.id });
      event.preventDefault();
    } catch (value) {
      reportError(value);
    }
  };

  const cancelPointerGesture = (event: PointerEvent<HTMLCanvasElement>) => {
    if (pointerGestureRef.current?.pointerId !== event.pointerId) return;
    pointerGestureRef.current = null;
    setDragPreview(null);
    setTextBoxPreview(null);
    recentClickRef.current = null;
  };

  const commit = (nextSelection: PptxTextSelection | null) => {
    if (readOnly) return;
    selectionRef.current = nextSelection ? { ...nextSelection, focusLine: undefined } : null;
    editedSelectionRef.current = selectionRef.current;
    setSelection(selectionRef.current);
    setShapeSelection(null);
    recentClickRef.current = null;
    refreshAt(undefined, true, 'active');
  };

  /** Ends the engine's typing run: the next edit is a new undo step. */
  const endTypingRun = (handle: PresentationHandle) => {
    if (handle.undoCaptureMode() === 'auto') handle.addUndoBoundary();
  };

  /** The engine groups typing in one story by time alone, so text typed after
   *  a caret move ends the typing run first and is its own undo step. */
  const endTypingRunIfMoved = (handle: PresentationHandle) => {
    if (selectionRef.current === editedSelectionRef.current) return;
    editedSelectionRef.current = selectionRef.current;
    endTypingRun(handle);
  };

  const insertSlideText = (text: string) => {
    const handle = handleRef.current;
    const current = selectionRef.current;
    if (!handle || !current || readOnly || canvasReview.reviewing || !text) return;
    try {
      endTypingRunIfMoved(handle);
      const start = Math.min(current.anchor, current.focus);
      const end = Math.max(current.anchor, current.focus);
      const receipt = handle.replaceText(current.storyId, start, end, text.replace(/\r\n?/g, '\n'), typingStyle(textStyle));
      commit({ ...current, anchor: receipt.end, focus: receipt.end });
    } catch (value) {
      reportError(value);
    }
  };
  const insertSlideTextRef = useRef(insertSlideText);
  insertSlideTextRef.current = insertSlideText;

  // What a copy takes: the selected text, else the selected shape's whole text.
  const clipboardText = (): ClipboardText | null => {
    const handle = handleRef.current;
    if (!handle || compositionRef.current || canvasReview.reviewing) return null;
    try {
      const copied = selection
        ? storyClipboard(
            handle.story(selection.storyId),
            Math.min(selection.anchor, selection.focus),
            Math.max(selection.anchor, selection.focus)
          )
        : multiShapes.length > 0
          ? joinedClipboard(multiShapes.map(shapeClipboard))
          : selectedShape && shapeClipboard(selectedShape);
      return copied?.text ? copied : null;
    } catch (value) {
      reportError(value);
      return null;
    }
  };
  const clipboardTextRef = useRef(clipboardText);
  clipboardTextRef.current = clipboardText;

  // WebKit enables Copy on a caret-only textarea only when beforecopy is
  // cancelled. React has no prop for it.
  useEffect(() => {
    const stage = stageRef.current;
    if (!stage) return;
    const enableCopy = (event: Event) => {
      if (event.target === textInputRef.current && clipboardTextRef.current()) event.preventDefault();
    };
    stage.addEventListener('beforecopy', enableCopy);
    return () => stage.removeEventListener('beforecopy', enableCopy);
  }, []);

  const keyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (compositionRef.current || event.nativeEvent.isComposing || event.keyCode === 229) return;
    const handle = handleRef.current;
    if (!handle) return;
    const modifier = event.metaKey || event.ctrlKey;
    if (event.key === 'Escape') {
      canvasReview.setEnabled(false);
      setActiveTool('select');
      setTextBoxPreview(null);
      pointerGestureRef.current = null;
      resizeRef.current = null;
      setResizeDelta(null);
      setMultiSelection(null);
      // As Google Slides: Esc leaves the text box with the box selected, so
      // Tab leaves the editor again.
      const slide = modelRef.current?.snapshot.slides[modelRef.current.slideIndex];
      const editedShape = selection && slide ? findTopLevelShape(slide, selection.shapeId) : null;
      if (slide && editedShape) {
        setSelection(null);
        setShapeSelection({ slideId: slide.id, shapeId: editedShape.id });
      }
      event.preventDefault();
      return;
    }
    if (!readOnly && modifier && isLetterKey(event, 'z')) {
      event.preventDefault();
      history(event.shiftKey ? 'redo' : 'undo');
      return;
    }
    if (modifier && isLetterKey(event, 's')) {
      event.preventDefault();
      if (!event.repeat) void save();
      return;
    }
    if (canvasReview.reviewing) return;
    if (modifier && !event.shiftKey && !event.altKey && isLetterKey(event, 'a')) {
      event.preventDefault();
      selectAll();
      return;
    }
    // Delete or Backspace on a selected object (not text being edited) deletes it.
    if ((event.key === 'Delete' || event.key === 'Backspace') && !modifier && !selection) {
      if (!readOnly && (shapeSelection || multiSelection)) {
        event.preventDefault();
        deleteShape();
      }
      return;
    }
    if (!selection && !selectedShapeStoryId) return;
    const shortcut = readOnly ? null : textShortcut(event);
    if (shortcut) {
      event.preventDefault();
      shortcut();
      return;
    }
    if (!readOnly && modifier && isLetterKey(event, 'b')) {
      event.preventDefault();
      applyFormatting({
        bold: selection ? !textStyle.bold : !selectionFormatting.bold,
      });
      return;
    }
    if (!readOnly && modifier && isLetterKey(event, 'i')) {
      event.preventDefault();
      applyFormatting({
        italic: selection ? !textStyle.italic : !selectionFormatting.italic,
      });
      return;
    }
    if (!readOnly && modifier && isLetterKey(event, 'u')) {
      event.preventDefault();
      applyFormatting({
        underline: selection
          ? textStyle.underline === 'none'
            ? 'sng'
            : 'none'
          : selectionFormatting.underline
            ? 'none'
            : 'sng',
      });
      return;
    }
    if (!selection) return;
    const start = Math.min(selection.anchor, selection.focus);
    const end = Math.max(selection.anchor, selection.focus);
    try {
      const moved = caretDestination(event, selection);
      if (moved !== null) {
        event.preventDefault();
        setSelection({
          ...selection,
          anchor: event.shiftKey ? selection.anchor : moved.position,
          focus: moved.position,
          focusLine: moved.lineIndex,
        });
        return;
      }
      if (readOnly) return;
      endTypingRunIfMoved(handle);
      // A table cell leaves Tab to the browser until cells get their own navigation.
      if (event.key === 'Tab' && !modifier && !event.altKey && !isTableCellStory(selection.storyId)) {
        event.preventDefault();
        tabKey(selection, event.shiftKey);
        return;
      }
      // Google Slides: Enter on an empty list item leaves the list (a nested
      // one first steps out a level); Backspace at an item's start removes
      // its marker before it joins anything.
      if (start === end && (event.key === 'Enter' || event.key === 'Backspace')) {
        const item = listItemAt(selection.storyId, start);
        if (
          item &&
          (event.key === 'Enter' ? item.range.start === item.range.end : start === item.range.start)
        ) {
          event.preventDefault();
          if (event.key === 'Enter' && item.level > 0) {
            handle.changeParagraphLevel(
              selection.storyId,
              start,
              start,
              -1,
              indentLevels(item.story, [item.index])
            );
          } else {
            handle.setParagraphList(selection.storyId, start, start, null);
          }
          commit({ ...selection, anchor: start, focus: start });
          return;
        }
      }
      // replaceText, unlike deleteText, joins the paragraphs a range crosses.
      if (event.key === 'Backspace') {
        event.preventDefault();
        if (start !== end) {
          handle.replaceText(selection.storyId, start, end, '');
          commit({ ...selection, anchor: start, focus: start });
          return;
        }
        const previous = previousTextIndex(handle.story(selection.storyId), start);
        if (previous < start) {
          handle.replaceText(selection.storyId, previous, start, '');
          commit({ ...selection, anchor: previous, focus: previous });
        }
        return;
      }
      if (event.key === 'Delete') {
        event.preventDefault();
        if (start !== end) {
          handle.replaceText(selection.storyId, start, end, '');
          commit({ ...selection, anchor: start, focus: start });
          return;
        }
        const next = nextTextIndex(handle.story(selection.storyId), end);
        if (next > end) {
          handle.replaceText(selection.storyId, end, next, '');
          commit({ ...selection, anchor: end, focus: end });
        }
        return;
      }
      if (event.key === 'Enter') {
        event.preventDefault();
        handle.replaceText(selection.storyId, start, end, '\n');
        commit({ ...selection, anchor: start + 1, focus: start + 1 });
        return;
      }
    } catch (value) {
      reportError(value);
    }
  };

  /** Google Slides' text shortcuts beyond bold, italic and underline. */
  const textShortcut = (event: KeyboardEvent<HTMLDivElement>): (() => void) | null => {
    const modifier = event.metaKey || event.ctrlKey;
    const { altKey: alt, code, key, shiftKey: shift } = event;
    if (modifier && shift && !alt && code === 'Digit8') return () => applyList('bullet');
    if (modifier && shift && !alt && code === 'Digit7') return () => applyList('number');
    if (modifier && !shift && !alt && key === ']') return () => indentParagraphs(1);
    if (modifier && !shift && !alt && key === '[') return () => indentParagraphs(-1);
    if (modifier && !shift && !alt && key === '.') return () => toggleScript('super');
    if (modifier && !shift && !alt && key === ',') return () => toggleScript('sub');
    if (modifier && !shift && !alt && key === '\\') return () => clearFormatting();
    if (
      (alt && shift && !modifier && code === 'Digit5') ||
      (modifier && shift && !alt && isLetterKey(event, 'x'))
    ) {
      return () => formatSelection('strikethrough');
    }
    if (modifier && shift && !alt && code === 'Period') return () => stepFontSize(1);
    if (modifier && shift && !alt && code === 'Comma') return () => stepFontSize(-1);
    return null;
  };

  /** The list item `position` is in, with its paragraph's range and level. */
  const listItemAt = (storyId: string, position: number) => {
    const handle = handleRef.current;
    if (!handle) return null;
    const story = handle.story(storyId);
    const ranges = storyTextRanges(story);
    const index = ranges.findIndex((range) => position >= range.start && position <= range.end);
    const textBox = modelRef.current?.frame?.primitives.find(
      (primitive): primitive is TextBoxPrimitive =>
        primitive.kind === 'textBox' && primitive.storyId === storyId
    );
    if (index < 0 || !textBox?.paragraphs[index]?.list) return null;
    return { story, index, range: ranges[index], level: story.paragraphs[index]?.level ?? 0 };
  };

  /** Tab at a list item's start, or over several paragraphs, changes their
   *  level; elsewhere it types a tab. Shift+Tab steps back out. */
  const tabKey = (current: PptxTextSelection, outdent: boolean) => {
    const handle = handleRef.current;
    if (!handle) return;
    const start = Math.min(current.anchor, current.focus);
    const end = Math.max(current.anchor, current.focus);
    const story = handle.story(current.storyId);
    const several = selectedParagraphs(story, start, end).length > 1;
    const item = start === end ? listItemAt(current.storyId, start) : null;
    if (outdent || several || (item && item.range.start === start)) {
      indentParagraphs(outdent ? -1 : 1);
      return;
    }
    insertSlideText('\t');
  };

  const applyFormatting = (patch: TextStylePatch) => {
    if (readOnly) return;
    setTextStyle((current) => ({ ...current, ...patch }));
    const handle = handleRef.current;
    if (!handle) return;
    try {
      if (selection) {
        if (selection.anchor === selection.focus) return;
        handle.formatText(
          selection.storyId,
          Math.min(selection.anchor, selection.focus),
          Math.max(selection.anchor, selection.focus),
          patch
        );
      } else if (selectedShapeStoryId) {
        const story = handle.story(selectedShapeStoryId);
        formatStory(handle, story, patch);
      } else {
        return;
      }
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** Where a caret-movement key lands, or `null` when the key moves nothing.
   *  Vertical steps hold the column they started from; the goal is tied to the
   *  position it produced, so a click or a keystroke in between drops it. */
  const caretDestination = (
    event: KeyboardEvent<HTMLDivElement>,
    selection: PptxTextSelection
  ): { position: number; lineIndex?: number } | null => {
    const handle = handleRef.current;
    if (!handle) return null;
    const story = handle.story(selection.storyId);
    const last = Math.max(0, story.length - 1);
    const clamp = (position: number) => Math.max(0, Math.min(last, position));
    const lines = caretLinesFor(model?.frame, selection);
    const current = { position: selection.focus, lineIndex: selection.focusLine };
    // macOS reads Option as word-wise and Command as line-edge; Control is the
    // Windows word-wise modifier.
    const wordWise = event.altKey || (event.ctrlKey && !event.metaKey);
    const toEdge = event.metaKey;

    if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
      const goalKey = { shapeId: selection.shapeId, ...current };
      const goal =
        caretGoalRef.current && sameCaretGoalKey(caretGoalRef.current, goalKey)
          ? caretGoalRef.current.goalX
          : caretGoalX(lines, current);
      const direction = event.key === 'ArrowUp' ? 'up' : 'down';
      const moved = verticalCaretMove(lines, current, direction, goal);
      const destination = { ...moved, position: clamp(moved.position) };
      caretGoalRef.current =
        goal === undefined
          ? null
          : {
              shapeId: selection.shapeId,
              goalX: goal,
              position: destination.position,
              lineIndex: destination.lineIndex,
            };
      return destination;
    }
    caretGoalRef.current = null;
    if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
      const direction = event.key === 'ArrowLeft' ? -1 : 1;
      if (toEdge) {
        const destination = lineEdge(lines, current, direction < 0 ? 'start' : 'end');
        return { ...destination, position: clamp(destination.position) };
      }
      const position = wordWise
        ? wordBoundary(storyText(story), selection.focus, direction)
        : selection.focus + direction;
      return { position: clamp(position), lineIndex: selection.focusLine };
    }
    if (event.key === 'Home') {
      if (toEdge || event.ctrlKey) return { position: 0, lineIndex: 0 };
      const destination = lineEdge(lines, current, 'start');
      return { ...destination, position: clamp(destination.position) };
    }
    if (event.key === 'End') {
      if (toEdge || event.ctrlKey) {
        return { position: last, lineIndex: Math.max(0, lines.length - 1) };
      }
      const destination = lineEdge(lines, current, 'end');
      return { ...destination, position: clamp(destination.position) };
    }
    return null;
  };

  const applyAlignment = (alignment: ParagraphAlignment) => {
    const handle = handleRef.current;
    const storyId = selection?.storyId ?? selectedShapeStoryId;
    if (!handle || !storyId || readOnly) return;
    try {
      if (selection) {
        handle.setParagraphAlignment(
          storyId,
          Math.min(selection.anchor, selection.focus),
          Math.max(selection.anchor, selection.focus),
          alignment
        );
      } else {
        handle.setParagraphAlignment(storyId, 0, handle.story(storyId).length, alignment);
      }
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** Removes run attributes (all an edit sets by default) from the selected
   *  text or the selected shape's; at a caret only the typing style changes. */
  const clearFormatting = (attributes?: RunAttribute[]) => {
    const handle = handleRef.current;
    if (!handle || readOnly) return;
    try {
      if (selection) {
        if (selection.anchor === selection.focus) {
          if (attributes) {
            setTextStyle((current) => ({
              ...current,
              ...(attributes.includes('strike') ? { strike: null } : {}),
              ...(attributes.includes('highlight') ? { highlight: null } : {}),
              ...(attributes.includes('baseline') ? { baselinePct: null } : {}),
            }));
          }
          return;
        }
        handle.clearTextFormatting(
          selection.storyId,
          Math.min(selection.anchor, selection.focus),
          Math.max(selection.anchor, selection.focus),
          attributes
        );
      } else if (selectedShapeStoryId) {
        const story = handle.story(selectedShapeStoryId);
        handle.clearTextFormatting(story.id, 0, story.length, attributes);
      } else {
        return;
      }
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** The text range paragraph edits apply to: the selection, or a selected shape's whole text. */
  const paragraphRange = (): { storyId: string; start: number; end: number } | null => {
    const handle = handleRef.current;
    if (selection) {
      return {
        storyId: selection.storyId,
        start: Math.min(selection.anchor, selection.focus),
        end: Math.max(selection.anchor, selection.focus),
      };
    }
    if (!handle || !selectedShapeStoryId) return null;
    return { storyId: selectedShapeStoryId, start: 0, end: handle.story(selectedShapeStoryId).length };
  };

  const editParagraphs = (
    edit: (handle: PresentationHandle, range: { storyId: string; start: number; end: number }) => void
  ) => {
    const handle = handleRef.current;
    if (!handle || readOnly) return;
    try {
      const range = paragraphRange();
      if (!range) return;
      edit(handle, range);
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** A style makes the paragraphs that list; without one the kind toggles, as
   *  Google Slides' list buttons. */
  const applyList = (kind: ListKind, preset?: ListPresetId) =>
    editParagraphs((handle, range) => {
      const off = !preset && paragraphState?.list === kind;
      // Items already in a list, inherited ones included, keep their indents.
      const story = handle.story(range.storyId);
      const textBox = modelRef.current?.frame?.primitives.find(
        (primitive): primitive is TextBoxPrimitive =>
          primitive.kind === 'textBox' && primitive.storyId === range.storyId
      );
      const listed = selectedParagraphs(story, range.start, range.end)
        .filter((index) => textBox?.paragraphs[index]?.list)
        .map((index) => story.paragraphs[index].id);
      handle.setParagraphList(
        range.storyId,
        range.start,
        range.end,
        off ? null : presetLevels(preset ?? DEFAULT_LIST_PRESETS[kind]),
        listed
      );
    });

  const indentParagraphs = (delta: 1 | -1) =>
    editParagraphs((handle, range) => {
      const story = handle.story(range.storyId);
      handle.changeParagraphLevel(
        range.storyId,
        range.start,
        range.end,
        delta,
        indentLevels(story, selectedParagraphs(story, range.start, range.end))
      );
    });

  const setLineSpacing = (value: string) => {
    const share = Number(value);
    if (!LINE_SPACINGS.some((spacing) => spacing.value === value)) return;
    editParagraphs((handle, range) =>
      handle.setParagraphSpacing(range.storyId, range.start, range.end, {
        line: { type: 'percent', value: share },
      })
    );
  };

  /** Google Slides' Add/Remove space before or after paragraph. */
  const toggleParagraphSpace = (side: 'before' | 'after') => {
    const present = side === 'before' ? paragraphState?.spaceBefore : paragraphState?.spaceAfter;
    const space = { type: 'points', value: present ? 0 : PARAGRAPH_SPACE_PT } as const;
    editParagraphs((handle, range) =>
      handle.setParagraphSpacing(
        range.storyId,
        range.start,
        range.end,
        side === 'before' ? { before: space } : { after: space }
      )
    );
  };

  const setVerticalAlignment = (anchor: TextAnchorValue) => {
    const handle = handleRef.current;
    if (!handle || !anchorTarget || readOnly) return;
    try {
      handle.setTextAnchor(anchorTarget.slideId, anchorTarget.shapeId, anchor);
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  const toggleScript = (script: 'super' | 'sub') => {
    if (selectionFormatting.script === script) clearFormatting(['baseline']);
    else applyFormatting({ baselinePct: script === 'super' ? SUPERSCRIPT_PCT : SUBSCRIPT_PCT });
  };

  const stepFontSize = (direction: 1 | -1) =>
    applyFormatting({
      fontSizePt: nextFontSize(
        selectionFormatting.fontSize ?? textStyle.fontSizePt,
        DEFAULT_FONT_SIZES,
        direction
      ),
    });

  const formatSelection = (action: FormattingAction) => {
    if (action === 'bold') {
      applyFormatting({ bold: !selectionFormatting.bold });
    } else if (action === 'italic') {
      applyFormatting({ italic: !selectionFormatting.italic });
    } else if (action === 'underline') {
      applyFormatting({ underline: selectionFormatting.underline ? 'none' : 'sng' });
    } else if (action === 'strikethrough') {
      applyFormatting({ strike: selectionFormatting.strike ? 'noStrike' : 'sngStrike' });
    } else if (action === 'clearFormatting') {
      clearFormatting();
    } else if (action.type === 'fontFamily') {
      applyFormatting({ fontFamily: action.value });
    } else if (action.type === 'fontSize') {
      applyFormatting({ fontSizePt: action.value });
    } else if (action.type === 'textColor') {
      applyFormatting({ color: action.value });
    } else if (action.type === 'highlight') {
      if (action.value) applyFormatting({ highlight: action.value });
      else clearFormatting(['highlight']);
    } else if (action.type === 'align') {
      applyAlignment(action.value);
    } else if (action.type === 'verticalAlign') {
      setVerticalAlignment(action.value);
    } else if (action.type === 'list') {
      applyList(action.kind, action.preset);
    } else if (action.type === 'indent') {
      indentParagraphs(action.delta);
    } else if (action.type === 'lineSpacing') {
      setLineSpacing(action.value);
    } else if (action.type === 'spaceBefore') {
      toggleParagraphSpace('before');
    } else if (action.type === 'spaceAfter') {
      toggleParagraphSpace('after');
    }
  };

  const formatShape = (action: ShapeFormattingAction) => {
    const handle = handleRef.current;
    if (!handle || !shapeSelection || !selectedShape || readOnly) return;
    try {
      if (action.type === 'fillColor') {
        handle.setShapeFill(shapeSelection.slideId, shapeSelection.shapeId, action.value);
      } else if (action.type === 'strokeColor') {
        handle.setShapeStroke(
          shapeSelection.slideId,
          shapeSelection.shapeId,
          action.value ? { color: action.value } : {}
        );
      } else if (action.type === 'strokeWidth') {
        handle.setShapeStroke(
          shapeSelection.slideId,
          shapeSelection.shapeId,
          action.value === null ? {} : { widthPt: action.value }
        );
      } else if (action.type === 'adjust') {
        handle.setShapeAdjust(shapeSelection.slideId, shapeSelection.shapeId, {
          ...selectedShape.adjustValues,
          [action.name]: action.value,
        });
      } else if (action.type === 'zOrder') {
        const zOrder = {
          front: handle.bringShapeToFront,
          back: handle.sendShapeToBack,
          forward: handle.bringShapeForward,
          backward: handle.sendShapeBackward,
        }[action.value];
        zOrder(shapeSelection.slideId, shapeSelection.shapeId);
      }
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  const addSlide = (layoutPartPath?: string | null) => {
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!handle || !current || readOnly) return;
    try {
      // A deck with no slides takes its first at the start.
      const index = current.snapshot.slides.length ? current.slideIndex + 1 : 0;
      const layout =
        layoutPartPath === undefined
          ? current.snapshot.slides[current.slideIndex]?.layoutPartPath ?? undefined
          : layoutPartPath ?? undefined;
      handle.insertSlide(index, layout);
      setSelection(null);
      setShapeSelection(null);
      setDragPreview(null);
      setTextBoxPreview(null);
      setActiveTool('select');
      pointerGestureRef.current = null;
      recentClickRef.current = null;
      resizeRef.current = null;
      setResizeDelta(null);
      refreshAt(index, true, true);
    } catch (value) {
      reportError(value);
    }
  };

  const history = (direction: 'undo' | 'redo') => {
    const handle = handleRef.current;
    if (!handle || readOnly) return;
    try {
      if (direction === 'undo') handle.undo();
      else handle.redo();
      setSelection(null);
      setDragPreview(null);
      setTextBoxPreview(null);
      setActiveTool('select');
      pointerGestureRef.current = null;
      recentClickRef.current = null;
      resizeRef.current = null;
      setResizeDelta(null);
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  const save = (): Promise<void> => {
    if (pendingSaveRef.current) return pendingSaveRef.current;
    const handle = handleRef.current;
    if (!handle) return Promise.resolve();
    const pending = Promise.resolve().then(async () => {
      if (onSaveRequest && await onSaveRequest() !== true) return;
      if (handleRef.current !== handle) return;
      await flushPendingInput(handle);
      if (handleRef.current !== handle) return;
      const bytes = handle.save();
      if (onSave) onSave(bytes);
      else downloadBytes(bytes, fileName ?? 'presentation.pptx', PPTX_MIME);
    }).catch((value: unknown) => {
      if (handleRef.current === handle) reportError(value);
    }).finally(() => {
      if (pendingSaveRef.current === pending) pendingSaveRef.current = null;
    });
    pendingSaveRef.current = pending;
    return pending;
  };

  hostPointRef.current = (clientX, clientY) => {
    const handle = handleRef.current;
    const current = modelRef.current;
    const canvas = canvasRef.current;
    if (!handle || !current?.frame || !canvas || canvasReview.reviewing) return null;
    const point = slidePoint(canvas.getBoundingClientRect(), current.frame, clientX, clientY);
    if (!point || point.x < 0 || point.y < 0 ||
        point.x >= current.frame.width || point.y >= current.frame.height) return null;
    handle.layoutSlide(current.slideIndex);
    const hit = handle.hitTest(point.x, point.y);
    const slide = current.snapshot.slides[current.slideIndex];
    return hit && slide ? { ...hit, slide: current.slideIndex + 1, slideId: slide.id } : null;
  };

  const slidePointFromClient = (clientX: number, clientY: number): SlidePoint | null => {
    const canvas = canvasRef.current;
    const frame = model?.frame;
    if (!canvas || !frame) return null;
    return slidePoint(canvas.getBoundingClientRect(), frame, clientX, clientY);
  };

  const resizePointerDown =
    (handle: ResizeHandle) => (event: PointerEvent<HTMLSpanElement>) => {
      if (readOnly || !shapeSelection || !selectedShape || !canResizeShape(selectedShape)) return;
      const point = slidePointFromClient(event.clientX, event.clientY);
      if (!point) return;
      event.preventDefault();
      event.stopPropagation();
      resizeRef.current = {
        pointerId: event.pointerId,
        handle,
        start: point,
        slideId: shapeSelection.slideId,
        shapeId: shapeSelection.shapeId,
        delta: { x: 0, y: 0 },
      };
      setResizeDelta({ x: 0, y: 0 });
      event.currentTarget.setPointerCapture(event.pointerId);
    };

  /** The gesture's geometry lives on the ref, and the state only mirrors it for
   *  the preview: the release commits the pointer's own position, so a move
   *  whose render has not landed yet cannot resize the shape to a stale size. */
  const resizeDeltaFrom = (event: PointerEvent<HTMLSpanElement>): SlidePoint | null => {
    const gesture = resizeRef.current;
    if (!gestureOwnsPointer(gesture, event.pointerId)) return null;
    return resizeCommitDelta(
      gesture.start,
      gesture.delta,
      slidePointFromClient(event.clientX, event.clientY)
    );
  };

  const resizePointerMove = (event: PointerEvent<HTMLSpanElement>) => {
    const gesture = resizeRef.current;
    const delta = resizeDeltaFrom(event);
    if (!gestureOwnsPointer(gesture, event.pointerId) || !delta) return;
    gesture.delta = delta;
    setResizeDelta(delta);
  };

  const endResizeGesture = (event: PointerEvent<HTMLSpanElement>) => {
    const gesture = resizeRef.current;
    if (!gestureOwnsPointer(gesture, event.pointerId)) return null;
    resizeRef.current = null;
    setResizeDelta(null);
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    return gesture;
  };

  /** A cancelled pointer abandons the drag; the shape keeps the size it had. */
  const resizePointerCancel = (event: PointerEvent<HTMLSpanElement>) => {
    endResizeGesture(event);
  };

  const resizePointerUp = (event: PointerEvent<HTMLSpanElement>) => {
    const delta = resizeDeltaFrom(event);
    const gesture = endResizeGesture(event);
    const api = handleRef.current;
    const current = modelRef.current;
    const slide = current?.snapshot.slides[current.slideIndex];
    const shape = slide && gesture ? findShape(slide.shapes, gesture.shapeId) : null;
    if (
      readOnly ||
      !gesture ||
      !delta ||
      !api ||
      !current?.frame ||
      slide?.id !== gesture.slideId ||
      !shape
    ) {
      return;
    }
    if (delta.x === 0 && delta.y === 0) return;
    try {
      const box = resizedShapeBox(
        current.snapshot,
        current.frame,
        shape,
        gesture.handle,
        delta
      );
      if (
        box &&
        (box.x !== shape.x ||
          box.y !== shape.y ||
          box.width !== shape.width ||
          box.height !== shape.height)
      ) {
        api.setShapeRect(gesture.slideId, gesture.shapeId, box);
        refreshAt(undefined, true);
      }
    } catch (value) {
      reportError(value);
    }
  };

  const slideCount = model?.snapshot.slides.length ?? 0;
  const currentSlide = model?.slideIndex ?? 0;
  useEffect(() => setLinkMenu(null), [currentSlide, presenting]);

  const startPresenting = (from = currentSlide) => {
    if (slideCount === 0) return;
    setPresenting(from);
  };

  // Export the current slide through the same canvas painter the editor draws
  // with, so the png matches what is on screen.
  const exportPng = () => {
    const frame = model?.frame;
    const handle = handleRef.current;
    if (!frame || !handle) return;
    // Painting is async, so the deck can be replaced or disposed mid-export.
    // Pin the handle the frame came from, behind its own decode cache, rather
    // than reading whichever deck `handleRef` holds by the time an asset
    // resolves.
    const images = imageCache();
    void slideToPng(frame, {
      scale: window.devicePixelRatio || 1,
      resolveImage: images.resolver((assetId) => displayBytes(handle, assetId), decodeImageError),
    })
      .then(async (blob) => {
        const bytes = new Uint8Array(await blob.arrayBuffer());
        if (handleRef.current !== handle) return;
        downloadBytes(bytes, pngName(fileName, currentSlide), 'image/png');
      })
      .catch((value: unknown) => {
        if (handleRef.current === handle) reportError(value);
      })
      .finally(() => images.clear());
  };

  const textActive =
    !canvasReview.reviewing && (selection !== null || selectedShapeStoryId !== null);
  const shapeActive = !canvasReview.reviewing && selectedShape?.kind === 'shape';
  const objectActive = !canvasReview.reviewing && Boolean(selectedShape);
  const objectsActive = !canvasReview.reviewing && (Boolean(selectedShape) || multiShapes.length > 0);
  const editable = Boolean(model) && !readOnly && !canvasReview.reviewing;

  const changeTool = (tool: PptxEditorTool) => {
    canvasReview.setEnabled(false);
    setActiveTool(tool);
    if (tool !== 'select') {
      setSelection(null);
      setShapeSelection(null);
    }
    setTextBoxPreview(null);
    pointerGestureRef.current = null;
    resizeRef.current = null;
    setResizeDelta(null);
    stageRef.current?.focus();
  };

  /** Deletes the current slide; the next one (or the new last one) becomes current. */
  const deleteSlide = () => {
    const handle = handleRef.current;
    const current = modelRef.current;
    const slide = current?.snapshot.slides[current.slideIndex];
    if (!handle || !current || !slide || readOnly) return;
    try {
      handle.deleteSlide(slide.id);
      clearSelection();
      refreshAt(current.slideIndex, true, true);
    } catch (value) {
      reportError(value);
    }
  };

  const moveSlide = (toIndex: number) => {
    const handle = handleRef.current;
    const current = modelRef.current;
    const slide = current?.snapshot.slides[current.slideIndex];
    if (!handle || !current || !slide || readOnly) return;
    try {
      handle.moveSlide(slide.id, toIndex);
      refreshAt(toIndex, true, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** Runs several edits as one undo step. */
  const asOneStep = (handle: PresentationHandle, edits: () => void) => {
    handle.setUndoCaptureMode('manual');
    try {
      edits();
    } finally {
      handle.setUndoCaptureMode('auto');
    }
  };

  const deleteShape = () => {
    const handle = handleRef.current;
    if (!handle || readOnly) return;
    try {
      if (multiSelection) {
        const { slideId, shapeIds } = multiSelection;
        asOneStep(handle, () => {
          for (const shapeId of shapeIds) handle.removeShape(slideId, shapeId);
        });
      } else if (shapeSelection) {
        handle.removeShape(shapeSelection.slideId, shapeSelection.shapeId);
      } else {
        return;
      }
      clearSelection();
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** Moves the slide's `shapeIds` by `delta` frame pixels each, in one step. */
  const moveShapes = (slideId: string, shapeIds: readonly string[], delta: SlidePoint) => {
    const current = modelRef.current;
    const frame = current?.frame;
    const slide = current?.snapshot.slides[current.slideIndex];
    if (!current || !frame || slide?.id !== slideId) return;
    placeShapes(
      slide.shapes
        .filter((shape) => shapeIds.includes(shape.id) && canMoveShape(shape))
        .map((shape) => ({ shape, ...movedShapePosition(current.snapshot, frame, shape, delta) }))
    );
  };

  /** Puts shapes of the current slide at EMU positions, as one undo step. */
  const placeShapes = (places: ReadonlyArray<{ shape: ShapeSnapshot; x: number; y: number }>) => {
    const handle = handleRef.current;
    const current = modelRef.current;
    const slide = current?.snapshot.slides[current.slideIndex];
    if (!handle || !slide || readOnly) return;
    const moved = places.filter(({ shape, x, y }) => x !== shape.x || y !== shape.y);
    if (moved.length === 0) return;
    try {
      asOneStep(handle, () => {
        for (const { shape, x, y } of moved) handle.moveShape(slide.id, shape.id, x, y);
      });
      refreshAt(undefined, true);
    } catch (value) {
      reportError(value);
    }
  };

  /** Edit › Select all: the text box's whole text while typing, else every
   *  object on the slide. */
  const selectAll = () => {
    const handle = handleRef.current;
    const current = modelRef.current;
    if (!handle || !current) return;
    try {
      if (selection) {
        const story = handle.story(selection.storyId);
        setSelection({ ...selection, anchor: 0, focus: Math.max(0, story.length - 1), focusLine: undefined });
        return;
      }
      const slide = current.snapshot.slides[current.slideIndex];
      const shapes = slide?.shapes.filter((shape) => !shape.hidden) ?? [];
      if (!slide || shapes.length === 0) return;
      if (shapes.length === 1) {
        setShapeSelection({ slideId: slide.id, shapeId: shapes[0].id });
        return;
      }
      setShapeSelection(null);
      setMultiSelection({ slideId: slide.id, shapeIds: shapes.map((shape) => shape.id) });
      stageRef.current?.focus();
    } catch (value) {
      reportError(value);
    }
  };

  /** Arrange › Align, Distribute and Center on page, on the objects' own
   *  rectangles. One object aligns to the slide; several to the box around them. */
  const arrangeShapes = (
    kind: 'align' | 'distribute' | 'centerOnPage',
    value: string
  ): boolean => {
    const current = modelRef.current;
    if (!handleRef.current || !current || readOnly) return false;
    const targets = (multiShapes.length > 0 ? multiShapes : selectedShape ? [selectedShape] : []).filter(
      canMoveShape
    );
    if (targets.length === 0 || (kind === 'distribute' && targets.length < 3)) return false;
    const horizontal = ['left', 'center', 'right', 'horizontal'].includes(value);
    const start = (shape: ShapeSnapshot) => (horizontal ? shape.x : shape.y);
    const size = (shape: ShapeSnapshot) => (horizontal ? shape.width : shape.height);
    const from = Math.min(...targets.map(start));
    const to = Math.max(...targets.map((shape) => start(shape) + size(shape)));
    const page = horizontal ? current.snapshot.widthEmu : current.snapshot.heightEmu;
    let offsets: number[];
    if (kind === 'align') {
      const [low, high] = targets.length === 1 ? [0, page] : [from, to];
      offsets = targets.map((shape) =>
        value === 'left' || value === 'top'
          ? low - start(shape)
          : value === 'right' || value === 'bottom'
            ? high - start(shape) - size(shape)
            : (low + high - size(shape)) / 2 - start(shape)
      );
    } else if (kind === 'centerOnPage') {
      offsets = targets.map(() => (page - (from + to)) / 2);
    } else {
      const sorted = [...targets].sort((a, b) => start(a) - start(b));
      const gap = (to - from - sorted.reduce((sum, shape) => sum + size(shape), 0)) / (sorted.length - 1);
      let cursor = from;
      const at = new Map<ShapeSnapshot, number>();
      for (const shape of sorted) {
        at.set(shape, cursor - start(shape));
        cursor += size(shape) + gap;
      }
      offsets = targets.map((shape) => at.get(shape) ?? 0);
    }
    placeShapes(
      targets.map((shape, index) => {
        const offset = Math.round(offsets[index]);
        return horizontal
          ? { shape, x: shape.x + offset, y: shape.y }
          : { shape, x: shape.x, y: shape.y + offset };
      })
    );
    return true;
  };

  const toggleSpeakerNotes = () => {
    const next = !speakerNotes;
    setSpeakerNotes(next);
    onSpeakerNotesChange?.(next);
  };

  const lastSlide = slideCount - 1;
  const alignCommands = {
    'format.alignLeft': 'l',
    'format.alignCenter': 'ctr',
    'format.alignRight': 'r',
    'format.alignJustify': 'just',
  } as const satisfies Partial<Record<PptxCommandId, ParagraphAlignment>>;
  const anchorCommands = {
    'format.alignTop': 't',
    'format.alignMiddle': 'ctr',
    'format.alignBottom': 'b',
  } as const satisfies Partial<Record<PptxCommandId, TextAnchorValue>>;
  const ARRANGE_VALUES = {
    'arrange.align': ['left', 'center', 'right', 'top', 'middle', 'bottom'],
    'arrange.distribute': ['horizontal', 'vertical'],
    'arrange.centerOnPage': ['horizontal', 'vertical'],
  } as const;
  const arrangeCommands = {
    'arrange.bringToFront': 'front',
    'arrange.bringForward': 'forward',
    'arrange.sendBackward': 'backward',
    'arrange.sendToBack': 'back',
  } as const satisfies Partial<Record<PptxCommandId, ShapeZOrder>>;
  const commandEnabled: Record<PptxCommandId, boolean> = {
    'file.save': Boolean(model),
    'file.exportPng': Boolean(model?.frame),
    'edit.undo': editable && historyState.canUndo,
    'edit.redo': editable && historyState.canRedo,
    // Paused editing keeps it, so content can be copied before Reload.
    'edit.selectAll': Boolean(model?.frame) && !canvasReview.reviewing,
    'edit.delete': editable && objectsActive && selection === null,
    'view.present': slideCount > 0,
    'view.presenterView': slideCount > 0,
    'view.zoom': Boolean(model),
    'view.speakerNotes': Boolean(model),
    'insert.textBox': editable && slideCount > 0,
    'insert.image': editable && slideCount > 0,
    'insert.shape': editable && slideCount > 0,
    'slide.new': editable,
    'slide.newWithLayout': editable && slideLayouts.length > 0,
    'slide.delete': editable && slideCount > 0,
    'slide.moveUp': editable && currentSlide > 0,
    'slide.moveDown': editable && currentSlide < lastSlide,
    'slide.moveToStart': editable && currentSlide > 0,
    'slide.moveToEnd': editable && currentSlide < lastSlide,
    'format.bold': editable && textActive,
    'format.italic': editable && textActive,
    'format.underline': editable && textActive,
    'format.strikethrough': editable && textActive,
    'format.superscript': editable && textActive,
    'format.subscript': editable && textActive,
    'format.increaseFontSize': editable && textActive,
    'format.decreaseFontSize': editable && textActive,
    'format.alignLeft': editable && textActive,
    'format.alignCenter': editable && textActive,
    'format.alignRight': editable && textActive,
    'format.alignJustify': editable && textActive,
    'format.alignTop': editable && textActive && anchorTarget !== null,
    'format.alignMiddle': editable && textActive && anchorTarget !== null,
    'format.alignBottom': editable && textActive && anchorTarget !== null,
    'format.increaseIndent': editable && textActive && paragraphState?.canIndent !== false,
    'format.decreaseIndent': editable && textActive && Boolean(paragraphState?.canOutdent),
    'format.lineSpacing': editable && textActive,
    'format.spaceBefore': editable && textActive,
    'format.spaceAfter': editable && textActive,
    'format.bulletedList': editable && textActive,
    'format.numberedList': editable && textActive,
    'format.clearFormatting': editable && textActive,
    'format.borderWeight': editable && shapeActive,
    'arrange.bringToFront': editable && objectActive,
    'arrange.bringForward': editable && objectActive,
    'arrange.sendBackward': editable && objectActive,
    'arrange.sendToBack': editable && objectActive,
    'arrange.align': editable && objectsActive && selection === null,
    'arrange.distribute': editable && multiShapes.length >= 3,
    'arrange.centerOnPage': editable && objectsActive && selection === null,
  };

  insertImageRef.current = (bytes, name, type, options) =>
    commandEnabled['insert.image']
      ? insertPictureFile(new File([bytes.slice()], name, { type }), options?.link)
      : Promise.reject(new Error('Inserting an image is unavailable'));

  runCommandRef.current = (id, value) => {
    if (!commandEnabled[id]) return false;
    if (id === 'file.save') void save();
    else if (id === 'file.exportPng') exportPng();
    else if (id === 'edit.undo') history('undo');
    else if (id === 'edit.redo') history('redo');
    else if (id === 'edit.selectAll') selectAll();
    else if (id === 'edit.delete') deleteShape();
    else if (id === 'view.present') startPresenting(value === 'start' ? 0 : currentSlide);
    else if (id === 'view.presenterView') {
      startPresenting();
      notesWindow.open();
    }
    else if (id === 'view.speakerNotes') toggleSpeakerNotes();
    else if (id === 'view.zoom') {
      const scale = Number(value);
      if (value === 'fit') setZoom('fit');
      else if (Number.isFinite(scale) && scale >= 0.25 && scale <= 4) setZoom(scale);
      else return false;
    } else if (id === 'insert.textBox') changeTool(activeTool === 'textBox' ? 'select' : 'textBox');
    else if (id === 'insert.image') pictureInputRef.current?.click();
    else if (id === 'insert.shape') {
      if (!SHAPE_PRESETS.some((preset) => preset.geometry === value)) return false;
      changeTool(activeTool === `shape:${value}` ? 'select' : `shape:${value as PptxShapePreset}`);
    } else if (id === 'slide.new') addSlide();
    else if (id === 'slide.newWithLayout') {
      const layout = slideLayouts.find((option) => (option.partPath ?? '') === value);
      if (!layout) return false;
      addSlide(layout.partPath);
    } else if (id === 'slide.delete') deleteSlide();
    else if (id === 'slide.moveUp') moveSlide(currentSlide - 1);
    else if (id === 'slide.moveDown') moveSlide(currentSlide + 1);
    else if (id === 'slide.moveToStart') moveSlide(0);
    else if (id === 'slide.moveToEnd') moveSlide(lastSlide);
    else if (id === 'format.bold' || id === 'format.italic' || id === 'format.underline')
      formatSelection(id === 'format.bold' ? 'bold' : id === 'format.italic' ? 'italic' : 'underline');
    else if (id === 'format.strikethrough') formatSelection('strikethrough');
    else if (id === 'format.superscript') toggleScript('super');
    else if (id === 'format.subscript') toggleScript('sub');
    else if (id === 'format.increaseFontSize') stepFontSize(1);
    else if (id === 'format.decreaseFontSize') stepFontSize(-1);
    else if (id === 'format.clearFormatting') formatSelection('clearFormatting');
    else if (id in alignCommands)
      formatSelection({ type: 'align', value: alignCommands[id as keyof typeof alignCommands] });
    else if (id in anchorCommands)
      setVerticalAlignment(anchorCommands[id as keyof typeof anchorCommands]);
    else if (id === 'format.increaseIndent') indentParagraphs(1);
    else if (id === 'format.decreaseIndent') indentParagraphs(-1);
    else if (id === 'format.lineSpacing') {
      if (!LINE_SPACINGS.some((spacing) => spacing.value === value)) return false;
      setLineSpacing(value as string);
    } else if (id === 'format.spaceBefore') toggleParagraphSpace('before');
    else if (id === 'format.spaceAfter') toggleParagraphSpace('after');
    else if (id === 'format.bulletedList' || id === 'format.numberedList') {
      const kind = id === 'format.bulletedList' ? 'bullet' : 'number';
      const presets = kind === 'bullet' ? BULLET_PRESETS : NUMBER_PRESETS;
      if (value !== undefined && !presets.some((preset) => preset.id === value)) return false;
      applyList(kind, value as ListPresetId | undefined);
    } else if (id in ARRANGE_VALUES) {
      const kind = id.slice('arrange.'.length) as 'align' | 'distribute' | 'centerOnPage';
      const allowed: readonly string[] = ARRANGE_VALUES[id as keyof typeof ARRANGE_VALUES];
      if (!value || !allowed.includes(value)) return false;
      return arrangeShapes(kind, value);
    }
    else if (id === 'format.borderWeight') {
      const width = value === '' ? null : Number(value);
      if (width !== null && !(Number.isFinite(width) && width > 0)) return false;
      formatShape({ type: 'strokeWidth', value: width });
    } else if (id in arrangeCommands)
      formatShape({ type: 'zOrder', value: arrangeCommands[id as keyof typeof arrangeCommands] });
    return true;
  };

  const commandState: PptxCommandState = {
    enabled: commandEnabled,
    checked: PPTX_COMMAND_IDS.filter(
      (id) =>
        (id === 'view.speakerNotes' && speakerNotes) ||
        (id === 'insert.textBox' && activeTool === 'textBox') ||
        (textActive &&
        ((id === 'format.bold' && selectionFormatting.bold) ||
          (id === 'format.italic' && selectionFormatting.italic) ||
          (id === 'format.underline' && selectionFormatting.underline) ||
          (id === 'format.strikethrough' && selectionFormatting.strike) ||
          (id === 'format.superscript' && selectionFormatting.script === 'super') ||
          (id === 'format.subscript' && selectionFormatting.script === 'sub') ||
          (id === 'format.bulletedList' && paragraphState?.list === 'bullet') ||
          (id === 'format.numberedList' && paragraphState?.list === 'number') ||
          (id === 'format.spaceBefore' && paragraphState?.spaceBefore) ||
          (id === 'format.spaceAfter' && paragraphState?.spaceAfter) ||
          (id in anchorCommands &&
            anchorCommands[id as keyof typeof anchorCommands] === paragraphState?.anchor) ||
          (id in alignCommands &&
            alignCommands[id as keyof typeof alignCommands] === selectionAlignment)))
    ),
    activeShape: activeTool.startsWith('shape:') ? activeTool.slice('shape:'.length) : null,
    lineSpacing: textActive ? (paragraphState?.lineSpacing ?? null) : null,
    listStyle: textActive ? (paragraphState?.listPreset ?? null) : null,
    zoom: zoom === 'fit' ? 'fit' : String(zoom),
    borderWeight: shapeActive
      ? selectedShapeFormatting.strokeWidthPt == null
        ? ''
        : String(selectedShapeFormatting.strokeWidthPt)
      : null,
    slideLayouts: slideLayouts.map((layout, index) => ({
      value: layout.partPath ?? '',
      label: layout.label ?? t('toolbar.layoutOption', { number: index + 1 }),
    })),
    slideIndex: currentSlide,
  };
  const commandStateKey = JSON.stringify(commandState);
  useEffect(() => {
    onCommandStateRef.current?.(JSON.parse(commandStateKey) as PptxCommandState);
  }, [commandStateKey]);

  const shapeDragDelta =
    dragPreview && shapeSelection && dragPreview.shapeIds.includes(shapeSelection.shapeId)
      ? dragPreview.delta
      : null;
  const resizingHandle = resizeRef.current?.handle;
  const resizePreview =
    model?.frame && selectedShape && resizeDelta && resizingHandle
      ? resizedShapeBounds(
          model.snapshot,
          model.frame,
          selectedShape,
          resizingHandle,
          resizeDelta
        )
      : null;
  const multiBoxes = model?.frame ? shapeBoxes(model.snapshot, model.frame, multiShapes) : [];
  const selectionBox = selectedShapeBounds
    ? resizeDelta && resizingHandle
      ? resizePreview ?? selectedShapeBounds
      : {
          ...selectedShapeBounds,
          x: selectedShapeBounds.x + (shapeDragDelta?.x ?? 0),
          y: selectedShapeBounds.y + (shapeDragDelta?.y ?? 0),
        }
    : null;

  return (
    <div dir="ltr" ref={rootRef} className={className} style={styles.root}
      onKeyDownCapture={(event) => {
        if (!event.defaultPrevented && (event.metaKey || event.ctrlKey) && isLetterKey(event, 's')) {
          event.preventDefault();
          event.stopPropagation();
          if (!event.repeat) void save();
        }
      }}
    >
      <div
        style={
          ribbon
            ? styles.ribbonShell
            : singleRowToolbar
              ? styles.singleRowShell
              : styles.toolbarShell
        }
      >
        <EditorToolbar
          currentFormatting={{ ...selectionFormatting, align: selectionAlignment }}
          // Vertical alignment is a text box's, so a table cell has none.
          currentParagraph={
            paragraphState && { ...paragraphState, anchor: anchorTarget ? paragraphState.anchor : undefined }
          }
          textSelectionActive={textActive}
          onFormat={formatSelection}
          currentShapeFormatting={selectedShapeFormatting}
          shapeSelectionActive={shapeActive}
          shapeArrangeActive={objectActive}
          onShapeFormat={formatShape}
          onInsertSlide={addSlide}
          onInsertImage={canvasReview.reviewing ? undefined : () => pictureInputRef.current?.click()}
          slideLayouts={slideLayouts}
          currentLayoutPartPath={model?.snapshot.slides[currentSlide]?.layoutPartPath}
          onSave={save}
          onExportPng={exportPng}
          onUndo={() => history('undo')}
          onRedo={() => history('redo')}
          canUndo={historyState.canUndo}
          canRedo={historyState.canRedo}
          zoom={zoom}
          onZoomChange={setZoom}
          activeTool={activeTool}
          onToolChange={changeTool}
          // Read-only keeps the row, disabled, so the slide stays put.
          disabled={readOnly || !model || slideCount === 0}
          singleRow={singleRowToolbar}
          ribbon={ribbon}
          showFontPicker={showFontPicker}
          showFontSizePicker={showFontSizePicker}
          showZoomControl={showZoomControl}
          style={ribbon ? undefined : styles.toolbar}
        >
          <EditorToolbar.Toolbar />
        </EditorToolbar>
        {!readOnly && showProposals && handleRef.current?.isProposalsAvailable() && (
          <button ref={proposalButtonRef} type="button" data-testid="pptx-proposals-button"
            aria-expanded={proposalsOpen} style={styles.presentButton}
            onClick={() => { refreshProposals(); setProposalsOpen((open) => !open); }}>
            {t('proposals.title')} <span data-testid="pptx-proposals-count">{proposals.length}</span>
          </button>
        )}
        {/* A ribbon's host draws who is in the room. */}
        {remotePeers.length > 0 && !ribbon ? (
          <div
            style={styles.presenceStrip}
            role="list"
            aria-label={t('presence.label')}
          >
            {toolbarPresence.visible.map((peer) => {
              const sameSlide = peer.state.cursor?.slideId === currentSlideId;
              return (
                <span
                  key={peer.state.clientId}
                  role="listitem"
                  style={presenceChip(peer.state.user.color, sameSlide)}
                  title={peer.state.user.name}
                  aria-label={peer.state.user.name}
                >
                  {presenceInitials(peer.state.user.name)}
                </span>
              );
            })}
            {toolbarPresence.overflow > 0 ? (
              <span
                role="listitem"
                style={presenceChip('#64748b', true)}
                title={t('presence.moreCollaborators', { count: toolbarPresence.overflow })}
                aria-label={t('presence.moreCollaborators', { count: toolbarPresence.overflow })}
              >
                +{toolbarPresence.overflow}
              </span>
            ) : null}
          </div>
        ) : null}
        <input
          ref={pictureInputRef}
          type="file"
          accept={Object.values(INSERT_IMAGE_TYPES).join(',')}
          disabled={readOnly || canvasReview.reviewing}
          tabIndex={-1}
          aria-hidden="true"
          data-testid="pptx-insert-image-input"
          style={styles.hiddenFileInput}
          onChange={(event) => {
            const file = event.currentTarget.files?.[0];
            event.currentTarget.value = '';
            if (file) void insertPictureFile(file).catch(() => {});
          }}
        />
        {showPresentButton && (
          <button
            type="button"
            onClick={() => startPresenting()}
            disabled={slideCount === 0}
            data-testid="pptx-present"
            style={styles.presentButton}
          >
            <svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">
              <path d="M6 4.5v15l13-7.5Z" />
            </svg>
            {t('toolbar.present')}
          </button>
        )}
      </div>
      <div style={narrowLayout ? styles.narrowWorkspace : styles.workspace}>
        <aside
          style={narrowLayout ? styles.narrowSlideStrip : styles.slideStrip}
          aria-label={t('slides.panelLabel')}
        >
          {model?.snapshot.slides.map((slide, index) => {
            const slidePresence = remotePeersBySlide.get(slide.id);
            const thumbnail = model.thumbnails.get(slide.id);
            return (
              <button
                type="button"
                key={slide.id}
                aria-current={index === currentSlide ? 'page' : undefined}
                style={slideButton(index === currentSlide, narrowLayout)}
                onClick={() => selectSlide(index)}
              >
                <span style={styles.slideNumber}>{index + 1}</span>
                <span
                  style={{
                    ...styles.slidePreview,
                    ...(narrowLayout ? { flex: '0 0 auto', width: NARROW_THUMBNAIL_WIDTH } : undefined),
                    ...(thumbnail
                      ? { aspectRatio: `${thumbnail.width} / ${thumbnail.height}` }
                      : { aspectRatio: '16 / 9', padding: 8 }),
                  }}
                >
                  {thumbnail ? (
                    <SlideThumbnail frame={thumbnail} resolveImage={resolveDeckImage} />
                  ) : (
                    <span style={styles.slideTitle}>
                      {slideTitle(slide.shapes) ||
                        t('slides.fallbackTitle', { number: index + 1 })}
                    </span>
                  )}
                  {slide.id !== currentSlideId &&
                  slidePresence &&
                  (slidePresence.visible.length > 0 || slidePresence.overflow > 0) ? (
                    <span style={styles.thumbnailPresence} aria-hidden="true">
                      {slidePresence.visible.map((peer) => (
                        <span
                          key={peer.state.clientId}
                          style={{
                            ...styles.thumbnailPresenceDot,
                            backgroundColor: peer.state.user.color,
                          }}
                        />
                      ))}
                      {slidePresence.overflow > 0 ? (
                        <span style={styles.thumbnailPresenceOverflow}>
                          +{slidePresence.overflow}
                        </span>
                      ) : null}
                    </span>
                  ) : null}
                </span>
              </button>
            );
          })}
        </aside>
        <div
          ref={stageRef}
          style={styles.stage}
          tabIndex={0}
          role="application"
          aria-label={t('editor.appLabel')}
          onKeyDown={keyDown}
          onFocus={(event) => {
            setStageFocused(true);
            if (event.target === event.currentTarget && (selectionRef.current || shapeSelection || multiSelection)) textInputRef.current?.focus({ preventScroll: true });
          }}
          onBlur={() => setStageFocused(false)}
        >
          {!readOnly && (
            <ProposalCanvasToolbar review={canvasReview} ready={paintedReview === canvasReview.diff} onAccept={acceptProposal} onReject={rejectProposal}
              onDetails={() => setProposalsOpen(true)} />
          )}
          <div ref={canvasHostRef} style={styles.canvasHost}>
            {model?.frame ? (
              <div
                style={{
                  ...styles.canvasFrame,
                  width: model.frame.width * scale,
                  height: model.frame.height * scale,
                }}
              >
                <textarea
                  ref={textInputRef}
                  data-testid="pptx-text-input"
                  aria-label={t('editor.appLabel')}
                  readOnly={readOnly || !selection || canvasReview.reviewing}
                  tabIndex={-1}
                  style={{ position: 'absolute', opacity: 0, width: 1, padding: 0, border: 0, resize: 'none', pointerEvents: 'none', ...inputCaretStyle(model.frame, selection, scale) }}
                  onInput={(event) => {
                    if (compositionRef.current) return;
                    const text = event.currentTarget.value;
                    event.currentTarget.value = '';
                    insertSlideText(text);
                  }}
                  onPaste={(event) => {
                    event.preventDefault();
                    const handle = handleRef.current;
                    if (compositionRef.current || !handle) return;
                    // A paste is its own undo step, apart from the typing around it.
                    endTypingRun(handle);
                    insertSlideText(event.clipboardData.getData('text/plain'));
                    endTypingRun(handle);
                  }}
                  onCopy={(event) => {
                    const copied = clipboardText();
                    if (!copied) return;
                    event.preventDefault();
                    event.clipboardData.setData('text/plain', copied.text);
                    event.clipboardData.setData('text/html', copied.html);
                  }}
                  onCompositionStart={() => {
                    if (!handleRef.current || !selectionRef.current || readOnly || canvasReview.reviewing || compositionRef.current) return;
                    let finish!: () => void;
                    const done = new Promise<void>((resolve) => { finish = resolve; });
                    compositionRef.current = { handle: handleRef.current, selection: selectionRef.current, done, finish, ending: false };
                  }}
                  onCompositionEnd={(event) => {
                    const pending = compositionRef.current;
                    if (!pending || pending.ending) return;
                    pending.ending = true;
                    const input = event.currentTarget;
                    const committed = event.data;
                    queueMicrotask(() => {
                      if (compositionRef.current !== pending) return;
                      const text = input.value || committed;
                      input.value = '';
                      compositionRef.current = null;
                      if (handleRef.current === pending.handle) insertSlideTextRef.current(text);
                      pending.finish();
                    });
                  }}
                />
                <canvas
                  ref={canvasRef}
                  data-testid="pptx-slide-canvas"
                  aria-hidden={canvasReview.reviewing}
                  style={{
                    ...styles.canvas,
                    cursor:
                      activeTool !== 'select'
                        ? 'crosshair'
                        : linkHover
                          ? 'pointer'
                          : hoverTarget === 'text'
                          ? 'text'
                          : hoverTarget === 'shape'
                            ? 'move'
                            : 'default',
                  }}
                  onPointerDown={canvasReview.reviewing ? undefined : pointerDown}
                  onPointerMove={pointerMove}
                  onPointerUp={pointerUp}
                  onPointerLeave={pointerLeave}
                  onContextMenu={canvasReview.reviewing ? undefined : contextMenu}
                  onPointerCancel={cancelPointerGesture}
                  onLostPointerCapture={cancelPointerGesture}
                  aria-label={
                    selectedShape
                      ? t('slides.canvasLabelWithSelection', {
                          current: currentSlide + 1,
                          total: slideCount,
                          name: selectedShape.name,
                        })
                      : t('slides.canvasLabel', {
                          current: currentSlide + 1,
                          total: slideCount,
                        })
                  }
                />
                {!canvasReview.reviewing && <>
                {markLines.map((line, index) => (
                  <span
                    key={index}
                    ref={index === 0 ? firstMarkRef : undefined}
                    data-citation-highlight="true"
                    aria-hidden="true"
                    style={{
                      position: 'absolute',
                      left: line.x * scale,
                      top: line.y * scale,
                      width: line.width * scale,
                      height: line.height * scale,
                      background: textMark?.color,
                      pointerEvents: 'none',
                    }}
                  />
                ))}
                <SelectionOverlay
                  frame={model.frame}
                  selection={selection}
                  scale={scale}
                  focused={stageFocused}
                  insertionColor={textStyle.color}
                />
                {remoteShapePresence.visible.map(
                  ({ peer, peerCount, shapeId, bounds }, index) => (
                    <RemoteShapeOutline
                      key={shapeId}
                      peer={peer}
                      peerCount={peerCount}
                      bounds={bounds}
                      scale={scale}
                      labelOffset={index}
                    />
                  )
                )}
                {remoteShapePresence.overflow > 0 ? (
                  <span style={styles.remoteShapeOverflow} aria-hidden="true">
                    {t('presence.moreSelections', { count: remoteShapePresence.overflow })}
                  </span>
                ) : null}
                {multiBoxes.map(({ shapeId, bounds }) => {
                  const delta = dragPreview?.shapeIds.includes(shapeId) ? dragPreview.delta : null;
                  return (
                    <span
                      key={shapeId}
                      data-testid="pptx-multi-selection"
                      style={{
                        ...styles.shapeSelection,
                        left: (bounds.x + (delta?.x ?? 0)) * scale,
                        top: (bounds.y + (delta?.y ?? 0)) * scale,
                        width: Math.max(1, bounds.width * scale),
                        height: Math.max(1, bounds.height * scale),
                      }}
                      aria-hidden="true"
                    />
                  );
                })}
                {selectionBox ? (
                  <>
                    <span
                      style={{
                        ...styles.shapeSelection,
                        left: selectionBox.x * scale,
                        top: selectionBox.y * scale,
                        width: Math.max(1, selectionBox.width * scale),
                        height: Math.max(1, selectionBox.height * scale),
                      }}
                      aria-hidden="true"
                    />
                    {!readOnly && selectedShape && canResizeShape(selectedShape)
                      ? RESIZE_HANDLES.map((handle) => {
                          const anchor = handleAnchor(selectionBox, handle);
                          return (
                            <span
                              key={handle}
                              data-testid={`pptx-resize-${handle}`}
                              onPointerDown={resizePointerDown(handle)}
                              onPointerMove={resizePointerMove}
                              onPointerUp={resizePointerUp}
                              onPointerCancel={resizePointerCancel}
                              onLostPointerCapture={resizePointerCancel}
                              style={{
                                ...styles.resizeHandle,
                                left: anchor.x * scale - HANDLE_SIZE / 2,
                                top: anchor.y * scale - HANDLE_SIZE / 2,
                                cursor: resizeCursor(handle),
                              }}
                            />
                          );
                        })
                      : null}
                  </>
                ) : null}
                {editedShapeBounds ? (
                  <span
                    style={{
                      ...styles.textEditOutline,
                      left: editedShapeBounds.x * scale,
                      top: editedShapeBounds.y * scale,
                      width: Math.max(1, editedShapeBounds.width * scale),
                      height: Math.max(1, editedShapeBounds.height * scale),
                    }}
                    aria-hidden="true"
                  />
                ) : null}
                {textBoxPreview ? (
                  <span
                    style={{
                      ...styles.textBoxPreview,
                      left: Math.min(textBoxPreview.start.x, textBoxPreview.end.x) * scale,
                      top: Math.min(textBoxPreview.start.y, textBoxPreview.end.y) * scale,
                      width:
                        Math.max(1, Math.abs(textBoxPreview.end.x - textBoxPreview.start.x)) *
                        scale,
                      height:
                        Math.max(1, Math.abs(textBoxPreview.end.y - textBoxPreview.start.y)) *
                        scale,
                    }}
                    aria-hidden="true"
                  />
                ) : null}
                </>}
                {canvasReview.diff && <ProposalCanvasOverlay
                  key={`${canvasReview.diff.proposal.id}:${model.slideIndex}`}
                  diff={canvasReview.diff} current={model.snapshot} frame={model.frame}
                  slideIndex={model.slideIndex} scale={scale} resolveImage={resolveDeckImage}
                  onPainted={setPaintedReview}
                  onTarget={(slideId, shapeId) => {
                    navigateProposalTarget(slideId, shapeId, canvasReview.selected?.id);
                    setProposalsOpen(true);
                  }} />}
              </div>
            ) : (
              <div style={styles.empty}>
                {loading
                  ? t('editor.opening')
                  : file
                    ? t('editor.noSlides')
                    : t('editor.openPrompt')}
              </div>
            )}
          </div>
          {error ? <div style={styles.error}>{error}</div> : null}
          {model ? (
            // As PowerPoint's status-bar Notes button, over the slide area's corner;
            // with the strip under the slide, the left one, over the first thumbnail.
            <span style={narrowLayout ? styles.narrowNotesToggle : styles.notesToggle}>
              <ToolbarButton
                title={t('notes.toggle')}
                active={speakerNotes}
                onClick={toggleSpeakerNotes}
                testId="pptx-notes-toggle"
                style={{ gap: 6, padding: '0 10px' }}
              >
                <ToolbarIcon name="notes" size={16} />
                <span>{t('notes.toggle')}</span>
              </ToolbarButton>
            </span>
          ) : null}
        </div>
        {!readOnly && showProposals && proposalsOpen && model && handleRef.current && (
          <ProposalsPanel handle={handleRef.current} proposals={proposals} snapshot={model.snapshot}
            resolveImage={resolveDeckImage}
            onAccept={acceptProposal} onReject={rejectProposal}
            onNavigate={navigateProposalTarget}
            onClose={() => { setProposalsOpen(false); proposalButtonRef.current?.focus(); }} />
        )}
      </div>
      {activeSlide && canvasReview.diff?.proposal.changes.some((change) => change.slideId === activeSlide.id && !change.shapeId && change.oldText !== change.newText) ? (
        <ProposalNotesDiff diff={canvasReview.diff} slideId={activeSlide.id} />
      ) : activeSlide && speakerNotes ? (
        <NotesPanel
          key={activeSlide.id}
          value={activeSlide.notes ?? ''}
          readOnly={!model || canvasReview.reviewing || readOnly}
          label={t('notes.panelLabel')}
          placeholder={t('notes.placeholder')}
          limitHint={t('notes.tooLong')}
          onCommit={(text) => {
            const handle = handleRef.current;
            if (!handle || readOnly) return;
            try {
              handle.setSlideNotes(activeSlide.id, text);
              refreshAt(undefined, true);
            } catch (value) {
              reportError(value);
            }
          }}
        />
      ) : null}
      {presenting !== null && slideCount > 0 && handleRef.current ? (
        <PresentationOverlay
          handle={handleRef.current}
          slideCount={slideCount}
          startIndex={presenting}
          resolveImage={resolveDeckImage}
          notesWindow={notesWindow}
          notesFor={(index) => model?.snapshot.slides[index]?.notes ?? ''}
          defaultNotesSize={defaultPresenterNotesSize}
          onNotesSizeChange={onPresenterNotesSizeChange}
          onExit={(index) => {
            setPresenting(null);
            goToSlide(index + 1);
          }}
          onError={reportError}
          onLinkedPicture={onLinkedPicture}
          linkedPictureAction={linkedPictureAction}
          fullscreen={presentationFullscreen}
        />
      ) : null}
      {linkMenu && onLinkedPicture ? (
        <LinkedPictureMenu
          menu={linkMenu}
          onChoose={() => onLinkedPicture(linkMenu.picture)}
          onClose={() => setLinkMenu(null)}
        />
      ) : null}
    </div>
  );
}

function RemoteShapeOutline({
  peer,
  peerCount,
  bounds,
  scale,
  labelOffset,
}: {
  peer: PptxPresencePeer;
  peerCount: number;
  bounds: FrameBounds;
  scale: number;
  labelOffset: number;
}) {
  const [labelVisible, setLabelVisible] = useState(
    () => Date.now() - peer.cursorMovedAt < PRESENCE_LABEL_DURATION_MS
  );
  useEffect(() => {
    const remaining = PRESENCE_LABEL_DURATION_MS - (Date.now() - peer.cursorMovedAt);
    if (remaining <= 0) {
      setLabelVisible(false);
      return;
    }
    setLabelVisible(true);
    const timer = setTimeout(() => setLabelVisible(false), remaining);
    return () => clearTimeout(timer);
  }, [peer.cursorMovedAt]);

  return (
    <span
      style={{
        ...styles.remoteShapeSelection,
        left: bounds.x * scale,
        top: bounds.y * scale,
        width: Math.max(1, bounds.width * scale),
        height: Math.max(1, bounds.height * scale),
        borderColor: peer.state.user.color,
      }}
      aria-hidden="true"
    >
      <span
        style={{
          ...styles.remoteShapeWash,
          backgroundColor: peer.state.user.color,
        }}
      />
      {labelVisible ? (
        <span
          style={{
            ...styles.remoteShapeLabel,
            top: -4 - (labelOffset % 3) * 20,
            backgroundColor: peer.state.user.color,
          }}
        >
          {peer.state.user.name}
          {peerCount > 1 ? ` +${peerCount - 1}` : ''}
        </span>
      ) : null}
    </span>
  );
}

/**
 * Speaker notes a person may write on a slide, in Unicode code points: Capy's
 * collaboration server refuses an update that grows a slide's notes past it
 * (Epo 2026-10-22).
 */
const MAX_NOTES_CHARS = 4000;
/** The x/4,000 counter shows from 90% of the cap, as Capy's capped inputs (`CharCount`). */
const NOTES_COUNT_FROM = Math.ceil(MAX_NOTES_CHARS * 0.9);

function codePoints(text: string): number {
  return Array.from(text).length;
}

/**
 * `next`, an edit of `previous`, with the text it inserted cut so the notes
 * hold at most `MAX_NOTES_CHARS` code points (or as many as `previous`, when it
 * held more), and the caret after the kept part; null when it fits.
 */
function fitNotes(previous: string, next: string): { text: string; caret: number } | null {
  // UTF-16 units bound code points.
  if (next.length <= MAX_NOTES_CHARS) return null;
  const over = codePoints(next) - Math.max(MAX_NOTES_CHARS, codePoints(previous));
  if (over <= 0) return null;
  // The inserted text lies between the common prefix and suffix, which never
  // end inside a surrogate pair.
  const shorter = Math.min(previous.length, next.length);
  let start = 0;
  while (start < shorter && previous[start] === next[start]) start += 1;
  if (start > 0 && (next.charCodeAt(start - 1) & 0xfc00) === 0xd800) start -= 1;
  let tail = 0;
  while (tail < shorter - start && previous[previous.length - 1 - tail] === next[next.length - 1 - tail]) tail += 1;
  if (tail > 0 && (next.charCodeAt(next.length - tail) & 0xfc00) === 0xdc00) tail -= 1;
  const inserted = Array.from(next.slice(start, next.length - tail));
  const kept = inserted.slice(0, Math.max(0, inserted.length - over)).join('');
  return { text: next.slice(0, start) + kept + next.slice(next.length - tail), caret: start + kept.length };
}

function NotesPanel({
  value,
  readOnly,
  label,
  placeholder,
  limitHint,
  onCommit,
}: {
  value: string;
  /** Read-only, not disabled, so the notes can still be selected and copied. */
  readOnly: boolean;
  label: string;
  placeholder: string;
  /** Shown while the last input was cut at `MAX_NOTES_CHARS`. */
  limitHint: string;
  onCommit: (text: string) => void;
}) {
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const composingRef = useRef(false);
  // A composition past the cap stays here, uncommitted, until it ends: cutting
  // it while the IME holds it would break the composition.
  const [draft, setDraft] = useState<string | null>(null);
  // The caret after the last cut input (the notes re-render without the cut part).
  const [cut, setCut] = useState<{ caret: number } | null>(null);
  useLayoutEffect(() => {
    if (cut) textareaRef.current?.setSelectionRange(cut.caret, cut.caret);
  }, [cut]);
  const shown = draft ?? value;
  // UTF-16 units bound code points, so most notes are never counted.
  const count = shown.length < NOTES_COUNT_FROM ? 0 : codePoints(shown);
  const commit = (next: string) => {
    const fitted = fitNotes(value, next);
    setCut(fitted && { caret: fitted.caret });
    const text = fitted?.text ?? next;
    if (text !== value) onCommit(text);
  };
  return (
    <div style={styles.notesPanel}>
      <div style={styles.notesHeader}>
        <span style={styles.notesLabel}>{label}</span>
        {cut ? (
          <span role="alert" title={limitHint} data-testid="pptx-notes-limit" style={styles.notesLimit}>
            {limitHint}
          </span>
        ) : null}
        {count >= NOTES_COUNT_FROM ? (
          <span
            data-testid="pptx-notes-count"
            data-full={count >= MAX_NOTES_CHARS || undefined}
            style={count >= MAX_NOTES_CHARS ? styles.notesCountFull : styles.notesCount}
          >
            {count}/{MAX_NOTES_CHARS}
          </span>
        ) : null}
      </div>
      <textarea
        ref={textareaRef}
        aria-label={label}
        style={styles.notesTextarea}
        value={shown}
        readOnly={readOnly}
        placeholder={placeholder}
        data-testid="pptx-notes-textarea"
        onChange={(event) => {
          const next = event.target.value;
          if (composingRef.current && fitNotes(value, next)) {
            setDraft(next);
            return;
          }
          setDraft(null);
          commit(next);
        }}
        onCompositionStart={() => {
          composingRef.current = true;
        }}
        onCompositionEnd={(event) => {
          composingRef.current = false;
          setDraft(null);
          commit(event.currentTarget.value);
        }}
      />
    </div>
  );
}

export function SlideThumbnail({
  frame,
  resolveImage,
}: {
  frame: SlideDisplayList;
  resolveImage: CanvasImageResolver;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  useEffect(() => {
    // Paints off screen and shows only the latest paint: an earlier one that
    // is still awaiting images must not draw over a resized canvas.
    let latest = true;
    const scale = THUMBNAIL_WIDTH / frame.width;
    const dpr = window.devicePixelRatio || 1;
    const painted = document.createElement('canvas');
    sizeCanvasForSlide(painted, frame, dpr, scale);
    const ctx = painted.getContext('2d');
    if (!ctx) return;
    void paintSlide(ctx, frame, dpr, scale, { resolveImage }).then(
      () => {
        const canvas = canvasRef.current;
        if (!latest || !canvas) return;
        sizeCanvasForSlide(canvas, frame, dpr, scale);
        // Fills its frame, which is narrower in the narrow layout or beside the strip's scrollbar.
        canvas.style.width = '100%';
        canvas.style.height = 'auto';
        canvas.getContext('2d')?.drawImage(painted, 0, 0);
      },
      () => undefined
    );
    return () => {
      latest = false;
    };
  }, [frame, resolveImage]);
  return <canvas ref={canvasRef} style={styles.thumbnailCanvas} aria-hidden="true" />;
}

export function SelectionOverlay({
  frame,
  selection,
  scale,
  focused,
  insertionColor,
}: {
  frame: SlideDisplayList;
  selection: PptxTextSelection | null;
  scale: number;
  focused: boolean;
  /** The colour new text takes at the caret, for an empty line. */
  insertionColor?: string;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [pageVisible, setPageVisible] = useState(
    () => typeof document === 'undefined' || document.visibilityState === 'visible'
  );
  const [caretVisible, setCaretVisible] = useState(false);

  useEffect(() => {
    if (typeof document === 'undefined') return;
    const update = () => setPageVisible(document.visibilityState === 'visible');
    document.addEventListener('visibilitychange', update);
    return () => document.removeEventListener('visibilitychange', update);
  }, []);

  useEffect(() => {
    const blinking =
      focused && pageVisible && selection !== null && selection.anchor === selection.focus;
    setCaretVisible(blinking);
    if (!blinking) return;
    const timer = window.setInterval(
      () => setCaretVisible((visible) => !visible),
      CARET_BLINK_MS
    );
    return () => window.clearInterval(timer);
  }, [focused, pageVisible, selection]);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;
    const dpr = window.devicePixelRatio || 1;
    sizeCanvasForSlide(canvas, frame, dpr, scale);
    paintSelection(ctx, frame, selection, dpr, scale, caretVisible, insertionColor);
  }, [caretVisible, frame, insertionColor, scale, selection]);

  return <canvas ref={canvasRef} style={styles.canvasOverlay} aria-hidden="true" />;
}

function clampSlideIndex(index: number, count: number): number {
  if (count === 0) return 0;
  return Math.max(0, Math.min(count - 1, index));
}

function shapePresetFromTool(tool: PptxEditorTool): PptxShapePreset | null {
  if (!tool.startsWith('shape:')) return null;
  const geometry = tool.slice('shape:'.length);
  return SHAPE_PRESETS.some((preset) => preset.geometry === geometry)
    ? (geometry as PptxShapePreset)
    : null;
}

function useStableFontFaces(fonts: ReadonlyArray<PptxFontFace>): ReadonlyArray<PptxFontFace> {
  const stable = useRef(fonts);
  if (!fontFacesEqual(stable.current, fonts)) stable.current = fonts;
  return stable.current;
}

function fontFacesEqual(
  left: ReadonlyArray<PptxFontFace>,
  right: ReadonlyArray<PptxFontFace>
): boolean {
  if (left === right) return true;
  if (left.length !== right.length) return false;
  return left.every((face, index) => fontFaceEqual(face, right[index]));
}

function fontFaceEqual(left: PptxFontFace, right: PptxFontFace): boolean {
  return (
    left.family === right.family &&
    (left.bold ?? false) === (right.bold ?? false) &&
    (left.italic ?? false) === (right.italic ?? false) &&
    bytesEqual(left.bytes, right.bytes)
  );
}

function bytesEqual(left: Uint8Array, right: Uint8Array): boolean {
  if (left === right) return true;
  if (left.byteLength !== right.byteLength) return false;
  return left.every((byte, index) => byte === right[index]);
}

function storyText(story: StorySnapshot): string {
  return story.paragraphs
    .map((paragraph) => paragraph.runs.map((run) => run.text).join(''))
    .join('\n');
}

function formatStory(
  handle: PresentationHandle,
  story: StorySnapshot,
  patch: TextStylePatch
): void {
  handle.formatText(story.id, 0, story.length, patch);
}

function previousTextIndex(story: StorySnapshot, index: number): number {
  const prefix = storyText(story).slice(0, index);
  const characters = Array.from(prefix);
  const character = characters[characters.length - 1];
  return character ? index - character.length : index;
}

function nextTextIndex(story: StorySnapshot, index: number): number {
  const character = Array.from(storyText(story).slice(index))[0];
  return character ? index + character.length : index;
}

function selectionFormattingFromStyle(style: EffectiveTextStyle): SelectionFormatting {
  return {
    bold: style.bold,
    italic: style.italic,
    underline: style.underline !== 'none',
    strike: style.strike === 'sngStrike' || style.strike === 'dblStrike',
    script: !style.baselinePct ? null : style.baselinePct > 0 ? 'super' : 'sub',
    fontSize: style.fontSizePt,
    textColor: style.color,
    highlight: style.highlight,
    fontFamily: style.fontFamily,
  };
}

/** The paragraph the caret is in when that paragraph is empty: the one layout
 *  draws a list marker for while it would otherwise show none. */
function emptyCaretParagraph(
  handle: PresentationHandle,
  selection: PptxTextSelection | null
): { storyId: string; paragraph: number } | null {
  if (!selection || selection.anchor !== selection.focus) return null;
  const ranges = storyTextRanges(handle.story(selection.storyId));
  const paragraph = ranges.findIndex(
    (range) => selection.focus >= range.start && selection.focus <= range.end
  );
  return paragraph >= 0 && ranges[paragraph].start === ranges[paragraph].end
    ? { storyId: selection.storyId, paragraph }
    : null;
}

function shapeBoxes(
  deck: DeckSnapshot,
  frame: SlideDisplayList,
  shapes: readonly ShapeSnapshot[]
): Array<{ shapeId: string; bounds: FrameBounds }> {
  return shapes.flatMap((shape) => {
    const bounds = frameBoundsForShape(deck, frame, shape);
    return bounds ? [{ shapeId: shape.id, bounds }] : [];
  });
}

/** Whether a key event types `letter` (lower case): by the typed key on a
 *  Latin layout (AZERTY's A is the A key), else by the physical key, so a
 *  Russian Ctrl+A ('ф') still selects all. */
export function isLetterKey(event: { key: string; code: string }, letter: string): boolean {
  return /^[a-z]$/i.test(event.key)
    ? event.key.toLowerCase() === letter
    : event.code === `Key${letter.toUpperCase()}`;
}

/** A table cell's story, `story:<shape>:table:<row>:<cell>`. */
function isTableCellStory(storyId: string): boolean {
  return storyId.includes(':table:');
}

function caretKey(caret: { storyId: string; paragraph: number } | null): string | null {
  return caret ? `${caret.storyId}\u0000${caret.paragraph}` : null;
}

async function installBrowserFonts(fonts: ReadonlyArray<PptxFontFace>): Promise<FontFace[]> {
  if (typeof FontFace === 'undefined' || typeof document === 'undefined') return [];
  const installed = await Promise.all(
    fonts.map(async (font) => {
      const source = font.bytes.slice().buffer as ArrayBuffer;
      const face = new FontFace(font.family, source, {
        style: font.italic ? 'italic' : 'normal',
        weight: font.bold ? '700' : '400',
      });
      const loaded = await face.load();
      document.fonts.add(loaded);
      return loaded;
    })
  );
  return installed;
}

function removeBrowserFonts(fonts: FontFace[]): void {
  if (typeof document === 'undefined') return;
  for (const font of fonts) document.fonts.delete(font);
}

function caretLinesFor(
  frame: SlideDisplayList | null | undefined,
  selection: PptxTextSelection
): CaretLine[] {
  const textBox = frame?.primitives.find(
    (primitive): primitive is TextBoxPrimitive =>
      primitive.kind === 'textBox' &&
      primitive.storyId === selection.storyId &&
      primitive.shapeId === selection.shapeId
  );
  return textBox?.lines ?? [];
}

export function paintSelection(
  ctx: CanvasRenderingContext2D,
  frame: SlideDisplayList,
  selection: PptxTextSelection | null,
  dpr: number,
  scale: number,
  caretVisible = true,
  insertionColor?: string
): void {
  if (!selection) return;
  const textBox = frame.primitives.find(
    (primitive): primitive is TextBoxPrimitive =>
      primitive.kind === 'textBox' &&
      primitive.storyId === selection.storyId &&
      primitive.shapeId === selection.shapeId
  );
  if (!textBox) return;
  const start = Math.min(selection.anchor, selection.focus);
  const end = Math.max(selection.anchor, selection.focus);
  ctx.save();
  ctx.setTransform(dpr * scale, 0, 0, dpr * scale, 0, 0);
  if (start !== end) {
    ctx.fillStyle = 'rgba(59, 130, 246, 0.26)';
    for (const line of textBox.lines) {
      const lineStart = Math.max(start, line.start);
      const lineEnd = Math.min(end, line.end);
      if (lineStart >= lineEnd) continue;
      const x1 = caretX(line, lineStart);
      const x2 = caretX(line, lineEnd);
      ctx.fillRect(Math.min(x1, x2), line.y, Math.max(1, Math.abs(x2 - x1)), line.height);
    }
  } else if (caretVisible) {
    const line = textBox.lines[
      caretLineIndex(textBox.lines, {
        position: start,
        lineIndex: selection.focusLine,
      })
    ];
    if (line) {
      const x = caretX(line, start);
      // The caret takes the colour of the text under it (upstream #2202); over
      // a fill it cannot read exactly it gets a 1px contrasting outline.
      const { color, halo } = caretColors(frame, line, start,
        { x, y: line.y, width: 1.5, height: line.height }, insertionColor);
      if (halo) {
        const pad = 1 / scale;
        ctx.fillStyle = halo;
        ctx.fillRect(x - pad, line.y - pad, 1.5 + 2 * pad, line.height + 2 * pad);
      }
      ctx.fillStyle = color;
      ctx.fillRect(x, line.y, 1.5, line.height);
    }
  }
  ctx.restore();
}

function inputCaretStyle(frame: SlideDisplayList, selection: PptxTextSelection | null, scale: number): CSSProperties {
  const box = selection && frame.primitives.find((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox' && primitive.storyId === selection.storyId && primitive.shapeId === selection.shapeId);
  const lines = box ? box.lines : [];
  const line = selection ? lines[caretLineIndex(lines, { position: selection.focus, lineIndex: selection.focusLine })] : null;
  return line && selection
    ? { left: caretX(line, selection.focus) * scale, top: line.y * scale, height: line.height * scale }
    : { left: 0, top: 0, height: 1 };
}

function caretX(line: TextBoxPrimitive['lines'][number], position: number): number {
  const first = line.caretStops[0];
  if (!first) return line.x;
  return line.caretStops.reduce(
    (nearest, stop) =>
      Math.abs(stop.position - position) < Math.abs(nearest.position - position) ? stop : nearest,
    first
  ).x;
}

function slideTitle(shapes: DeckSnapshot['slides'][number]['shapes']): string {
  for (const shape of shapes) {
    for (const story of shape.textStories) {
      const value = storyText(story).trim();
      if (value) return value.slice(0, 40);
    }
  }
  return '';
}

const styles: Record<string, CSSProperties> = {
  root: {
    display: 'flex',
    flexDirection: 'column',
    width: '100%',
    height: '100%',
    minHeight: 480,
    overflow: 'hidden',
    color: 'var(--pptx-text, #172033)',
    background: 'var(--pptx-bg, #f3f5f8)',
    fontFamily: toolbarFont,
  },
  toolbarShell: {
    display: 'flex',
    alignItems: 'center',
    flex: '0 0 auto',
    padding: '4px 0 5px',
    background: 'var(--pptx-surface, #ffffff)',
    borderBottom: '1px solid var(--pptx-divider, #e2e8f0)',
  },
  ribbonShell: {
    position: 'relative',
    flex: '0 0 auto',
    background: 'var(--pptx-surface, #ffffff)',
  },
  singleRowShell: {
    display: 'flex',
    alignItems: 'center',
    flex: '0 0 auto',
    height: 'var(--pptx-toolbar-height, 40px)',
    padding: 'var(--pptx-toolbar-padding, 0 4px 0 8px)',
    background: 'var(--pptx-surface, #ffffff)',
    borderBottom: '1px solid var(--pptx-divider, #e2e8f0)',
    boxSizing: 'border-box',
  },
  toolbar: {
    flex: '1 1 auto',
    minWidth: 0,
    height: '100%',
  },
  presenceStrip: {
    display: 'flex',
    alignItems: 'center',
    gap: 4,
    flex: '0 0 auto',
    maxWidth: '35%',
    padding: '0 10px 0 2px',
    overflowX: 'auto',
  },
  workspace: { display: 'flex', flex: 1, minHeight: 0 },
  narrowWorkspace: { display: 'flex', flexDirection: 'column', flex: 1, minHeight: 0 },
  narrowSlideStrip: {
    display: 'flex',
    flex: '0 0 auto',
    order: 1,
    gap: 8,
    padding: '8px 10px',
    overflowX: 'auto',
    overflowY: 'hidden',
    background: 'var(--pptx-strip-bg, #eef1f5)',
    borderTop: '1px solid var(--pptx-divider, #d8dee9)',
    boxSizing: 'border-box',
  },
  slideStrip: {
    width: 184,
    padding: '14px 10px',
    overflowY: 'auto',
    background: 'var(--pptx-strip-bg, #eef1f5)',
    borderRight: '1px solid var(--pptx-divider, #d8dee9)',
    boxSizing: 'border-box',
  },
  slideNumber: { width: 18, flex: '0 0 auto', paddingTop: 3, fontSize: 11, color: 'var(--pptx-text-muted, #647087)', textAlign: 'right' },
  slidePreview: {
    position: 'relative',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flex: 1,
    minWidth: 0,
    overflow: 'hidden',
    background: '#ffffff',
    boxSizing: 'border-box',
    boxShadow: '0 1px 4px rgba(20, 31, 50, 0.16)',
  },
  slideTitle: { fontSize: 9, lineHeight: 1.25, color: 'var(--pptx-text-muted, #39445a)', textAlign: 'center' },
  thumbnailCanvas: { display: 'block' },
  thumbnailPresence: {
    position: 'absolute',
    top: 4,
    right: 4,
    display: 'flex',
    gap: 3,
    padding: 2,
    borderRadius: 999,
    background: 'rgba(255, 255, 255, 0.88)',
    boxShadow: '0 1px 3px rgba(15, 23, 42, 0.2)',
  },
  thumbnailPresenceDot: {
    width: 7,
    height: 7,
    borderRadius: 999,
    boxShadow: '0 0 0 1px rgba(255, 255, 255, 0.9)',
  },
  thumbnailPresenceOverflow: {
    color: '#475569',
    fontSize: 8,
    fontWeight: 700,
    lineHeight: '8px',
  },
  stage: { position: 'relative', display: 'flex', flexDirection: 'column', flex: 1, minWidth: 0, outline: 'none', overflow: 'hidden' },
  // Auto margins centre the slide, and one larger than the host scrolls from its edges.
  canvasHost: { display: 'flex', flex: 1, minHeight: 0, width: '100%', overflow: 'auto' },
  canvasFrame: { position: 'relative', flex: '0 0 auto', margin: 'auto' },
  canvas: { display: 'block', flex: '0 0 auto', background: '#fff', boxShadow: '0 8px 32px rgba(27, 39, 61, 0.2)', touchAction: 'none' },
  canvasOverlay: { position: 'absolute', inset: 0, display: 'block', pointerEvents: 'none' },
  textEditOutline: {
    position: 'absolute',
    zIndex: 3,
    border: '2px dashed #6b7280',
    boxSizing: 'border-box',
    boxShadow: '0 0 0 1px rgba(255, 255, 255, 0.9)',
    pointerEvents: 'none',
  },
  resizeHandle: {
    position: 'absolute',
    zIndex: 4,
    width: HANDLE_SIZE,
    height: HANDLE_SIZE,
    borderRadius: '50%',
    border: '1px solid #2563eb',
    background: '#ffffff',
    boxShadow: '0 1px 2px rgba(15, 23, 42, 0.35)',
    boxSizing: 'border-box',
    touchAction: 'none',
  },
  shapeSelection: {
    position: 'absolute',
    zIndex: 3,
    border: '2px solid #2563eb',
    boxSizing: 'border-box',
    boxShadow: '0 0 0 1px rgba(255, 255, 255, 0.9)',
    pointerEvents: 'none',
  },
  remoteShapeSelection: {
    position: 'absolute',
    zIndex: 2,
    border: '2px solid',
    borderRadius: 2,
    boxSizing: 'border-box',
    boxShadow: '0 0 0 1px rgba(255, 255, 255, 0.88)',
    pointerEvents: 'none',
  },
  remoteShapeWash: {
    position: 'absolute',
    inset: 0,
    opacity: 0.12,
  },
  remoteShapeLabel: {
    position: 'absolute',
    left: -2,
    maxWidth: 180,
    overflow: 'hidden',
    padding: '3px 6px',
    borderRadius: '4px 4px 4px 0',
    color: '#ffffff',
    fontSize: 11,
    fontWeight: 650,
    lineHeight: '14px',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
    transform: 'translateY(-100%)',
    boxShadow: '0 1px 3px rgba(15, 23, 42, 0.25)',
  },
  remoteShapeOverflow: {
    position: 'absolute',
    top: 8,
    right: 8,
    zIndex: 3,
    padding: '3px 6px',
    borderRadius: 999,
    backgroundColor: '#475569',
    color: '#ffffff',
    fontSize: 10,
    fontWeight: 700,
    pointerEvents: 'none',
  },
  textBoxPreview: {
    position: 'absolute',
    border: '1.5px dashed #1a73e8',
    background: 'rgba(26, 115, 232, 0.08)',
    boxSizing: 'border-box',
    pointerEvents: 'none',
  },
  // Hosts move it left with --pptx-notes-toggle-right when their own chrome covers the corner.
  notesToggle: { position: 'absolute', right: 'var(--pptx-notes-toggle-right, 8px)', bottom: 8, zIndex: 5 },
  narrowNotesToggle: { position: 'absolute', left: 8, bottom: 8, zIndex: 5 },
  notesPanel: {
    flex: '0 0 auto',
    display: 'flex',
    flexDirection: 'column',
    gap: 4,
    padding: '8px 14px 10px',
    background: 'var(--pptx-surface, #ffffff)',
    borderTop: '1px solid var(--pptx-divider, #e2e8f0)',
  },
  // One fixed line: the panel's height sets the slide's fit, so the limit line
  // and the counter never resize the slide; the limit line ends in an ellipsis.
  notesHeader: {
    display: 'flex',
    alignItems: 'center',
    gap: 8,
    height: 16,
    fontSize: 11,
    lineHeight: '16px',
    overflow: 'hidden',
  },
  notesLabel: {
    fontWeight: 650,
    color: 'var(--pptx-text-muted, #647087)',
    textTransform: 'uppercase',
    letterSpacing: '0.02em',
    whiteSpace: 'nowrap',
    flexShrink: 0,
    marginRight: 'auto',
  },
  notesTextarea: {
    width: '100%',
    height: 64,
    resize: 'vertical',
    border: '1px solid var(--pptx-border, #d8dee9)',
    borderRadius: 6,
    padding: '6px 8px',
    font: `13px ${toolbarFont}`,
    color: 'var(--pptx-text, #172033)',
    background: 'var(--pptx-surface, #ffffff)',
    boxSizing: 'border-box',
    outline: 'none',
  },
  // The XLSX editor's refusal line, in the error colour.
  notesLimit: {
    minWidth: 0,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
    color: 'var(--pptx-error-text, #8b1e2d)',
  },
  // Capy's CharCount: muted, in the error colour at or over the cap.
  notesCount: { flexShrink: 0, whiteSpace: 'nowrap', color: 'var(--pptx-text-muted, #647087)' },
  notesCountFull: { flexShrink: 0, whiteSpace: 'nowrap', color: 'var(--pptx-error-text, #8b1e2d)' },
  empty: { margin: 'auto', color: 'var(--pptx-text-muted, #6b7587)', fontSize: 14 },
  error: { position: 'absolute', left: 16, right: 16, bottom: 14, padding: '9px 12px', color: 'var(--pptx-error-text, #8b1e2d)', background: 'var(--pptx-error-bg, #fff0f2)', border: '1px solid var(--pptx-error-border, #efb8c0)', borderRadius: 6, fontSize: 12 },
  hiddenFileInput: {
    position: 'absolute',
    width: 1,
    height: 1,
    padding: 0,
    margin: -1,
    overflow: 'hidden',
    clip: 'rect(0, 0, 0, 0)',
    whiteSpace: 'nowrap',
    border: 0,
  },
  presentButton: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: 6,
    flex: '0 0 auto',
    margin: '0 12px 0 4px',
    padding: '0 14px',
    height: 30,
    border: 0,
    borderRadius: 15,
    background: 'var(--pptx-accent, #1a73e8)',
    color: 'var(--pptx-on-accent, #ffffff)',
    font: `600 13px ${toolbarFont}`,
    cursor: 'pointer',
  },

};

function presenceInitials(name: string): string {
  const parts = name.trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return '?';
  return parts
    .slice(0, 2)
    .map((part) => part[0])
    .join('')
    .toUpperCase();
}

function presenceChip(color: string, sameSlide: boolean): CSSProperties {
  return {
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    width: 28,
    height: 28,
    flex: '0 0 auto',
    border: '2px solid var(--pptx-surface, #ffffff)',
    borderRadius: 999,
    backgroundColor: color,
    boxShadow: '0 0 0 1px rgba(15, 23, 42, 0.14)',
    color: '#ffffff',
    fontSize: 10,
    fontWeight: 700,
    letterSpacing: '-0.02em',
    opacity: sameSlide ? 1 : 0.38,
  };
}

function slideButton(active: boolean, narrow: boolean): CSSProperties {
  return {
    display: 'flex',
    alignItems: 'flex-start',
    gap: 7,
    ...(narrow ? { flex: '0 0 auto' } : { width: '100%', marginBottom: 12 }),
    padding: 4,
    border: active ? '2px solid var(--pptx-accent, #325ee6)' : '2px solid transparent',
    borderRadius: 5,
    background: 'transparent',
    cursor: 'pointer',
  };
}
