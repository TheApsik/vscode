/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../../base/browser/dom.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable, DisposableStore } from '../../../../../../base/common/lifecycle.js';
import { IStorageService, StorageScope, StorageTarget } from '../../../../../../platform/storage/common/storage.js';

/**
 * A span of rendered text that was detected as a repeated segment. Offsets are
 * character offsets into the concatenated rendered text of the markdown part,
 * in document order.
 */
interface IRepetitionSpan {
	readonly start: number;
	readonly end: number;
	/** 1-based depth of the repetition expansion. Drives the highlight hue. */
	readonly layer: number;
}

interface ITextSegment {
	readonly node: Text;
	readonly start: number;
	readonly end: number;
}

/**
 * A repetition highlight frozen during generation, keyed by response id +
 * part identity. Stored session-wide (see {@link frozenRepetitionRanges})
 * so a content part rebuilt after the response completes — a new DOM and a
 * new monitor — can re-apply the exact range instead of re-scanning the
 * stored text.
 */
export interface FrozenRepetitionRange {
	/** Start offset into the rendered text of the part. */
	readonly start: number;
	/** End offset into the rendered text of the part. */
	readonly end: number;
}

/**
 * Frozen repetition ranges by `${responseId}:${partKey}`. Kept in memory
 * for fast re-applies and mirrored to the storage service (see
 * `setFrozenStorage`) so the highlight survives a workbench restart:
 * after a reset, parts are rebuilt as completed and never re-run
 * streaming detection, so the persisted range is the only record of
 * where the repetition was.
 */
const frozenRepetitionRanges = new Map<string, FrozenRepetitionRange>();

/**
 * Persistence backend for {@link frozenRepetitionRanges}, supplied by the
 * content parts (which have access to the storage service). When unset,
 * ranges live only in memory. Stored as one JSON object keyed by the
 * frozen key, so a single write covers every frozen range.
 */
interface IFrozenRangeStorage {
	read(): Record<string, FrozenRepetitionRange>;
	write(ranges: Record<string, FrozenRepetitionRange>): void;
}
let frozenRangeStorage: IFrozenRangeStorage | undefined;

export function setFrozenRangeStorage(storage: IFrozenRangeStorage | undefined): void {
	frozenRangeStorage = storage;
}

function isValidFrozenRange(range: unknown): range is FrozenRepetitionRange {
	return !!range && typeof range === 'object' && typeof (range as FrozenRepetitionRange).start === 'number' && typeof (range as FrozenRepetitionRange).end === 'number' && (range as FrozenRepetitionRange).end > (range as FrozenRepetitionRange).start;
}

/**
 * Always re-reads storage into the in-memory map, so ranges written by a
 * previous workbench instance (or by a part whose write was persisted
 * only after the map was primed by an empty read) are visible. Previously
 * this was guarded by `frozenRepetitionRanges.size > 0`, which skipped
 * the read after the first empty hydration and made every later lookup
 * miss until another write happened.
 */
function loadFrozenRanges(): void {
	if (!frozenRangeStorage) {
		return;
	}
	for (const [key, range] of Object.entries(frozenRangeStorage.read())) {
		if (isValidFrozenRange(range)) {
			frozenRepetitionRanges.set(key, range);
		}
	}
}

function persistFrozenRanges(): void {
	if (!frozenRangeStorage) {
		return;
	}
	const data: Record<string, FrozenRepetitionRange> = Object.create(null);
	for (const [key, range] of frozenRepetitionRanges) {
		data[key] = range;
	}
	frozenRangeStorage.write(data);
}

export function getFrozenRepetitionRange(key: string): FrozenRepetitionRange | undefined {
	loadFrozenRanges();
	return frozenRepetitionRanges.get(key);
}

export function setFrozenRepetitionRange(key: string, range: FrozenRepetitionRange): void {
	loadFrozenRanges();
	frozenRepetitionRanges.set(key, range);
	persistFrozenRanges();
}

export function clearFrozenRepetitionRange(key: string): void {
	loadFrozenRanges();
	frozenRepetitionRanges.delete(key);
	persistFrozenRanges();
}

/** Storage key for the persisted frozen repetition ranges. */
const FROZEN_RANGES_STORAGE_KEY = 'chat/repetitionMonitor.frozenRanges';

/**
 * Installs the storage backend for {@link frozenRepetitionRanges} from the
 * storage service. Idempotent: repeated calls (one per content part) are
 * no-ops. Persistence is application-scoped and machine-targeted so it
 * survives window restarts and is not synced, matching other ephemeral
 * per-machine chat UI state.
 */
export function installFrozenRepetitionStorage(storageService: Pick<IStorageService, 'get' | 'store'>): void {
	if (frozenRangeStorage) {
		return;
	}
	frozenRangeStorage = {
		read: () => {
			try {
				return JSON.parse(storageService.get(FROZEN_RANGES_STORAGE_KEY, StorageScope.APPLICATION, '{}')) as Record<string, FrozenRepetitionRange>;
			} catch {
				return {};
			}
		},
		write: ranges => {
			// Persist immediately (StorageTarget.MACHINE), not only on
			// shutdown: a reset/restart between generation and the next
			// save-state would otherwise lose the only record of the
			// repetition, and a completed part would render plain.
			storageService.store(FROZEN_RANGES_STORAGE_KEY, JSON.stringify(ranges), StorageScope.APPLICATION, StorageTarget.MACHINE);
		},
	};
}

/**
 * Stable key for a frozen repetition range: response requestId + part kind
 * + part identity. The requestId (unlike the response model's `id`, which
 * is a fresh UUID on every restore) survives a workbench restart, so a
 * part rebuilt after a reset looks up the same range that was frozen
 * during generation.
 */
export function frozenRepetitionKey(response: { requestId: string }, kind: 'markdown' | 'thinking', partId: string | number): string {
	return `${response.requestId}:${kind}:${partId}`;
}

/**
 * Monitors the rendered text of a chat markdown/thinking part for repeated
 * generation (the model looping over the same tokens) and outlines the
 * repeated segments in the DOM. The highlight is an SVG frame drawn over
 * the highlighted lines, not a background tint on the text itself.
 *
 * Detection runs on every `reapply()` call, which happens on every streaming
 * update. When a raw text has been set via {@link setRawText}, detection runs
 * on that raw text — the same input the model-level detector uses — so that
 * formatting stripped during rendering (e.g. `**`, ` ``` `, `#`) does not
 * shrink the detected tail below the threshold. The found tail is then mapped
 * onto the rendered DOM for highlighting. When no raw text is set, detection
 * falls back to the rendered text. A minimum repeated length (configurable
 * via `chat.experimental.repetitionMonitor.warningThreshold`) filters out
 * short stuttering.
 *
 * Detection algorithm:
 * Uses the Z-algorithm on the reversed text to find the smallest period of
 * the text's tail. If the tail is periodic, the span from the start of the
 * repeating tail to the end of the text is highlighted. A minimum period and
 * tail length guard filters out short stuttering (e.g. "ababab").
 */
export class ChatRepetitionMonitor extends Disposable {

	private static readonly FRAME_CLASS = 'chat-repeated-frame';
	/** Padding between the text and the frame, in CSS pixels. */
	private static readonly FRAME_PAD_X = 6;
	private static readonly FRAME_PAD_Y = 3;
	/** Fallback minimum repeated length used when no (valid) configured value is provided. */
	private static readonly DEFAULT_MIN_LENGTH = 300;

	private readonly minLength: number;
	private root: HTMLElement;
	/**
	 * The raw (unrendered) text of the content part, used for detection.
	 * When set, `detect()` runs `findRepeatingTail` on this text (same input
	 * as the model detector) and maps the result onto the rendered DOM for
	 * highlighting. When not set, detection falls back to the rendered text.
	 */
	private _rawText: string | undefined;
	/**
	 * Whether the part is still streaming. Detection only runs while this is
	 * true; once the response completes, `reapply()` re-applies only the
	 * highlight frozen at the last streaming detection instead of scanning
	 * the completed text again. A part first created for a completed
	 * response therefore never highlights — detection is a property of the
	 * generation, not of the stored session text.
	 */
	private _streaming = true;
	/** Whether a highlight was detected during streaming and is frozen. */
	private _hasFrozenDetection = false;
	/** Start (rendered-text offset) of the frozen highlight. */
	private _frozenStart = 0;
	/** End (rendered-text offset) of the frozen highlight. */
	private _frozenEnd = 0;
	/** Session key (`responseId:partKey`) under which the frozen range is stored, when known. */
	private _frozenKey: string | undefined;
	/** Current frame overlay, if any. Rebuilt on every `reapply()` and on resize. */
	private _frame: SVGSVGElement | undefined;
	private _framePath: SVGPathElement | undefined;
	/** Spans to outline, kept so the frame can be redrawn on resize. */
	private _frameSpans: IRepetitionSpan[] = [];
	/**
	 * Start offset the currently drawn frame was measured for, plus the
	 * measured first-line geometry. While the span start is unchanged the
	 * top/left of the frame are locked to these values: re-measuring them
	 * on every streaming redraw let the top edge waver by a line whenever
	 * a re-render shifted the first rect transiently.
	 */
	private _frameStart: number | undefined;
	private _frameFirstTop: number | undefined;
	private _frameFirstLeft: number | undefined;
	/** Whether a frame was drawn (used to avoid redundant redraws). */
	private _frameVisible = false;
	private _drawScheduled = false;
	private _drawScheduledDisposable: IDisposable | undefined;
	private _mutationObserver: MutationObserver | undefined;
	private readonly _resizeObserver: dom.DisposableResizeObserver;
	/** Unobserves the previous root when `setRoot` switches containers. */
	private _observedRootDisposable: IDisposable | undefined;

	private readonly _onDidChangeDetection = this._register(new Emitter<number | undefined>());
	/**
	 * Fires when the length of the detected repeated tail changes. The value is
	 * the number of characters in the repeated segment, or `undefined` when no
	 * repetition is currently detected. Only fires when the value changes.
	 */
	readonly onDidChangeDetection: Event<number | undefined> = this._onDidChangeDetection.event;
	private _lastDetectedLength: number | undefined;

	constructor(
		root: HTMLElement,
		minLength?: number,
		options?: { resizeObserverCtor?: typeof ResizeObserver },
	) {
		super();
		this.root = root;
		this.minLength = (minLength && minLength > 0) ? Math.floor(minLength) : ChatRepetitionMonitor.DEFAULT_MIN_LENGTH;
		// Redraw the frame when the root resizes (window resize, sidebar
		// width change) so the outline tracks the re-wrapped lines. The
		// frame is positioned absolutely over the root, so it must not
		// trigger a layout loop itself: it has pointer-events: none and
		// no size of its own beyond the root's box.
		this._resizeObserver = this._register(new dom.DisposableResizeObserver('ChatRepetitionMonitor.frame', () => {
			if (this._frameVisible) {
				this._drawFrame();
			}
		}, dom.getWindow(root), { resizeObserverCtor: options?.resizeObserverCtor }));
		this._observedRootDisposable = this._resizeObserver.observe(root);
	}

	/**
	 * Points the monitor at a different rendered container. The thinking part
	 * reassigns its text container as new reasoning sections stream in; the
	 * previous container's highlights are kept frozen in place.
	 */
	setRoot(root: HTMLElement): void {
		if (root === this.root) {
			return;
		}
		this._removeFrame();
		this._mutationObserver?.disconnect();
		this._mutationObserver = undefined;
		this._observedRootDisposable?.dispose();
		this.root = root;
		// The observer was bound to the previous root in the constructor;
		// without re-observing, resizes of the new root never redraw the
		// frame and a stale frame (if any) stays misaligned.
		this._observedRootDisposable = this._resizeObserver.observe(root);
	}

	/**
	 * Sets the raw (unrendered) text of the content part. Detection runs on
	 * this text — the same input the model-level detector uses — so that
	 * formatting stripped during rendering (e.g. `**`, ` ``` `, `#`) does not
	 * shrink the detected tail below the threshold. The found tail is then
	 * mapped onto the rendered DOM for highlighting.
	 */
	setRawText(rawText: string): void {
		this._rawText = rawText;
	}

	/**
	 * Marks the part as streaming or completed. Detection runs only while
	 * streaming; on completion the last detected highlight is frozen and
	 * re-applied on subsequent re-renders.
	 */
	setStreaming(streaming: boolean): void {
		this._streaming = streaming;
	}

	/**
	 * Sets the session key used to persist the frozen range (`responseId:partKey`).
	 * When a monitor is created for a completed response, the stored range for
	 * this key is re-applied on `reapply()` instead of scanning the text.
	 */
	setFrozenKey(key: string | undefined): void {
		this._frozenKey = key;
	}

	/**
	 * Runs detection and applies the resulting highlights. Detection runs on
	 * the raw text when one has been set (via {@link setRawText}), matching
	 * the model-level detector; otherwise it falls back to the rendered text.
	 * The highlight range is derived from the rendered text so it lands on
	 * the correct DOM positions.
	 */
	private detect(): IRepetitionSpan[] {
		const { text: renderedText } = this.collectTextAndSegments();
		if (!this._streaming) {
			// Completed: re-apply the range frozen during generation — this
			// monitor's own, or the one stored session-wide for this
			// response+part. If no frozen range exists (e.g. the workbench
			// was reset before the first streaming detection persisted, or
			// the range was never written), fall back to scanning the
			// completed text once: the repetition is a property of the text
			// itself, and a stored periodic suffix is the same evidence the
			// streaming scan used. This keeps the highlight after a reset
			// instead of depending entirely on the persisted range.
			const stored = this._frozenKey ? getFrozenRepetitionRange(this._frozenKey) : undefined;
			const range = this._hasFrozenDetection
				? { start: this._frozenStart, end: this._frozenEnd }
				: stored;
			if (range && range.start < renderedText.length && range.end > range.start) {
				return this._applyFrozenRange(range.start, renderedText);
			}
			return this._detectCompletedText(renderedText);
		}
		const sourceText = this._rawText && this._rawText.length > 0 ? this._rawText : renderedText;
		const sourceTail = findRepeatingTail(sourceText);
		if (!sourceTail || sourceTail.period < MIN_PERIOD_LENGTH || sourceText.length - sourceTail.start < this.minLength || sourceTail.count < MIN_REPETITION_COUNT) {
			// Only drop a frozen range once the streaming text has actually
			// grown past it (i.e. this is a real non-repeating update, not
			// an early render before the repetition starts). Clearing on
			// every no-match render would erase the only record of a
			// repetition detected earlier in the same stream.
			if (this._hasFrozenDetection && renderedText.length > this._frozenEnd) {
				this._hasFrozenDetection = false;
				if (this._frozenKey) {
					clearFrozenRepetitionRange(this._frozenKey);
				}
			}
			this.applyHighlights([]);
			this.reportDetectedLength([]);
			return [];
		}
		// Map the detected tail onto the rendered text. Prefer the rendered
		// text's own repeating tail (accurate DOM range); fall back to a
		// proportional mapping when the rendered text is not periodic.
		// The same guards as for the source tail apply: a rendered tail
		// from a single repeat (count < MIN_REPETITION_COUNT) must not
		// highlight everything from its first occurrence.
		let start = Math.floor(renderedText.length * (sourceTail.start / sourceText.length));
		const renderedTail = findRepeatingTail(renderedText);
		if (renderedTail && renderedTail.period >= MIN_PERIOD_LENGTH && renderedTail.count >= MIN_REPETITION_COUNT) {
			start = renderedTail.start;
		}
		if (start < 0) {
			start = 0;
		}
		if (start >= renderedText.length) {
			start = renderedText.length;
		}
		const spans: IRepetitionSpan[] = start < renderedText.length ? [{ start, end: renderedText.length, layer: 1 }] : [];
		if (spans.length > 0) {
			this._hasFrozenDetection = true;
			this._frozenStart = start;
			this._frozenEnd = renderedText.length;
			if (this._frozenKey) {
				setFrozenRepetitionRange(this._frozenKey, { start, end: renderedText.length });
			}
		}
		this.applyHighlights(spans);
		this.reportDetectedLength(spans);
		return spans;
	}

	/**
	 * Applies a frozen range to the current rendered text. The tail runs to
	 * the end of the text by definition, and the final chunk may only be
	 * rendered together with `isComplete` (so no streaming detection ever
	 * saw it), so the range is always extended to the current end instead
	 * of using the stale absolute end captured during streaming. Reports no
	 * detection: the content parts forward `onDidChangeDetection` to the
	 * warning service while the response is incomplete, and a completed
	 * part must not re-register a warning for a repetition that is over.
	 */
	private _applyFrozenRange(start: number, renderedText: string): IRepetitionSpan[] {
		const spans: IRepetitionSpan[] = [{ start, end: renderedText.length, layer: 1 }];
		this.applyHighlights(spans);
		this.reportDetectedLength([]);
		return spans;
	}

	/**
	 * Detects a repetition in the completed text when no frozen range was
	 * recorded during generation (e.g. the workbench was reset before the
	 * first streaming detection persisted). Runs the same guards as the
	 * streaming scan, highlights the repeating tail, and persists the
	 * range so subsequent renders reuse it. Reports no detection, so a
	 * completed part never re-registers a warning.
	 */
	private _detectCompletedText(renderedText: string): IRepetitionSpan[] {
		const sourceText = this._rawText && this._rawText.length > 0 ? this._rawText : renderedText;
		const sourceTail = findRepeatingTail(sourceText);
		if (!sourceTail || sourceTail.period < MIN_PERIOD_LENGTH || sourceText.length - sourceTail.start < this.minLength || sourceTail.count < MIN_REPETITION_COUNT) {
			this.applyHighlights([]);
			this.reportDetectedLength([]);
			return [];
		}
		let start = Math.floor(renderedText.length * (sourceTail.start / sourceText.length));
		const renderedTail = findRepeatingTail(renderedText);
		if (renderedTail && renderedTail.period >= MIN_PERIOD_LENGTH && renderedTail.count >= MIN_REPETITION_COUNT) {
			start = renderedTail.start;
		}
		if (start < 0) {
			start = 0;
		}
		if (start >= renderedText.length) {
			start = renderedText.length;
		}
		const spans: IRepetitionSpan[] = start < renderedText.length ? [{ start, end: renderedText.length, layer: 1 }] : [];
		if (spans.length > 0 && this._frozenKey) {
			setFrozenRepetitionRange(this._frozenKey, { start, end: renderedText.length });
		}
		this.applyHighlights(spans);
		this.reportDetectedLength([]);
		return spans;
	}

	/**
	 * Computes the length of the detected repeated tail and fires
	 * {@link onDidChangeDetection} when it changes. The length is the size of
	 * the outermost (highest layer) span, which is the full extent of the
	 * repeated segment.
	 */
	private reportDetectedLength(spans: IRepetitionSpan[]): void {
		const detectedLength = spans.length > 0 ? spans[0].end - spans[0].start : undefined;
		if (detectedLength === this._lastDetectedLength) {
			return;
		}
		this._lastDetectedLength = detectedLength;
		this._onDidChangeDetection.fire(detectedLength);
	}

	/**
	 * Re-runs detection after the DOM has been rebuilt by a re-render. Called
	 * on every streaming update so that newly repeated segments are
	 * highlighted as soon as they appear.
	 */
	reapply(): void {
		this.detect();
	}

	/** Removes all highlights. */
	clear(): void {
		this._removeFrame();
		this._frameSpans = [];
	}

	override dispose(): void {
		// The stored range belongs to the response+part, not to this DOM
		// instance, so it must survive disposal and be re-applied by the
		// next render of the same part (e.g. after Stop rebuilds the DOM).
		super.dispose();
	}

	/**
	 * Walks the rendered DOM and produces both the full text (with newlines
	 * inserted for `<br>` and block-level elements so line structure is
	 * preserved) and the text-node segments whose offsets index into that
	 * text. Newlines are not backed by text nodes, so they appear in the text
	 * but not in the segments.
	 */
	private collectTextAndSegments(): { text: string; segments: ITextSegment[]; totalLength: number } {
		const segments: ITextSegment[] = [];
		let text = '';
		let offset = 0;
		const walk = (node: Node): void => {
			if (node.nodeType === 3 /* Node.TEXT_NODE */) {
				const textNode = node as Text;
				const length = textNode.data.length;
				if (length > 0) {
					segments.push({ node: textNode, start: offset, end: offset + length });
					text += textNode.data;
					offset += length;
				}
				return;
			}
			if (node.nodeType !== 1 /* Node.ELEMENT_NODE */) {
				return;
			}
			const element = node as Element;
			const tag = element.tagName.toLowerCase();
			if (tag === 'br') {
				text += '\n';
				offset += 1;
				return;
			}
			if (isBlockElement(tag)) {
				// Insert a single newline before the block element (except for
				// the first one) so that separate blocks are treated as
				// separate lines. No trailing newline is added, to avoid
				// double newlines between adjacent blocks.
				if (offset > 0) {
					text += '\n';
					offset += 1;
				}
				for (const child of element.childNodes) {
					walk(child);
				}
				return;
			}
			for (const child of element.childNodes) {
				walk(child);
			}
		};
		// Walk the root's children (not the root itself) so the container
		// div does not contribute a spurious leading/trailing newline.
		for (const child of this.root.childNodes) {
			walk(child);
		}
		return { text, segments, totalLength: text.length };
	}

	private applyHighlights(spans: IRepetitionSpan[]): void {
		// The frame is a separate SVG overlay, so re-rendering the DOM
		// underneath us does not disturb the text; it only needs to be
		// redrawn against the new layout. Remove any stale overlay first
		// (e.g. left behind by a previous root or a disposed monitor).
		// eslint-disable-next-line eslint-js/no-restricted-syntax
		for (const frame of this.root.querySelectorAll(`svg.${ChatRepetitionMonitor.FRAME_CLASS}`)) {
			frame.remove();
		}
		this._frame = undefined;
		this._framePath = undefined;
		this._frameVisible = false;
		this._frameSpans = spans;
		if (spans.length === 0) {
			return;
		}
		this._scheduleDrawFrame();
	}

	/**
	 * Draws the SVG frame around the currently stored highlight spans,
	 * using the line boxes of the highlighted text. A single outline
	 * hugs the first and last lines and spans the full width of the
	 * middle lines, so it stays tight even when the first or last line
	 * is shorter than the block. The root must be `position: relative`
	 * (see the part CSS) for the overlay to anchor to it.
	 */
	private _drawFrame(): void {
		const spans = this._frameSpans;
		if (spans.length === 0 || !this.root.isConnected) {
			this._removeFrame();
			return;
		}
		// The overlay must anchor to the root; ensure it even when the root
		// is a container whose stylesheet does not set `position: relative`
		// (e.g. thinking summary rows).
		if (this.root.style.position !== 'relative') {
			this.root.style.position = 'relative';
		}
		const { segments, totalLength } = this.collectTextAndSegments();
		const rects: DOMRect[] = [];
		for (const span of spans) {
			const start = Math.max(0, span.start);
			const end = Math.min(totalLength, span.end);
			if (end <= start) {
				continue;
			}
			for (const segment of segments) {
				const from = Math.max(start, segment.start);
				const to = Math.min(end, segment.end);
				if (from >= to) {
					continue;
				}
				const range = this.root.ownerDocument.createRange();
				range.setStart(segment.node, from - segment.start);
				range.setEnd(segment.node, to - segment.start);
				for (const rect of range.getClientRects()) {
					if (rect.width > 0 && rect.height > 0) {
						rects.push(rect);
					}
				}
			}
		}
		if (rects.length === 0) {
			// The root's text may not be laid out yet (e.g. a reused row
			// element attached in the same task). Retry on the next frame
			// instead of dropping the frame; the MutationObserver below
			// also redraws once the DOM settles.
			if (!this._drawScheduled) {
				this._scheduleDrawFrame();
			}
			this._removeFrame();
			return;
		}
		const rootRect = this.root.getBoundingClientRect();
		const padX = ChatRepetitionMonitor.FRAME_PAD_X;
		const padY = ChatRepetitionMonitor.FRAME_PAD_Y;
		const first = rects[0];
		const last = rects[rects.length - 1];
		const left = Math.min(...rects.map(rect => rect.left)) - rootRect.left - padX;
		const right = Math.max(...rects.map(rect => rect.right)) - rootRect.left + padX;
		// Lock the top and left to the first measurement for this span
		// start: during streaming the start stays fixed while the text
		// grows, but re-rendered DOM (e.g. a re-used thinking row whose
		// layout flushes late) yields transiently different first rects,
		// which made the top edge waver. The bottom/right still track the
		// growing tail. Re-measure only when the span start moves (a new
		// repetition onset) or the root itself has moved vertically.
		const spanStart = spans[0].start;
		let firstLeft: number;
		let firstTop: number;
		if (this._frameStart === spanStart && this._frameFirstTop !== undefined && this._frameFirstLeft !== undefined) {
			firstTop = this._frameFirstTop;
			firstLeft = this._frameFirstLeft;
		} else {
			firstTop = first.top - rootRect.top - padY;
			firstLeft = first.left - rootRect.left - padX;
			this._frameStart = spanStart;
			this._frameFirstTop = firstTop;
			this._frameFirstLeft = firstLeft;
		}
		const firstBottom = first.bottom - rootRect.top + padY;
		const lastTop = last.top - rootRect.top - padY;
		const lastRight = last.right - rootRect.left + padX;
		const lastBottom = last.bottom - rootRect.top + padY;
		const d = rects.length === 1
			? `M${firstLeft} ${firstTop}H${lastRight}V${lastBottom}H${firstLeft}Z`
			: `M${firstLeft} ${firstTop}H${right}V${lastTop}H${lastRight}V${lastBottom}H${left}V${firstBottom}H${firstLeft}Z`;
		if (!this._frame) {
			const doc = this.root.ownerDocument;
			const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
			svg.setAttribute('class', ChatRepetitionMonitor.FRAME_CLASS);
			svg.setAttribute('aria-hidden', 'true');
			const path = doc.createElementNS('http://www.w3.org/2000/svg', 'path');
			svg.appendChild(path);
			svg.style.cssText = 'position:absolute;inset:0;width:100%;height:100%;overflow:visible;pointer-events:none;';
			path.setAttribute('fill', 'none');
			path.setAttribute('stroke-width', '2');
			this.root.appendChild(svg);
			this._frame = svg;
			this._framePath = path;
		}
		this._framePath?.setAttribute('d', d);
		this._framePath?.style.setProperty('--repetition-layer', String(spans[0].layer));
		this._frameVisible = true;
		this._watchRootForChanges();
	}

	/**
	 * Observes the root for child-list / character-data changes and redraws
	 * the frame when they settle. Thinking rows are re-rendered with a
	 * reused element while streaming, so the DOM under the frame changes
	 * without a new `reapply()` call; a `ResizeObserver` alone does not
	 * fire when the content grows within the same box. Watching mutations
	 * keeps the frame aligned with the text.
	 */
	private _watchRootForChanges(): void {
		if (this._mutationObserver) {
			return;
		}
		this._mutationObserver = new MutationObserver(() => {
			if (this._frameSpans.length > 0) {
				this._scheduleDrawFrame();
			}
		});
		this._mutationObserver.observe(this.root, { childList: true, characterData: true, subtree: true });
	}

	private _removeFrame(): void {
		this._mutationObserver?.disconnect();
		this._mutationObserver = undefined;
		this._drawScheduledDisposable?.dispose();
		this._drawScheduledDisposable = undefined;
		this._drawScheduled = false;
		this._frameStart = undefined;
		this._frameFirstTop = undefined;
		this._frameFirstLeft = undefined;
		this._frame?.remove();
		this._frame = undefined;
		this._framePath = undefined;
		this._frameVisible = false;
	}

	/**
	 * Schedules a frame redraw for the next animation frame. The DOM may
	 * still be settling when `reapply()` runs (e.g. a row re-rendered with
	 * a reused element whose layout has not been flushed yet), and a
	 * synchronous `getClientRects()` can return zero rects for a freshly
	 * attached node. Deferring until the next frame guarantees a settled
	 * layout, and the ResizeObserver / MutationObserver below catch any
	 * later reflow.
	 */
	private _scheduleDrawFrame(): void {
		this._drawScheduled = true;
		if (this._drawScheduledDisposable) {
			return;
		}
		this._drawScheduledDisposable = dom.scheduleAtNextAnimationFrame(dom.getWindow(this.root), () => {
			this._drawScheduledDisposable = undefined;
			this._drawScheduled = false;
			if (this._frameSpans.length > 0) {
				this._drawFrame();
			}
		});
	}
}


/** Block-level elements that should be treated as line breaks in the collected text. */
const BLOCK_ELEMENTS = new Set([
	'address', 'article', 'aside', 'blockquote', 'dd', 'details', 'div', 'dl',
	'dt', 'fieldset', 'figcaption', 'figure', 'footer', 'form', 'h1', 'h2',
	'h3', 'h4', 'h5', 'h6', 'header', 'hr', 'li', 'main', 'nav', 'ol', 'p',
	'pre', 'section', 'table', 'ul',
]);

function isBlockElement(tag: string): boolean {
	return BLOCK_ELEMENTS.has(tag);
}

/** The repeating tail of a text, as found by {@link findRepeatingTail}. */
export interface IRepeatingTail {
	/** Start offset (into `text`) of the repeating tail. */
	readonly start: number;
	/** Length of the smallest repeating unit (the period). */
	readonly period: number;
	/** Number of full repetitions of the period in the tail (>= 1). */
	readonly count: number;
}

/**
 * Finds the repeating tail of `text` using the Z-algorithm on the reversed
 * text. Returns `null` if the text is empty. The "repeating tail" is the
 * longest suffix of `text` that is periodic with some period: the suffix
 * decomposes into full repetitions of a block plus at most one partial block
 * at the end. The result also reports the period length and the number of
 * full repetitions, which callers use to filter out short stuttering.
 */
export function findRepeatingTail(text: string): IRepeatingTail | null {
	const n = text.length;
	if (n === 0) {
		return null;
	}

	const r = new Uint16Array(n);
	for (let i = 0; i < n; i++) {
		r[i] = text.charCodeAt(n - 1 - i);
	}

	const z = new Int32Array(n);
	for (let i = 1, l = 0, rt = 0; i < n; i++) {
		let k = i < rt ? Math.min(rt - i, z[i - l]) : 0;
		while (i + k < n && r[k] === r[i + k]) {
			k++;
		}
		z[i] = k;
		if (i + k > rt) {
			l = i;
			rt = i + k;
		}
	}

	let len = 1;
	let accepted = 1;
	// The smallest confirmed period, before it is multiplied out to cover the
	// whole repeating tail. This is the length of a single repeated unit.
	let basePeriod = 1;

	for (; ;) {
		let q = len;
		while (q + len <= n && z[q] < len) {
			q++;
		}
		if (q + len > n) {
			break;
		}

		if (q === len) {
			basePeriod = len;
			let k = 2;
			while (k * len < n && z[k * len] >= len) {
				k++;
			}
			len *= k;
			accepted = len;
		} else {
			len = q;
		}
	}

	const partial = accepted < n ? z[accepted] : 0;
	let start = n - accepted - partial;
	// The Z-algorithm's `partial` extension may pull in trailing characters
	// of the preceding (non-repeating) text when they happen to match the
	// end of the period — e.g. the ". " after the last intro sentence
	// matches the period's trailing ". ". Trim the head of the tail while
	// it is not aligned with the period's start, so the highlight begins
	// exactly at the first full repetition instead of overlapping the
	// previous sentence by a few characters.
	while (start > 0 && ((n - start) % basePeriod) !== 0) {
		start++;
	}
	const tailLength = n - start;
	return { start, period: basePeriod, count: Math.max(1, Math.floor(tailLength / basePeriod)) };
}

/**
 * Minimum length of the repeating unit (period) for a detection to be
 * reported. Filters out short stuttering (e.g. "ababab").
 */
const MIN_PERIOD_LENGTH = 8;

/**
 * Minimum number of full repetitions of the period required for a
 * detection to be reported. A single repeat of a long block (count 2) is
 * legitimate output — models routinely restate a sentence, echo a snippet,
 * or emit two similar paragraphs — so requiring at least three repetitions
 * is what separates a stuck generation loop from normal text. This is
 * exported for the model-level detector, which applies the same guard.
 */
export const MIN_REPETITION_COUNT = 3;
