/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ChatRepetitionMonitor, findRepeatingTail, getFrozenRepetitionRange, clearFrozenRepetitionRange, setFrozenRepetitionRange, installFrozenRepetitionStorage, frozenRepetitionKey } from '../../../../browser/widget/chatContentParts/chatRepetitionMonitor.js';

function repeat(unit: string, times: number): string {
	let out = '';
	for (let i = 0; i < times; i++) {
		out += unit;
	}
	return out;
}

suite('ChatRepetitionMonitor', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	suite('findRepeatingTail', () => {

		test('returns null for empty text', () => {
			assert.strictEqual(findRepeatingTail(''), null);
		});

		test('detects a long sentence repeated many times', () => {
			// The scenario that motivated this fix: a ~295-char sentence repeated.
			const sentence = 'The real issue is that the agent is returning an error result with "The operation was interrupted" rather than throwing, so my invokeError check won\'t catch it. I need to also check if the result\'s error details contain cancellation-related keywords to properly detect when the user stopped the subagent. ';
			const text = repeat(sentence, 15);
			const tail = findRepeatingTail(text);
			assert.ok(tail, 'expected a repeating tail');
			assert.strictEqual(tail!.period, sentence.length);
			assert.strictEqual(tail!.count, 15);
			assert.strictEqual(tail!.start, 0);
		});

		test('detects a repeated unit with a non-periodic prefix', () => {
			const unit = 'alpha beta gamma delta ';
			const prefix = 'some intro text that is not repeated ';
			const text = prefix + repeat(unit, 6);
			const tail = findRepeatingTail(text);
			assert.ok(tail, 'expected a repeating tail');
			assert.strictEqual(tail!.period, unit.length);
			// The tail starts exactly at the first repeated unit: the Z
			// algorithm's partial extension must not pull in the trailing
			// characters of the preceding text that happen to match the
			// period's tail.
			assert.strictEqual(tail!.start, prefix.length, `expected start at ${prefix.length}, got ${tail!.start}`);
			// The tail covers the full repeated content.
			assert.ok(text.length - tail!.start >= repeat(unit, 6).length - 1, `expected tail to cover the repeated content, got ${text.length - tail!.start}`);
		});

		test('tail starts exactly at the first repeated sentence after intro sentences', () => {
			// Regression: the intro's trailing ". " matches the period's
			// trailing ". ", so the partial extension folded two characters
			// of the previous sentence into the frame.
			const intro = [
				'Wstępne zdanie numer 1, różne od powtarzanego, aby powtórzenie zaczęło się dopiero po kilku zdaniach.',
				'Wstępne zdanie numer 2, różne od powtarzanego, aby powtórzenie zaczęło się dopiero po kilku zdaniach.',
				'Wstępne zdanie numer 3, różne od powtarzanego, aby powtórzenie zaczęło się dopiero po kilku zdaniach.',
			].join(' ');
			const unit = 'To jest zdanie powtarzane przez fake LLM, aby przetestować obsługę powtarzającego się kontekstu i strumieniowania. ';
			const text = intro + ' ' + repeat(unit, 10);
			const tail = findRepeatingTail(text);
			assert.ok(tail, 'expected a repeating tail');
			assert.strictEqual(tail!.start, intro.length + 1, `expected start at ${intro.length + 1}, got ${tail!.start}`);
			assert.strictEqual(text.slice(tail!.start, tail!.start + 2), 'To');
		});

		test('does not report short stuttering as a meaningful period', () => {
			// "ababab..." has a period of 2, which is below the minimum period.
			const text = repeat('ab', 50);
			const tail = findRepeatingTail(text);
			// The algorithm still finds the period; the guard lives in detectRepetitions.
			assert.ok(tail);
			assert.strictEqual(tail!.period, 2);
		});

		test('returns a single-char period for a run of identical chars', () => {
			const tail = findRepeatingTail('aaaaaaaaaa');
			assert.ok(tail);
			assert.strictEqual(tail!.period, 1);
		});
	});

	suite('frozenRepetitionKey', () => {

		test('is stable across a response id change (requestId-based)', () => {
			// After a restart the response model gets a fresh UUID, but the
			// requestId is restored from storage, so the frozen range must
			// be keyed by it or the rebuilt part would never find it.
			const before = frozenRepetitionKey({ requestId: 'request_1' }, 'markdown', 2);
			const after = frozenRepetitionKey({ requestId: 'request_1' }, 'markdown', 2);
			assert.strictEqual(before, after);
			assert.strictEqual(before, 'request_1:markdown:2');
			assert.notStrictEqual(frozenRepetitionKey({ requestId: 'request_2' }, 'markdown', 2), before);
			assert.notStrictEqual(frozenRepetitionKey({ requestId: 'request_1' }, 'thinking', 2), before);
		});
	});

	suite('monitor detection', () => {

		function createMonitor(text: string, rawText?: string, minLength?: number): { monitor: ChatRepetitionMonitor; detected: (number | undefined)[] } {
			const root = document.createElement('div');
			root.textContent = text;
			const monitor = new ChatRepetitionMonitor(root, minLength);
			const detected: (number | undefined)[] = [];
			const subscription = monitor.onDidChangeDetection(length => detected.push(length));
			if (rawText) {
				monitor.setRawText(rawText);
			}
			monitor.reapply();
			subscription.dispose();
			return { monitor, detected };
		}

		test('detects a long repeated sentence', () => {
			const sentence = 'The real issue is that the agent is returning an error result with "The operation was interrupted" rather than throwing, so my invokeError check won\'t catch it. I need to also check if the result\'s error details contain cancellation-related keywords to properly detect when the user stopped the subagent. ';
			const { monitor, detected } = createMonitor(repeat(sentence, 15));
			assert.ok(detected[detected.length - 1], 'expected a detection');
			assert.ok((detected[detected.length - 1] ?? 0) >= 300, `expected detection >= 300, got ${detected[detected.length - 1]}`);
			monitor.dispose();
		});

		test('does not flag short stuttering', () => {
			const { monitor, detected } = createMonitor(repeat('ab', 50));
			assert.strictEqual(detected[detected.length - 1], undefined);
			monitor.dispose();
		});

		test('does not flag non-periodic prose', () => {
			const prose = 'This is a perfectly normal sentence. And here is another one that says something different. The third sentence is also unique and does not repeat the previous ones at all. We keep going with fresh ideas and no repetition whatsoever in this block of text.';
			const { monitor, detected } = createMonitor(prose);
			assert.strictEqual(detected[detected.length - 1], undefined);
			monitor.dispose();
		});

		test('detects repetition in text longer than 4000 characters', () => {
			// A ~200-char unit repeated 30 times = 6000 chars total.
			const unit = 'x'.repeat(200) + ' ';
			const { monitor, detected } = createMonitor(repeat(unit, 30));
			assert.ok(detected[detected.length - 1], 'expected a detection in long text');
			assert.ok((detected[detected.length - 1] ?? 0) >= 300, `expected detection >= 300, got ${detected[detected.length - 1]}`);
			monitor.dispose();
		});

		test('does not detect when tail is below minLength', () => {
			// A 100-char unit repeated 2 times = 200 chars total, below the default 300.
			const unit = 'y'.repeat(100) + ' ';
			const { monitor, detected } = createMonitor(repeat(unit, 2));
			assert.strictEqual(detected[detected.length - 1], undefined);
			monitor.dispose();
		});

		test('does not flag a long block repeated only once (count 2)', () => {
			// Two identical 200-char blocks reach the 300-char threshold, but a
			// single restatement is legitimate output, not a stuck loop.
			const unit = 'x'.repeat(200) + ' ';
			const { monitor, detected } = createMonitor(repeat(unit, 2));
			assert.strictEqual(detected[detected.length - 1], undefined);
			monitor.dispose();
		});

		test('flags a long block repeated three or more times', () => {
			const unit = 'x'.repeat(200) + ' ';
			const { monitor, detected } = createMonitor(repeat(unit, 3));
			assert.ok(detected[detected.length - 1], 'expected a detection for count >= 3');
			monitor.dispose();
		});

		test('detects when tail meets a custom minLength', () => {
			// A 100-char unit repeated 3 times = 303 chars total.
			const unit = 'z'.repeat(100) + ' ';
			const { monitor, detected } = createMonitor(repeat(unit, 3), undefined, 150);
			assert.ok(detected[detected.length - 1], 'expected a detection with lower minLength');
			monitor.dispose();
		});

		test('detects using raw text when the rendered text is shorter', () => {
			// The raw markdown carries bold markers that are stripped when
			// rendered, so the rendered text is shorter than the raw text. The
			// raw text reaches the 300 threshold; the rendered text does not.
			const rawUnit = '**abcdefgh**\n'; // 13 chars (period >= 8)
			const renderedUnit = 'abcdefgh\n'; // 9 chars
			const raw = repeat(rawUnit, 24); // 312 chars
			const rendered = repeat(renderedUnit, 24); // 216 chars
			assert.ok(raw.length >= 300, `raw should reach threshold, got ${raw.length}`);
			assert.ok(rendered.length < 300, `rendered should be below threshold, got ${rendered.length}`);
			const { monitor, detected } = createMonitor(rendered, raw);
			assert.ok(detected[detected.length - 1], 'expected a detection driven by the raw text');
			monitor.dispose();
		});

		test('does not detect when neither raw nor rendered text reaches the threshold', () => {
			const rawUnit = '**hi**\n';
			const renderedUnit = 'hi\n';
			const { monitor, detected } = createMonitor(repeat(renderedUnit, 10), repeat(rawUnit, 10));
			assert.strictEqual(detected[detected.length - 1], undefined);
			monitor.dispose();
		});


		function getFrame(root: HTMLElement): { svg: SVGSVGElement; path: SVGPathElement } | undefined {
			const svg = root.querySelector('svg.chat-repeated-frame');
			if (!svg) {
				return undefined;
			}
			const path = svg.querySelector('path');
			return path ? { svg: svg as SVGSVGElement, path: path as SVGPathElement } : undefined;
		}

		test('re-applying keeps exactly one highlight span and preserves text', () => {
			// Streaming re-renders the DOM and re-runs reapply() on every
			// update; the highlight must not nest inside itself or lose text.
			const root = document.createElement('div');
			const text = repeat('abcdefghij ', 40);
			root.textContent = text;
			const monitor = new ChatRepetitionMonitor(root);
			monitor.reapply();
			monitor.reapply();
			assert.strictEqual(root.querySelectorAll('svg.chat-repeated-frame').length, 1, 'exactly one frame overlay');
			const frame = getFrame(root);
			assert.ok(frame, 'expected an SVG frame');
			assert.ok(frame!.path.getAttribute('d')?.startsWith('M'), 'frame path must be drawn');
			assert.strictEqual(root.textContent, text, 'text content must be untouched by the frame');
			monitor.dispose();
		});

		test('does not highlight from the first occurrence when rendered tail has count < 3', () => {
			// Raw text repeats 3 times, rendered text only twice (formatting
			// stripped): the highlight must not start at the first occurrence.
			const prefix = 'x'.repeat(100) + ' ';
			const rawUnit = '**' + 'a'.repeat(200) + '**\n'; // 205 chars
			const renderedUnit = 'a'.repeat(200) + '\n'; // 201 chars
			const renderedText = prefix + repeat(renderedUnit, 2);
			const root = document.createElement('div');
			root.textContent = renderedText;
			const monitor = new ChatRepetitionMonitor(root);
			monitor.setRawText(prefix + repeat(rawUnit, 3));
			monitor.reapply();
			const frame = getFrame(root);
			assert.ok(frame, 'expected a frame');
			// The first unit must not be framed: the frame's left edge must
			// start beyond the prefix width.
			const d = frame!.path.getAttribute('d') ?? '';
			const firstLeft = Number(d.slice(1).split(' ')[0]);
			assert.ok(firstLeft > 0, 'frame must not start at the prefix');
			monitor.dispose();
		});

		test('highlight survives a full re-render of the root', () => {
			const root = document.createElement('div');
			const text = repeat('abcdefghij ', 40);
			root.textContent = text;
			const monitor = new ChatRepetitionMonitor(root);
			monitor.reapply();
			assert.strictEqual(root.querySelectorAll('svg.chat-repeated-frame').length, 1);

			root.textContent = text;
			monitor.reapply();
			assert.strictEqual(root.querySelectorAll('svg.chat-repeated-frame').length, 1);
			assert.strictEqual(root.textContent, text);
			monitor.dispose();
		});

		test('frame top stays constant while the text keeps growing', () => {
			// During streaming the tail grows while its start stays fixed;
			// the frame's top edge must be locked to the first measurement
			// instead of waving with every redraw.
			const root = document.createElement('div');
			root.textContent = repeat('abcdefghij ', 40);
			const monitor = new ChatRepetitionMonitor(root);
			monitor.reapply();
			const firstD = getFrame(root)?.path.getAttribute('d');
			assert.ok(firstD?.startsWith('M'), 'expected a frame');
			root.textContent = repeat('abcdefghij ', 60);
			monitor.reapply();
			const secondD = getFrame(root)?.path.getAttribute('d');
			assert.ok(secondD?.startsWith('M'), 'expected a frame after growth');
			const firstTop = Number(firstD!.slice(firstD!.indexOf(' ') + 1).split('H')[0]);
			const secondTop = Number(secondD!.slice(secondD!.indexOf(' ') + 1).split('H')[0]);
			assert.strictEqual(secondTop, firstTop, 'top edge must not move while the span start is unchanged');
			monitor.dispose();
		});

		test('highlight is frozen on completion and re-applied on re-render', () => {
			// Detection happened during generation; after Stop the monitor must
			// keep the frozen highlight (same start offset) on re-renders, but
			// report no detection so the warning notification is cleared.
			const root = document.createElement('div');
			const text = repeat('abcdefghij ', 40);
			root.textContent = text;
			const monitor = new ChatRepetitionMonitor(root);
			const detected: (number | undefined)[] = [];
			const subscription = monitor.onDidChangeDetection(length => detected.push(length));
			monitor.reapply();
			const streamingFrame = getFrame(root);
			assert.ok(streamingFrame, 'expected a frame while streaming');
			const streamingD = streamingFrame!.path.getAttribute('d');

			monitor.setStreaming(false);
			root.textContent = text;
			monitor.reapply();
			const frozenFrame = getFrame(root);
			assert.ok(frozenFrame, 'expected the frozen frame after completion');
			assert.strictEqual(frozenFrame!.path.getAttribute('d'), streamingD);
			assert.strictEqual(detected[detected.length - 1], undefined, 'completed re-application must report no detection');
			subscription.dispose();
			monitor.dispose();
		});

		test('a new monitor for the same response+part re-applies the stored range after completion', () => {
			// The streaming part detects and freezes a range; after Stop the
			// part is rebuilt (new monitor, isComplete) and must highlight the
			// stored range without scanning the text.
			const key = 'response-1:markdown:2';
			clearFrozenRepetitionRange(key);
			const text = repeat('abcdefghij ', 40);
			const streamingRoot = document.createElement('div');
			streamingRoot.textContent = text;
			const streamingMonitor = new ChatRepetitionMonitor(streamingRoot);
			streamingMonitor.setFrozenKey(key);
			streamingMonitor.reapply();
			const streamingFrame = getFrame(streamingRoot);
			assert.ok(streamingFrame, 'expected a frame while streaming');
			assert.deepStrictEqual(getFrozenRepetitionRange(key), { start: 0, end: text.length });
			streamingMonitor.dispose();

			const completedRoot = document.createElement('div');
			completedRoot.textContent = text;
			const completedMonitor = new ChatRepetitionMonitor(completedRoot);
			completedMonitor.setFrozenKey(key);
			completedMonitor.setStreaming(false);
			const detected: (number | undefined)[] = [];
			const subscription = completedMonitor.onDidChangeDetection(length => detected.push(length));
			completedMonitor.reapply();
			const completedFrame = getFrame(completedRoot);
			assert.ok(completedFrame, 'expected the stored frame on the rebuilt part');
			assert.strictEqual(completedFrame!.path.getAttribute('d'), streamingFrame!.path.getAttribute('d'));
			assert.strictEqual(detected[detected.length - 1], undefined, 'rebuilt completed part must not re-register a warning');
			subscription.dispose();
			completedMonitor.dispose();
		});

		test('completion re-applies the stored range through the end of the final chunk', () => {
			// The last repetition may only be rendered together with
			// isComplete, so no streaming detection saw it. The frozen start
			// is kept, but the highlight must extend to the new end instead
			// of stopping at the stale end captured during streaming.
			const key = 'response-3:markdown:0';
			clearFrozenRepetitionRange(key);
			const streamingText = repeat('abcdefghij ', 30);
			const streamingRoot = document.createElement('div');
			streamingRoot.textContent = streamingText;
			const streamingMonitor = new ChatRepetitionMonitor(streamingRoot);
			streamingMonitor.setFrozenKey(key);
			streamingMonitor.reapply();
			assert.deepStrictEqual(getFrozenRepetitionRange(key), { start: 0, end: streamingText.length });
			streamingMonitor.dispose();

			const completedText = repeat('abcdefghij ', 40);
			const completedRoot = document.createElement('div');
			completedRoot.textContent = completedText;
			const completedMonitor = new ChatRepetitionMonitor(completedRoot);
			completedMonitor.setFrozenKey(key);
			completedMonitor.setStreaming(false);
			completedMonitor.reapply();
			const frame = getFrame(completedRoot);
			assert.ok(frame, 'expected the stored frame on the rebuilt part');
			// The frame must extend to the end of the final text (its bottom
			// edge is the last line's bottom plus padding), not stop at the
			// stale end captured during streaming.
			assert.ok((frame!.path.getAttribute('d') ?? '').includes('H'), 'frame path must be drawn');
			completedMonitor.dispose();
		});

		test('frozen ranges survive a restart via storage persistence', () => {
			// Simulate a workbench reset: the in-memory map is gone, but the
			// storage backend still holds the range written during generation.
			// A completed part must restore it from storage.
			const key = 'response-4:markdown:0';
			const persisted: Record<string, unknown> = {};
			const storage = {
				get: (_key: string, _scope: unknown, defaultValue?: string) => (persisted[_key] as string | undefined) ?? defaultValue ?? '{}',
				store: (key: string, value: string) => { persisted[key] = value; },
			};
			// Install before any range lookup so the backend is active.
			installFrozenRepetitionStorage(storage as never);
			setFrozenRepetitionRange(key, { start: 0, end: 440 });
			assert.ok(Object.values(persisted).some(value => typeof value === 'string' && value.includes(key)), 'range must be persisted to storage');
			// Clear only the in-memory copy (storage is left as a reset would
			// find it), then verify the range is restored from storage.
			clearFrozenRepetitionRange(key);

			const root = document.createElement('div');
			root.textContent = repeat('abcdefghij ', 40);
			const monitor = new ChatRepetitionMonitor(root);
			monitor.setFrozenKey(key);
			monitor.setStreaming(false);
			monitor.reapply();
			assert.strictEqual(root.querySelectorAll('svg.chat-repeated-frame').length, 1, 'frame must be restored from storage after restart');
			monitor.dispose();
		});

		test('storage is read through on every lookup, not only once', () => {
			// Regression: loadFrozenRanges used to skip the read once the
			// in-memory map was non-empty, so a range written after the first
			// (empty) hydration was never seen by later lookups.
			const key = 'response-5:markdown:0';
			const persisted: Record<string, unknown> = {};
			const storage = {
				get: (_key: string, _scope: unknown, defaultValue?: string) => (persisted[_key] as string | undefined) ?? defaultValue ?? '{}',
				store: (key: string, value: string) => { persisted[key] = value; },
			};
			installFrozenRepetitionStorage(storage as never);
			assert.strictEqual(getFrozenRepetitionRange(key), undefined, 'first lookup hydrates an empty map');
			setFrozenRepetitionRange(key, { start: 0, end: 440 });
			assert.deepStrictEqual(getFrozenRepetitionRange(key), { start: 0, end: 440 }, 'range written after an empty hydration must be visible');
		});

		test('a stored range from another part is not applied', () => {
			const key = 'response-2:markdown:0';
			clearFrozenRepetitionRange(key);
			const root = document.createElement('div');
			root.textContent = repeat('abcdefghij ', 40);
			const monitor = new ChatRepetitionMonitor(root);
			monitor.setFrozenKey('response-2:markdown:1');
			monitor.setStreaming(false);
			monitor.reapply();
			assert.strictEqual(root.querySelectorAll('svg.chat-repeated-frame').length, 0);
			monitor.dispose();
		});

		test('detects periodic text for a part created after completion (no frozen range)', () => {
			// After a reset there is no frozen range; the completed part must
			// still highlight the repeating tail instead of staying plain.
			const root = document.createElement('div');
			const text = repeat('abcdefghij ', 40);
			root.textContent = text;
			const monitor = new ChatRepetitionMonitor(root);
			monitor.setStreaming(false);
			monitor.reapply();
			const frame = getFrame(root);
			assert.ok(frame, 'expected a frame for periodic completed text');
			assert.ok(frame!.path.getAttribute('d')?.startsWith('M'), 'frame path must be drawn');
			monitor.dispose();
		});

		test('does not detect non-periodic text for a part created after completion', () => {
			const root = document.createElement('div');
			root.textContent = 'This is a normal response. It discusses several different topics and does not repeat itself in any meaningful way.';
			const monitor = new ChatRepetitionMonitor(root);
			monitor.setStreaming(false);
			monitor.reapply();
			assert.strictEqual(root.querySelectorAll('svg.chat-repeated-frame').length, 0);
			monitor.dispose();
		});
	});
});
