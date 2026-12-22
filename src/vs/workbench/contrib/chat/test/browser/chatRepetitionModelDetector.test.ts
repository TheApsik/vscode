/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../base/test/common/utils.js';
import { isSameToolCall, isLastTextBlock, stableStringify } from '../../browser/chatRepetitionModelDetector.js';
import { IChatToolInvocation } from '../../common/chatService/chatService.js';

suite('ChatRepetitionModelDetector', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	suite('isSameToolCall', () => {

		function makeInvocation(toolId: string, toolSpecificData?: IChatToolInvocation['toolSpecificData']): IChatToolInvocation {
			return {
				toolId,
				toolSpecificData,
			} as IChatToolInvocation;
		}

		test('returns false for different toolIds', () => {
			const a = makeInvocation('search');
			const b = makeInvocation('read_file');
			assert.strictEqual(isSameToolCall(a, b), false);
		});

		// Regression: while streaming, invocationMessage is just the tool's
		// display name for every call, so it must never be used to decide
		// equality — different files read via the same tool are not a loop.
		test('returns false when parameters are unknown, even with identical messages', () => {
			const a = { toolId: 'readFile', invocationMessage: 'Read', toolSpecificData: undefined } as IChatToolInvocation;
			const b = { toolId: 'readFile', invocationMessage: 'Read', toolSpecificData: undefined } as IChatToolInvocation;
			assert.strictEqual(isSameToolCall(a, b), false);
		});

		test('compares parameters: different files are different calls', () => {
			const a = { toolId: 'readFile', invocationMessage: 'Read', parameters: { filePath: 'foo.ts' } } as unknown as IChatToolInvocation;
			const b = { toolId: 'readFile', invocationMessage: 'Read', parameters: { filePath: 'bar.ts' } } as unknown as IChatToolInvocation;
			const c = { toolId: 'readFile', invocationMessage: 'Read', parameters: { filePath: 'foo.ts', startLine: 1 } } as unknown as IChatToolInvocation;
			const d = { toolId: 'readFile', invocationMessage: 'Read', parameters: { filePath: 'foo.ts' } } as unknown as IChatToolInvocation;
			assert.strictEqual(isSameToolCall(a, b), false);
			assert.strictEqual(isSameToolCall(a, c), false);
			assert.strictEqual(isSameToolCall(a, d), true);
		});

		test('parameter comparison ignores key order', () => {
			const a = { toolId: 'grep', parameters: { query: 'foo', includePattern: '*.ts' } } as unknown as IChatToolInvocation;
			const b = { toolId: 'grep', parameters: { includePattern: '*.ts', query: 'foo' } } as unknown as IChatToolInvocation;
			assert.strictEqual(isSameToolCall(a, b), true);
		});

		test('falls back to rawInput for kind: input data when parameters are absent', () => {
			const a = makeInvocation('search', { kind: 'input', rawInput: { query: 'foo' } } as unknown as IChatToolInvocation['toolSpecificData']);
			const b = makeInvocation('search', { kind: 'input', rawInput: { query: 'foo' } } as unknown as IChatToolInvocation['toolSpecificData']);
			const c = makeInvocation('search', { kind: 'input', rawInput: { query: 'bar' } } as unknown as IChatToolInvocation['toolSpecificData']);
			assert.strictEqual(isSameToolCall(a, b), true);
			assert.strictEqual(isSameToolCall(a, c), false);
		});

		test('returns false when one has toolSpecificData and the other does not', () => {
			const a = makeInvocation('search');
			const b = makeInvocation('search', { kind: 'simpleTool' } as unknown as IChatToolInvocation['toolSpecificData']);
			assert.strictEqual(isSameToolCall(a, b), false);
		});

		test('returns false for different toolSpecificData kinds', () => {
			const a = makeInvocation('search', { kind: 'simpleTool' } as unknown as IChatToolInvocation['toolSpecificData']);
			const b = makeInvocation('search', { kind: 'todoList' } as unknown as IChatToolInvocation['toolSpecificData']);
			assert.strictEqual(isSameToolCall(a, b), false);
		});

		test('compares terminal commands by commandLine', () => {
			const terminalData = (cmd: string) => ({
				kind: 'terminal',
				commandLine: { original: cmd },
			}) as IChatToolInvocation['toolSpecificData'];
			const a = makeInvocation('runInTerminal', terminalData('ls -la'));
			const b = makeInvocation('runInTerminal', terminalData('ls -la'));
			assert.strictEqual(isSameToolCall(a, b), true);
		});

		test('detects different terminal commands', () => {
			const terminalData = (cmd: string) => ({
				kind: 'terminal',
				commandLine: { original: cmd },
			}) as IChatToolInvocation['toolSpecificData'];
			const a = makeInvocation('runInTerminal', terminalData('ls -la'));
			const b = makeInvocation('runInTerminal', terminalData('pwd'));
			assert.strictEqual(isSameToolCall(a, b), false);
		});

		test('compares legacy terminal commands', () => {
			const a = makeInvocation('runInTerminal', { kind: 'terminal', command: 'ls', language: 'shell' } as IChatToolInvocation['toolSpecificData']);
			const b = makeInvocation('runInTerminal', { kind: 'terminal', command: 'ls', language: 'shell' } as IChatToolInvocation['toolSpecificData']);
			assert.strictEqual(isSameToolCall(a, b), true);
		});

		test('falls back to stable comparison for other tool data kinds', () => {
			const data = (query: string) => ({ kind: 'searchTool', query } as unknown as IChatToolInvocation['toolSpecificData']);
			const a = makeInvocation('search', data('foo'));
			const b = makeInvocation('search', data('foo'));
			const c = makeInvocation('search', data('bar'));
			assert.strictEqual(isSameToolCall(a, b), true);
			assert.strictEqual(isSameToolCall(a, c), false);
		});
	});

	suite('stableStringify', () => {

		test('sorts object keys recursively, preserving array order', () => {
			assert.strictEqual(
				stableStringify({ b: 1, a: { d: 4, c: 3 } }),
				'{"a":{"c":3,"d":4},"b":1}'
			);
			assert.notStrictEqual(stableStringify([1, 2]), stableStringify([2, 1]));
			assert.strictEqual(stableStringify(undefined), 'undefined');
		});
	});

	suite('isLastTextBlock', () => {

		test('returns the last thinking part', () => {
			const parts = [
				{ kind: 'thinking', value: 'first' },
				{ kind: 'markdownContent', content: { value: 'text' } },
				{ kind: 'thinking', value: 'last thinking' },
			];
			assert.strictEqual(isLastTextBlock(parts), 'last thinking');
		});

		test('returns the last markdown part', () => {
			const parts = [
				{ kind: 'thinking', value: 'thinking' },
				{ kind: 'toolInvocation', toolId: 'x' },
				{ kind: 'markdownContent', content: { value: 'last markdown' } },
			];
			assert.strictEqual(isLastTextBlock(parts), 'last markdown');
		});

		test('returns empty string when no text parts', () => {
			const parts = [
				{ kind: 'toolInvocation', toolId: 'x' },
			];
			assert.strictEqual(isLastTextBlock(parts), '');
		});

		test('returns empty string for empty parts array', () => {
			assert.strictEqual(isLastTextBlock([]), '');
		});
	});
});
