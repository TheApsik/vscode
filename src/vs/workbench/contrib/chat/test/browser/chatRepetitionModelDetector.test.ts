/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../base/test/common/utils.js';
import { isSameToolCall, isLastTextBlock } from '../../browser/chatRepetitionModelDetector.js';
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

		test('returns false for same toolId with no toolSpecificData but different messages', () => {
			const a = { toolId: 'readFile', invocationMessage: 'Reading foo.ts', toolSpecificData: undefined } as IChatToolInvocation;
			const b = { toolId: 'readFile', invocationMessage: 'Reading bar.ts', toolSpecificData: undefined } as IChatToolInvocation;
			assert.strictEqual(isSameToolCall(a, b), false);
		});

		test('returns true for same toolId with no toolSpecificData and same message', () => {
			const a = { toolId: 'readFile', invocationMessage: 'Reading foo.ts', toolSpecificData: undefined } as IChatToolInvocation;
			const b = { toolId: 'readFile', invocationMessage: 'Reading foo.ts', toolSpecificData: undefined } as IChatToolInvocation;
			assert.strictEqual(isSameToolCall(a, b), true);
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

		test('falls back to JSON comparison for other tool data kinds', () => {
			const data = (query: string) => ({ kind: 'searchTool', query } as unknown as IChatToolInvocation['toolSpecificData']);
			const a = makeInvocation('search', data('foo'));
			const b = makeInvocation('search', data('foo'));
			const c = makeInvocation('search', data('bar'));
			assert.strictEqual(isSameToolCall(a, b), true);
			assert.strictEqual(isSameToolCall(a, c), false);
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
