/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Raw } from '@vscode/prompt-tsx';
import { describe, expect, it } from 'vitest';
import { rawMessageToCAPI } from '../openai';

describe('rawMessageToCAPI video documents', () => {
	it('inserts video/mp4 and video/webm Document parts as video_url parts in order', () => {
		const message: Raw.ChatMessage = {
			role: Raw.ChatRole.User,
			content: [
				{ type: Raw.ChatCompletionContentPartKind.Text, text: 'describe this' },
				{ type: Raw.ChatCompletionContentPartKind.Document, documentData: { data: 'ZmFrZS1tcDQ=', mediaType: 'video/mp4' } },
				{ type: Raw.ChatCompletionContentPartKind.Text, text: 'and this' },
				{ type: Raw.ChatCompletionContentPartKind.Document, documentData: { data: 'ZmFrZS13ZWJt', mediaType: 'video/webm' } },
			],
		};

		expect(rawMessageToCAPI(message)).toEqual({
			role: 'user',
			content: [
				{ type: 'text', text: 'describe this' },
				{ type: 'video_url', video_url: { url: 'data:video/mp4;base64,ZmFrZS1tcDQ=' } },
				{ type: 'text', text: 'and this' },
				{ type: 'video_url', video_url: { url: 'data:video/webm;base64,ZmFrZS13ZWJt' } },
			],
		});
	});

	it('still drops non-video Document parts (e.g. PDF) on the Chat Completions wire', () => {
		const message: Raw.ChatMessage = {
			role: Raw.ChatRole.User,
			content: [
				{ type: Raw.ChatCompletionContentPartKind.Text, text: 'summarize' },
				{ type: Raw.ChatCompletionContentPartKind.Document, documentData: { data: 'JVBERi0xLjQK', mediaType: 'application/pdf' } },
			],
		};

		expect(rawMessageToCAPI(message)).toEqual({
			role: 'user',
			content: 'summarize',
		});
	});
});
