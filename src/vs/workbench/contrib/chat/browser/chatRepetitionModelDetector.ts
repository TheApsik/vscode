/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { autorun } from '../../../../base/common/observable.js';
import { Disposable, DisposableStore } from '../../../../base/common/lifecycle.js';
import { IConfigurationService } from '../../../../platform/configuration/common/configuration.js';
import { ILogService } from '../../../../platform/log/common/log.js';
import { IWorkbenchContribution } from '../../../common/contributions.js';
import { IChatModel, IChatResponseModel } from '../common/model/chatModel.js';
import { IChatService, IChatToolInvocation, IChatToolInvocationSerialized, isLegacyChatTerminalToolInvocationData } from '../common/chatService/chatService.js';
import { ChatConfiguration } from '../common/constants.js';
import { findRepeatingTail } from './widget/chatContentParts/chatRepetitionMonitor.js';
import { IChatRepetitionWarningService } from './chatRepetitionWarningService.js';

/**
 * Compares two tool invocations for equality: same toolId and same
 * serialized parameters. Exported for testing.
 */
export function isSameToolCall(a: IChatToolInvocation | IChatToolInvocationSerialized, b: IChatToolInvocation | IChatToolInvocationSerialized): boolean {
	if (a.toolId !== b.toolId) {
		return false;
	}
	const aData = a.toolSpecificData;
	const bData = b.toolSpecificData;
	// When neither has toolSpecificData, we can't distinguish the calls —
	// fall back to comparing the invocation message (which includes file
	// paths, line ranges, etc.) to avoid false positives.
	if (!aData && !bData) {
		const aMsg = typeof a.invocationMessage === 'string' ? a.invocationMessage : (a.invocationMessage as { value?: string })?.value ?? '';
		const bMsg = typeof b.invocationMessage === 'string' ? b.invocationMessage : (b.invocationMessage as { value?: string })?.value ?? '';
		return aMsg === bMsg;
	}
	if (!aData || !bData) {
		return false;
	}
	if (aData.kind !== bData.kind) {
		return false;
	}
	// For terminal commands, compare the command line
	if (aData.kind === 'terminal' && bData.kind === 'terminal') {
		return getTerminalCommand(aData) === getTerminalCommand(bData);
	}
	// For other tool types, compare the raw data
	return JSON.stringify(aData) === JSON.stringify(bData);
}

function getTerminalCommand(data: IChatToolInvocation['toolSpecificData']): string | undefined {
	if (!data) {
		return undefined;
	}
	if (isLegacyChatTerminalToolInvocationData(data)) {
		return data.command;
	}
	if (data.kind === 'terminal') {
		const cmd = data.commandLine;
		return cmd.forDisplay ?? cmd.userEdited ?? cmd.toolEdited ?? cmd.original;
	}
	return undefined;
}

/**
 * Extracts the text content of the last thinking or markdown block in
 * the given response parts. Tool invocation parts are skipped. Exported
 * for testing.
 */
export function isLastTextBlock(parts: Array<{ kind: string; value?: string | string[]; content?: { value: string } }>): string {
	for (let i = parts.length - 1; i >= 0; i--) {
		const part = parts[i];
		switch (part.kind) {
			case 'thinking': {
				const value = part.value;
				if (typeof value === 'string') {
					return value;
				}
				if (Array.isArray(value)) {
					return value.join('\n');
				}
				return '';
			}
			case 'markdownContent':
				return part.content?.value ?? '';
			default:
				continue;
		}
	}
	return '';
}

/**
 * Minimum length of the repeating unit (period) for a detection to be
 * reported. Filters out short stuttering (e.g. "ababab"). Mirrors the DOM monitor.
 */
const MIN_PERIOD_LENGTH = 8;

/**
 * Model-level repetition detector. Watches every chat session's model
 * (including subagent sessions) and runs the same Z-algorithm tail detection
 * as the DOM-based {@link ChatRepetitionMonitor} on the streaming
 * thinking/markdown text of the session's last response. Reports the detected
 * length through {@link IChatRepetitionWarningService}, which drives the
 * warning notification and its Stop / Try-to-recovery actions.
 *
 * This complements the DOM-based monitor (which highlights repeated segments
 * in the rendered content parts) by catching loops in sessions whose content
 * is not rendered through the standard content parts — most importantly
 * subagent sessions, whose raw thinking is written to their own separate
 * session model and rendered through a different path.
 */
export class ChatRepetitionModelDetectorContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.chatRepetitionModelDetector';

	private readonly _modelDisposables = new Map<IChatModel, DisposableStore>();
	/** Tracks recent tool calls per session for loop detection. Key: session resource string. */
	private readonly _toolCallHistory = new Map<string, Array<IChatToolInvocation | IChatToolInvocationSerialized>>();

	constructor(
		@IChatService private readonly _chatService: IChatService,
		@IChatRepetitionWarningService private readonly _warningService: IChatRepetitionWarningService,
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@ILogService private readonly _logService: ILogService,
	) {
		super();
		this._register(autorun(reader => {
			const models = this._chatService.chatModels.read(reader);
			const seen = new Set<IChatModel>();
			for (const model of models) {
				seen.add(model);
				this._trackModel(model);
			}
			for (const [model, disposables] of this._modelDisposables) {
				if (!seen.has(model)) {
					disposables.dispose();
					this._modelDisposables.delete(model);
				}
			}
		}));
	}

	private _trackModel(model: IChatModel): void {
		if (this._modelDisposables.has(model)) {
			return;
		}
		const store = new DisposableStore();
		this._modelDisposables.set(model, store);
		store.add(model.onDidDispose(() => {
			store.dispose();
			this._modelDisposables.delete(model);
		}));
		// Re-subscribe to the current response whenever the model's request set
		// changes (a new request creates a new response). The response's own
		// change event fires on every streaming content update.
		const responseStore = new DisposableStore();
		store.add(responseStore);
		const rescan = (): void => {
			const response = model.lastRequest?.response;
			if (!response) {
				this._warningService.setLength(model, undefined, model.sessionResource, model.parentSessionResource);
				return;
			}
			this._scanResponse(model, response);
		};
		store.add(model.onDidChange(() => {
			responseStore.clear();
			const response = model.lastRequest?.response;
			if (response) {
				responseStore.add(response.onDidChange(() => rescan()));
			}
			rescan();
		}));
		rescan();
	}

	private _scanResponse(model: IChatModel, response: IChatResponseModel): void {
		const key = model;
		if (!this._configurationService.getValue<boolean>(ChatConfiguration.RepetitionMonitorEnabled)) {
			this._warningService.setLength(key, undefined, model.sessionResource, model.parentSessionResource);
			return;
		}
		if (response.isComplete) {
			this._clearToolHistory(model);
			this._warningService.setLength(key, undefined, model.sessionResource, model.parentSessionResource);
			return;
		}

		// Check for tool call repetition first (higher priority than text repetition).
		if (this._detectToolRepetition(model, response)) {
			return;
		}

		const text = this._collectStreamingText(response);
		if (!text) {
			this._warningService.setLength(key, undefined, model.sessionResource, model.parentSessionResource);
			return;
		}
		const minLength = this._configurationService.getValue<number>(ChatConfiguration.RepetitionMonitorWarningThreshold) ?? 300;
		const tail = findRepeatingTail(text);
		if (!tail) {
			this._warningService.setLength(key, undefined, model.sessionResource, model.parentSessionResource);
			return;
		}
		const tailLength = text.length - tail.start;
		if (tail.period < MIN_PERIOD_LENGTH || tailLength < minLength) {
			this._warningService.setLength(key, undefined, model.sessionResource, model.parentSessionResource);
			return;
		}
		this._logService.debug(`[ChatRepetitionModelDetector] Detected repeating tail in session ${model.sessionResource.toString()} (period=${tail.period}, tailLength=${tailLength}${model.parentSessionResource ? `, parent=${model.parentSessionResource.toString()}` : ''})`);
		this._warningService.setLength(key, tailLength, model.sessionResource, model.parentSessionResource);
	}

	private _clearToolHistory(model: IChatModel): void {
		this._toolCallHistory.delete(model.sessionResource.toString());
	}

	/**
	 * Detects when the model repeatedly calls the same tool with the same
	 * parameters (a tool loop). Tracks the last {@link TOOL_REPETITION_WINDOW}
	 * tool calls; if the most recent tool invocation matches any earlier one in
	 * the window (same toolId + same serialized parameters), it is a loop.
	 *
	 * Returns `true` when a tool loop was detected and the warning service
	 * has been updated, or `false` otherwise.
	 */
	private _detectToolRepetition(model: IChatModel, response: IChatResponseModel): boolean {
		const parts = response.response.value;
		const toolInvocations: Array<IChatToolInvocation | IChatToolInvocationSerialized> = [];
		for (const part of parts) {
			if (part.kind === 'toolInvocation' || part.kind === 'toolInvocationSerialized') {
				toolInvocations.push(part);
			}
		}
		if (toolInvocations.length === 0) {
			return false;
		}

		const sessionKey = model.sessionResource.toString();
		const windowSize = this._configurationService.getValue<number>(ChatConfiguration.RepetitionMonitorToolRepetitionWindow)!;
		const threshold = this._configurationService.getValue<number>(ChatConfiguration.RepetitionMonitorToolRepetitionThreshold)!;
		const recentCalls = toolInvocations.slice(-windowSize);
		const mostRecent = recentCalls[recentCalls.length - 1];

		// Count how many times the most recent tool call matches earlier calls in the window
		let matchCount = 0;
		for (let i = 0; i < recentCalls.length - 1; i++) {
			if (isSameToolCall(mostRecent, recentCalls[i])) {
				matchCount++;
			}
		}

		if (matchCount >= threshold - 1) {
			// threshold - 1 because the most recent call is itself one occurrence;
			// threshold=3 means the tool was called 3 times total (2 matches + the current call)
			this._toolCallHistory.set(sessionKey, recentCalls);
			this._logService.debug(`[ChatRepetitionModelDetector] Tool repetition detected in session ${sessionKey}: tool "${mostRecent.toolId}" called ${matchCount + 1} times with same parameters${model.parentSessionResource ? `, parent=${model.parentSessionResource.toString()}` : ''}`);
			this._warningService.setLength(model, matchCount + 1, model.sessionResource, model.parentSessionResource, 'tool');
			return true;
		}

		// No repetition, but track recent calls for future comparison
		this._toolCallHistory.set(sessionKey, recentCalls);
		return false;
	}

	/**
	 * Collects the text of the *last* thinking or markdown block in the
	 * response. Only the most recent block of each type is used — earlier
	 * blocks are not concatenated. Tool invocation parts are handled
	 * separately by {@link _detectToolRepetition} and are not included here.
	 */
	private _collectStreamingText(response: IChatResponseModel): string {
		return isLastTextBlock(response.response.value as Array<{ kind: string }>);
	}
}
