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
import { findRepeatingTail, MIN_REPETITION_COUNT } from './widget/chatContentParts/chatRepetitionMonitor.js';
import { IChatRepetitionWarningService } from './chatRepetitionWarningService.js';

/**
 * Stable JSON stringify: object keys sorted recursively so parameter
 * equality does not depend on the order the model emitted properties in.
 * Volatile fields (timestamps, ids) are the caller's responsibility.
 */
export function stableStringify(value: unknown): string {
	if (value === null || typeof value !== 'object') {
		return JSON.stringify(value) ?? 'undefined';
	}
	if (Array.isArray(value)) {
		return `[${value.map(stableStringify).join(',')}]`;
	}
	const entries = Object.keys(value as Record<string, unknown>).sort()
		.filter(key => (value as Record<string, unknown>)[key] !== undefined)
		.map(key => `${JSON.stringify(key)}:${stableStringify((value as Record<string, unknown>)[key])}`);
	return `{${entries.join(',')}}`;
}

/**
 * The actual arguments a tool call was made with, if available: the live
 * invocation's `parameters` (set once streaming completes) or, for
 * `kind: 'input'` data, its `rawInput`.
 */
function getToolCallParameters(invocation: IChatToolInvocation | IChatToolInvocationSerialized): unknown {
	const parameters = (invocation as Partial<IChatToolInvocation>).parameters;
	if (parameters !== undefined) {
		return parameters;
	}
	const data = invocation.toolSpecificData;
	if (data?.kind === 'input') {
		return data.rawInput;
	}
	return undefined;
}

/**
 * Compares two tool invocations for equality: same toolId and same
 * parameters. Exported for testing.
 *
 * The real parameters are compared whenever known. `toolSpecificData` is
 * only a presentation hint and is absent for most tools (it is set only
 * for terminal / input-confirmation calls), so falling back to the
 * invocation message — which while streaming is just the tool's display
 * name, identical for every call of that tool — would flag any sequence
 * of distinct `Read` / `grep` calls as a loop. When the parameters are
 * not yet known for either call, the calls cannot be distinguished and
 * are conservatively treated as different.
 */
export function isSameToolCall(a: IChatToolInvocation | IChatToolInvocationSerialized, b: IChatToolInvocation | IChatToolInvocationSerialized): boolean {
	if (a.toolId !== b.toolId) {
		return false;
	}
	const aParams = getToolCallParameters(a);
	const bParams = getToolCallParameters(b);
	if (aParams !== undefined && bParams !== undefined) {
		return stableStringify(aParams) === stableStringify(bParams);
	}
	const aData = a.toolSpecificData;
	const bData = b.toolSpecificData;
	if (aData && bData) {
		if (aData.kind !== bData.kind) {
			return false;
		}
		// For terminal commands, compare the command line
		if (aData.kind === 'terminal' && bData.kind === 'terminal') {
			return getTerminalCommand(aData) === getTerminalCommand(bData);
		}
		return stableStringify(aData) === stableStringify(bData);
	}
	return false;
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
			// Clear by session, not by the model key alone: content parts may
			// still report stale lengths for the completed response while
			// their `isComplete` flag has not flipped yet (the view model is
			// rebuilt from the response model), and those stale reports would
			// otherwise keep the warning notification up after Stop.
			this._warningService.clearForSession(model.sessionResource);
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
		if (tail.period < MIN_PERIOD_LENGTH || tailLength < minLength || tail.count < MIN_REPETITION_COUNT) {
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
	 * Detects a tool loop: the model repeatedly calling the same tool with
	 * the same parameters back-to-back. Only a *consecutive* run of
	 * identical calls counts — interleaving other tools (e.g. Read, grep,
	 * Read of a different file) is normal investigation, not a loop.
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

		// Length of the trailing run of calls identical to the most recent one.
		// A different call breaks the run, so a single repeat of a tool with
		// different arguments (or separated by another tool) never trips it.
		let runLength = 1;
		for (let i = recentCalls.length - 2; i >= 0 && runLength < threshold; i--) {
			if (!isSameToolCall(mostRecent, recentCalls[i])) {
				break;
			}
			runLength++;
		}

		if (runLength >= threshold) {
			this._toolCallHistory.set(sessionKey, recentCalls);
			this._logService.debug(`[ChatRepetitionModelDetector] Tool repetition detected in session ${sessionKey}: tool "${mostRecent.toolId}" called ${runLength} times consecutively with same parameters${model.parentSessionResource ? `, parent=${model.parentSessionResource.toString()}` : ''}`);
			this._warningService.setLength(model, runLength, model.sessionResource, model.parentSessionResource, 'tool');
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
