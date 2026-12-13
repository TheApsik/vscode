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
import { IChatService, IChatToolInvocation, IChatToolInvocationSerialized } from '../common/chatService/chatService.js';
import { ChatConfiguration } from '../common/constants.js';
import { findRepeatingTail } from './widget/chatContentParts/chatRepetitionMonitor.js';
import { IChatRepetitionWarningService } from './chatRepetitionWarningService.js';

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
			this._warningService.setLength(key, undefined, model.sessionResource, model.parentSessionResource);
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

	/**
	 * Collects the full text of the last part type in a response. The "last
	 * part type" is determined by the last part in the response: if it is a
	 * thinking part, all thinking parts are concatenated; if markdown, all
	 * markdown parts; if a tool invocation, all tool invocation text. This
	 * ensures the detector analyzes the content that is currently being
	 * generated, without any length cap.
	 */
	private _collectStreamingText(response: IChatResponseModel): string {
		const parts = response.response.value;
		if (parts.length === 0) {
			return '';
		}
		const lastPart = parts[parts.length - 1];
		let text = '';
		for (const part of parts) {
			switch (lastPart.kind) {
			case 'thinking':
				if (part.kind === 'thinking') {
					const value = part.value;
					if (typeof value === 'string') {
						text += value;
					} else if (Array.isArray(value)) {
						text += value.join('\n');
					}
				}
				break;
			case 'markdownContent':
				if (part.kind === 'markdownContent') {
					text += part.content.value;
				}
				break;
			case 'toolInvocation':
			case 'toolInvocationSerialized':
				if (part.kind === 'toolInvocation' || part.kind === 'toolInvocationSerialized') {
					text += this._toolInvocationText(part);
				}
				break;
			default:
				// Last part is not a text-bearing type; nothing to analyze.
				return '';
			}
		}
		return text;
	}

	/**
	 * Extracts the text content of a tool invocation part: the invocation
	 * message (or past-tense message) plus the terminal command line when
	 * available.
	 */
	private _toolInvocationText(part: IChatToolInvocation | IChatToolInvocationSerialized): string {
		let text = '';
		const message = part.pastTenseMessage ?? part.invocationMessage;
		if (typeof message === 'string') {
			text = message;
		} else if (message) {
			text = message.value;
		}
		if (part.toolSpecificData?.kind === 'terminal') {
			const cmd = part.toolSpecificData.commandLine;
			if (cmd) {
				text += ': ' + (cmd.forDisplay ?? cmd.userEdited ?? cmd.toolEdited ?? cmd.original);
			}
		}
		return text;
	}
}
