/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { URI } from '../../../../base/common/uri.js';
import { isEqual } from '../../../../base/common/resources.js';
import { Emitter, Event } from '../../../../base/common/event.js';
import { Disposable } from '../../../../base/common/lifecycle.js';
import { localize } from '../../../../nls.js';
import { IConfigurationService } from '../../../../platform/configuration/common/configuration.js';
import { ICommandService } from '../../../../platform/commands/common/commands.js';
import { ILogService } from '../../../../platform/log/common/log.js';
import { InstantiationType, registerSingleton } from '../../../../platform/instantiation/common/extensions.js';
import { createDecorator } from '../../../../platform/instantiation/common/instantiation.js';
import { IWorkbenchContribution } from '../../../common/contributions.js';
import { ChatConfiguration } from '../common/constants.js';
import { ChatRepetitionWarningRecoverAction, ChatRepetitionWarningStopAction } from './chatRepetitionWarningActions.js';
import { ChatInputNotificationActionKind, ChatInputNotificationSeverity, IChatInputNotificationService } from './widget/input/chatInputNotificationService.js';

/**
 * The strongest repetition currently detected across active monitors, together
 * with the session it belongs to, so that actions (Stop / Try to recovery) can
 * target the repeating response.
 */
export interface IChatRepetitionWarningState {
	/** The number of repeated characters detected, or the number of repeated tool calls. */
	readonly length: number;
	/** The session whose response is repeating. */
	readonly sessionResource: URI;
	/**
	 * The parent session of a subagent that is repeating, when known. The
	 * warning notification is pinned to this session's input (where the user
	 * actually is) rather than the subagent's own session, which may not have
	 * a visible input.
	 */
	readonly parentSessionResource?: URI;
	/** Whether this is a text repetition or a tool call repetition. */
	readonly repetitionType?: 'text' | 'tool';
}

/**
 * Aggregates the detected repetition length across all active repetition
 * monitors. Monitors live inside chat content parts, which are created and
 * destroyed with list virtualization and are constructed with `new` (no DI),
 * so the content parts bridge to this service: they report their monitor's
 * detected length (and the session it belongs to) here and remove it on
 * dispose. The service tracks the maximum across all active monitors and
 * fires when that maximum changes.
 */
export const IChatRepetitionWarningService = createDecorator<IChatRepetitionWarningService>('chatRepetitionWarningService');

export interface IChatRepetitionWarningService {
	readonly _serviceBrand: undefined;
	/** Fires when the strongest detected repetition across active monitors changes. */
	readonly onDidChange: Event<IChatRepetitionWarningState | undefined>;
	/** The strongest detected repetition across all active monitors, or `undefined` when none. */
	readonly maxDetected: IChatRepetitionWarningState | undefined;
	/**
	 * Reports the detected length for a monitor. Passing `undefined` removes
	 * it. `parentSessionResource` is the parent session of a repeating
	 * subagent, when known, and is used to pin the warning notification to the
	 * parent's input. `repetitionType` distinguishes text from tool repetition.
	 */
	setLength(key: object, length: number | undefined, sessionResource: URI, parentSessionResource?: URI, repetitionType?: 'text' | 'tool'): void;
	/**
	 * Drops every reported length for the given session (and its subagents),
	 * regardless of which monitor key reported it. Used when a response
	 * completes: parts may still report stale lengths while their `isComplete`
	 * flag has not yet flipped (the view model is rebuilt from the response
	 * model), so per-key removal is not sufficient.
	 */
	clearForSession(sessionResource: URI): void;
	/** Removes a monitor's reported length. */
	remove(key: object): void;
	/**
	 * Returns `true` when any active monitor reports a repetition for the given
	 * session — either directly (the session's own response is repeating) or
	 * indirectly (a subagent of this session is repeating). The renderer gates
	 * the visual indicator on the response still being incomplete, so only the
	 * actively-repeating response is marked, not completed/failed ones.
	 */
	isSessionRepeating(sessionResource: URI): boolean;
	/**
	 * Marks a session as having been auto-recovered, so the warning notification
	 * is not re-shown (and another recovery is not triggered) while the same
	 * detection is still active. The mark is cleared when the session's
	 * detection is removed (e.g. the response completes or a new request
	 * starts), so a subsequent loop can be auto-recovered again.
	 */
	markAutoRecovered(sessionResource: URI): void;
	/**
	 * Returns `true` when the given session has been auto-recovered and its
	 * detection has not yet cleared.
	 */
	isAutoRecovered(sessionResource: URI): boolean;
}

class ChatRepetitionWarningService extends Disposable implements IChatRepetitionWarningService {
	readonly _serviceBrand: undefined;

	private readonly _lengths = new Map<object, IChatRepetitionWarningState>();
	private readonly _onDidChange = this._register(new Emitter<IChatRepetitionWarningState | undefined>());
	readonly onDidChange = this._onDidChange.event;
	private _maxDetected: IChatRepetitionWarningState | undefined;
	/** Sessions that have been auto-recovered, keyed by session resource string. */
	private readonly _autoRecovered = new Set<string>();

	constructor() {
		super();
	}

	setLength(key: object, length: number | undefined, sessionResource: URI, parentSessionResource?: URI, repetitionType?: 'text' | 'tool'): void {
		if (length === undefined) {
			this.remove(key);
			return;
		}
		this._lengths.set(key, { length, sessionResource, parentSessionResource, repetitionType });
		this._recomputeMax();
	}

	clearForSession(sessionResource: URI): void {
		const toRemove: object[] = [];
		for (const [key, state] of this._lengths) {
			if (isEqual(state.sessionResource, sessionResource) || (state.parentSessionResource && isEqual(state.parentSessionResource, sessionResource))) {
				toRemove.push(key);
			}
		}
		if (toRemove.length === 0) {
			return;
		}
		for (const key of toRemove) {
			this.remove(key);
		}
	}

	remove(key: object): void {
		const state = this._lengths.get(key);
		if (!this._lengths.delete(key)) {
			return;
		}
		// A cleared detection means the loop is over (response completed, a new
		// request started, or the monitor was disposed), so a session that was
		// auto-recovered can be auto-recovered again if it loops later.
		if (state && this._autoRecovered.has(state.sessionResource.toString())) {
			this._autoRecovered.delete(state.sessionResource.toString());
		}
		this._recomputeMax();
	}

	get maxDetected(): IChatRepetitionWarningState | undefined {
		return this._maxDetected;
	}

	isSessionRepeating(sessionResource: URI): boolean {
		for (const state of this._lengths.values()) {
			if (isEqual(state.sessionResource, sessionResource)) {
				return true;
			}
			if (state.parentSessionResource && isEqual(state.parentSessionResource, sessionResource)) {
				return true;
			}
		}
		return false;
	}

	markAutoRecovered(sessionResource: URI): void {
		this._autoRecovered.add(sessionResource.toString());
	}

	isAutoRecovered(sessionResource: URI): boolean {
		return this._autoRecovered.has(sessionResource.toString());
	}

	private _recomputeMax(): void {
		let max: IChatRepetitionWarningState | undefined;
		for (const state of this._lengths.values()) {
			if (max === undefined || state.length > max.length) {
				max = state;
			}
		}
		// Compare by identity as well as by value: a cleared detection for
		// one session must fire even when another session reports the same
		// length, and a re-registered length must fire when the previous
		// max was dropped and re-added.
		if (max === this._maxDetected) {
			return;
		}
		const changed = max?.length !== this._maxDetected?.length
			|| max?.sessionResource.toString() !== this._maxDetected?.sessionResource.toString()
			|| (max?.parentSessionResource?.toString() ?? '') !== (this._maxDetected?.parentSessionResource?.toString() ?? '')
			|| max?.repetitionType !== this._maxDetected?.repetitionType;
		this._maxDetected = max;
		if (changed) {
			this._onDidChange.fire(max);
		}
	}
}

registerSingleton(IChatRepetitionWarningService, ChatRepetitionWarningService, InstantiationType.Delayed);

/**
 * Shows a warning notification next to the chat input when a streaming
 * response is detected to be repeating itself, once the detected repetition
 * reaches the configured threshold. The notification uses the warning
 * severity, which renders with an orange border, and dismisses itself when a
 * message is sent.
 */
export class ChatRepetitionWarningNotificationContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.chatRepetitionWarningNotification';

	private static readonly NOTIFICATION_ID = 'chat.repetitionWarning';

	/** The session the currently shown notification targets, so redundant updates can be skipped. */
	private _lastNotified: IChatRepetitionWarningState | undefined;

	constructor(
		@IChatInputNotificationService private readonly _chatInputNotificationService: IChatInputNotificationService,
		@IChatRepetitionWarningService private readonly _repetitionWarningService: IChatRepetitionWarningService,
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@ICommandService private readonly _commandService: ICommandService,
		@ILogService private readonly _logService: ILogService,
	) {
		super();
		this._register(this._repetitionWarningService.onDidChange(() => this._update()));
		this._register(this._configurationService.onDidChangeConfiguration(e => {
			if (e.affectsConfiguration(ChatConfiguration.RepetitionMonitorWarningThreshold) || e.affectsConfiguration(ChatConfiguration.RepetitionMonitorTextAutoRecovery) || e.affectsConfiguration(ChatConfiguration.RepetitionMonitorToolAutoRecovery)) {
				this._update();
			}
		}));
		// When the user dismisses the warning (X button), forget the notification so a
		// subsequent repetition detection shows it again instead of leaving only the
		// DOM highlight without the Stop / Try-to-recovery actions.
		this._register(this._chatInputNotificationService.onDidDismiss(id => {
			if (id === ChatRepetitionWarningNotificationContribution.NOTIFICATION_ID) {
				this._lastNotified = undefined;
				this._update();
			}
		}));
		this._update();
	}

	private _update(): void {
		const maxDetected = this._repetitionWarningService.maxDetected;
		// Tool-call repetition counts occurrences, not characters, so it is gated
		// on its own threshold rather than the text character threshold.
		const toolRepetitionThreshold = this._configurationService.getValue<number>(ChatConfiguration.RepetitionMonitorToolRepetitionThreshold) ?? 3;
		const textThreshold = this._configurationService.getValue<number>(ChatConfiguration.RepetitionMonitorWarningThreshold) ?? 300;
		const threshold = maxDetected?.repetitionType === 'tool' ? toolRepetitionThreshold : textThreshold;
		if (maxDetected !== undefined && maxDetected.length >= threshold) {
			// When auto-recovery is enabled for this kind of loop (text/context or
			// tool), break the loop automatically: stop the request and send a
			// short nudge, the same as the "Try to recovery" action. The session is
			// marked so the same detection does not trigger another recovery while
			// it is still active; the mark clears when the detection clears
			// (response completed or a new request started).
			const autoRecoveryEnabled = maxDetected.repetitionType === 'tool'
				? this._configurationService.getValue<boolean>(ChatConfiguration.RepetitionMonitorToolAutoRecovery)
				: this._configurationService.getValue<boolean>(ChatConfiguration.RepetitionMonitorTextAutoRecovery);
			if (autoRecoveryEnabled
				&& !this._repetitionWarningService.isAutoRecovered(maxDetected.sessionResource)) {
				this._repetitionWarningService.markAutoRecovered(maxDetected.sessionResource);
				const target = maxDetected.parentSessionResource ?? maxDetected.sessionResource;
				this._logService.info('ChatRepetitionWarningNotification: auto-recovering session', maxDetected.sessionResource.toString(), `(length=${maxDetected.length}, threshold=${threshold})`);
				void this._commandService.executeCommand(ChatRepetitionWarningRecoverAction.ID, target);
				return;
			}
			const last = this._lastNotified;
			if (last
				&& last.sessionResource.toString() === maxDetected.sessionResource.toString()
				&& (last.parentSessionResource?.toString() ?? '') === (maxDetected.parentSessionResource?.toString() ?? '')) {
				// The same session is still repeating. The notification content is
				// static, and re-setting it on every streaming update would make the
				// widget tear down and rebuild its buttons mid-click, so the Stop /
				// Try-to-recovery buttons become unclickable while the response
				// streams. It also keeps a user dismissal in place instead of
				// undoing it on the next token.
				return;
			}
			this._lastNotified = maxDetected;
			// When a subagent is repeating, pin the notification to the parent
			// session's input (where the user actually is) rather than the
			// subagent's own session, which may not have a visible input.
			const sessionResources = maxDetected.parentSessionResource
				? [maxDetected.parentSessionResource]
				: undefined;
			const isToolRepetition = maxDetected.repetitionType === 'tool';
			this._logService.info('ChatRepetitionWarningNotification: showing notification for session', maxDetected.sessionResource.toString(), `(length=${maxDetected.length}, threshold=${threshold}, type=${maxDetected.repetitionType ?? 'text'})`);
			this._chatInputNotificationService.setNotification({
				id: ChatRepetitionWarningNotificationContribution.NOTIFICATION_ID,
				severity: ChatInputNotificationSeverity.Warning,
				message: isToolRepetition
					? localize('chat.repetitionWarning.toolMessage', "Repeated tool calls detected in the response.")
					: localize('chat.repetitionWarning.message', "Repeated text detected in the response."),
				description: isToolRepetition
					? localize('chat.repetitionWarning.toolDescription', "The model appears to be calling the same tool repeatedly with identical parameters. This may indicate a loop. You can stop the request or try to recover by sending a corrective message.")
					: localize('chat.repetitionWarning.description', "The model appears to be repeating itself. The response may be stuck in a loop."),
				sessionResources,
				dismissible: true,
				autoDismissOnMessage: true,
				actions: [
					{
						kind: ChatInputNotificationActionKind.Command,
						label: localize('chat.repetitionWarning.stop', "Stop"),
						commandId: ChatRepetitionWarningStopAction.ID,
						commandArgs: [maxDetected.sessionResource],
						primary: true,
					},
					{
						kind: ChatInputNotificationActionKind.Command,
						label: localize('chat.repetitionWarning.recover', "Try to recovery"),
						commandId: ChatRepetitionWarningRecoverAction.ID,
						commandArgs: [maxDetected.parentSessionResource ?? maxDetected.sessionResource],
					},
				],
			});
		} else {
			this._lastNotified = undefined;
			this._chatInputNotificationService.deleteNotification(ChatRepetitionWarningNotificationContribution.NOTIFICATION_ID);
		}
	}
}
