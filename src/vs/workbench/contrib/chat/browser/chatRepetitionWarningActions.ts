/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { URI } from '../../../../base/common/uri.js';
import { localize } from '../../../../nls.js';
import { ServicesAccessor } from '../../../../editor/browser/editorExtensions.js';
import { Action2, registerAction2 } from '../../../../platform/actions/common/actions.js';
import { ILogService } from '../../../../platform/log/common/log.js';
import { IChatService } from '../common/chatService/chatService.js';
import { IChatAcceptInputOptions, IChatWidgetService } from './chat.js';
import { CHAT_CATEGORY } from './actions/chatActions.js';
import { IChatRepetitionWarningService } from './chatRepetitionWarningService.js';

/**
 * Short nudge messages used by the "Try to recovery" action. When a response is
 * detected to be stuck in a repetition loop, the action stops the running
 * request and then sends one of these (chosen at random) to break the loop and
 * prompt the model to continue.
 */
const RECOVERY_MESSAGES: readonly string[] = [
	localize('chat.repetitionWarning.recovery.continue', "Continue"),
	localize('chat.repetitionWarning.recovery.looping', "You are looping, continue your work"),
	localize('chat.repetitionWarning.recovery.dontStop', "Don't stop"),
	localize('chat.repetitionWarning.recovery.keepGoing', "Keep going — you are repeating yourself"),
	localize('chat.repetitionWarning.recovery.finish', "Stop repeating and finish the task"),
];

function pickRecoveryMessage(): string {
	return RECOVERY_MESSAGES[Math.floor(Math.random() * RECOVERY_MESSAGES.length)];
}

/**
 * Stops the currently running request for the given session. Works for both
 * top-level responses and subagent sessions (the chat service falls back to
 * cancelling the in-progress subagent request when there is no pending
 * `sendRequest`).
 */
export class ChatRepetitionWarningStopAction extends Action2 {
	static readonly ID = 'workbench.action.chat.repetitionWarning.stop';

	constructor() {
		super({
			id: ChatRepetitionWarningStopAction.ID,
			title: localize('chat.repetitionWarning.stop', "Stop"),
			category: CHAT_CATEGORY,
			f1: false,
		});
	}

	async run(accessor: ServicesAccessor, ...args: unknown[]): Promise<void> {
		const sessionResource = args[0] as URI | undefined;
		const logService = accessor.get(ILogService);
		if (!sessionResource) {
			logService.warn('ChatRepetitionWarningStopAction: no session resource in args, aborting');
			return;
		}
		logService.info('ChatRepetitionWarningStopAction: stopping session', sessionResource.toString());
		const chatService = accessor.get(IChatService);
		await chatService.cancelCurrentRequestForSession(sessionResource, 'repetitionWarning-stop');
		logService.info('ChatRepetitionWarningStopAction: stopped repeating response for session', sessionResource.toString());
	}
}

/**
 * Stops the currently running request for the given session and then sends a
 * short recovery message to break the repetition loop and prompt the model to
 * continue.
 */
export class ChatRepetitionWarningRecoverAction extends Action2 {
	static readonly ID = 'workbench.action.chat.repetitionWarning.recover';

	constructor() {
		super({
			id: ChatRepetitionWarningRecoverAction.ID,
			title: localize('chat.repetitionWarning.recover', "Try to recovery"),
			category: CHAT_CATEGORY,
			f1: false,
		});
	}

	async run(accessor: ServicesAccessor, ...args: unknown[]): Promise<void> {
		const sessionResource = args[0] as URI | undefined;
		const logService = accessor.get(ILogService);
		if (!sessionResource) {
			logService.warn('ChatRepetitionWarningRecoverAction: no session resource in args, aborting');
			return;
		}
		logService.info('ChatRepetitionWarningRecoverAction: recovering session', sessionResource.toString());
		const widgetService = accessor.get(IChatWidgetService);
		const widget = widgetService.getWidgetBySessionResource(sessionResource);
		if (!widget) {
			logService.warn('ChatRepetitionWarningRecoverAction: no widget found for session', sessionResource.toString());
			return;
		}
		const warningService = accessor.get(IChatRepetitionWarningService);

		// Use the exact same mechanism as the widget's "Stop and Send" button:
		// hand the recovery message to the widget with cancelCurrentRequest set.
		// The widget cancels the in-progress request and sends the message through
		// its normal, well-tested path (which handles the provider teardown
		// correctly), so this does not hit "Language model unavailable".
		const message = pickRecoveryMessage();
		const options: IChatAcceptInputOptions = { cancelCurrentRequest: true };
		await widget.acceptInput(message, options);
		// Mark the message so the renderer can highlight it with a yellow border,
		// making it visible that the model was nudged to continue.
		warningService.markRecoveryMessage(sessionResource, message);
		logService.info('ChatRepetitionWarningRecoverAction: sent recovery message for session', sessionResource.toString());
	}
}

registerAction2(ChatRepetitionWarningStopAction);
registerAction2(ChatRepetitionWarningRecoverAction);
