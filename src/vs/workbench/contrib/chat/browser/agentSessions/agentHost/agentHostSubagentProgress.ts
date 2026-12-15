/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Disposable, DisposableMap, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { autorun } from '../../../../../../base/common/observable.js';
import { IChatProgress, IChatToolInvocation, IChatSubagentToolInvocationData } from '../../../common/chatService/chatService.js';

function needsInput(part: IChatProgress): boolean {
	const state = part.kind === 'toolInvocation' ? part.state.get().type : undefined;
	return state === IChatToolInvocation.StateKind.WaitingForConfirmation
		|| state === IChatToolInvocation.StateKind.WaitingForAuthentication
		|| state === IChatToolInvocation.StateKind.WaitingForPostApproval;
}

export function isUnstartedSubagent(part: IChatProgress): boolean {
	if ((part.kind !== 'toolInvocation' && part.kind !== 'toolInvocationSerialized')
		|| part.subAgentInvocationId
		|| part.toolSpecificData?.kind !== 'subagent'
		|| part.toolSpecificData.hasStarted !== false) {
		return false;
	}
	return !needsInput(part);
}

/**
 * Whether a deferred subagent part should be published even though its child
 * never reported a turn start: the observation ended and the child chat
 * settled. Without this the launch pill stays withheld forever when the host
 * dropped the subagent start event.
 */
export function isSettledUnstartedSubagent(part: IChatProgress): boolean {
	if ((part.kind !== 'toolInvocation' && part.kind !== 'toolInvocationSerialized')
		|| part.subAgentInvocationId
		|| part.toolSpecificData?.kind !== 'subagent'
		|| part.toolSpecificData.hasStarted !== false
		|| part.toolSpecificData.isChatAvailable !== false
		|| part.toolSpecificData.isActive !== false) {
		return false;
	}
	return !needsInput(part);
}

/** Publishes subagents when they start or become openable settled chats, without reserving earlier stream positions. */
export class AgentHostSubagentProgress extends Disposable {
	private readonly pending = this._register(new DisposableMap<IChatToolInvocation>());

	constructor(private readonly sink: (parts: IChatProgress[]) => void) {
		super();
	}

	publish(parts: IChatProgress[]): void {
		const ready = parts.filter(part => {
			if (!isUnstartedSubagent(part)) {
				return true;
			}
			if (part.kind === 'toolInvocation' && !this.pending.has(part)) {
				const tracker = new MutableDisposable();
				this.pending.set(part, tracker);
				let published = false;
				tracker.value = autorun(reader => {
					part.state.read(reader);
					const data = part.toolSpecificData as IChatSubagentToolInvocationData | undefined;
					const hasStarted = data?.kind === 'subagent' && data.hasStarted === true;
					const isSettledAndOpenable = data?.kind === 'subagent' && data.hasStarted === undefined && data.isChatAvailable === true && data.isActive === false;
					// A part held while the child is not yet available is published once its
					// observation ends without a start, so it is never deferred forever.
					const settledWithoutStart = isSettledUnstartedSubagent(part);
					if (!published && (hasStarted || isSettledAndOpenable || settledWithoutStart || needsInput(part))) {
						published = true;
						this.sink([part]);
						queueMicrotask(() => this.pending.deleteAndDispose(part));
					}
				});
			}
			return false;
		});
		if (ready.length > 0) {
			this.sink(ready);
		}
	}
}
