/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { createDecorator } from '../../../../../../platform/instantiation/common/instantiation.js';
import type { IChatRequestModeInstructions } from '../../model/chatModel.js';
import type { UserSelectedTools } from '../../participants/chatAgents.js';
import type { ChatRequestHooks } from '../../promptSyntax/hookSchema.js';

/**
 * The configuration of a subagent that was spawned by the Run Subagent tool.
 * Stored in the registry so that the Resume Subagent tool can reuse it.
 */
export interface ISubagentRegistryEntry {
	readonly subAgentInvocationId: string;
	readonly subAgentName: string | undefined;
	readonly modeInstructions: IChatRequestModeInstructions | undefined;
	readonly modeModelId: string | undefined;
	readonly resolvedModelName: string | undefined;
	readonly tools: UserSelectedTools;
	readonly hooks: ChatRequestHooks | undefined;
}

export interface ISubagentRegistryService {
	readonly _serviceBrand: undefined;
	/** Registers a subagent in the registry. */
	register(entry: ISubagentRegistryEntry): void;
	/** Looks up a subagent by its invocation ID. */
	get(subAgentInvocationId: string): ISubagentRegistryEntry | undefined;
	/** Lists all registered subagents. */
	list(): ISubagentRegistryEntry[];
}

export const ISubagentRegistryService = createDecorator<ISubagentRegistryService>('subagentRegistryService');

export class SubagentRegistryService extends Disposable implements ISubagentRegistryService {
	declare readonly _serviceBrand: undefined;

	private readonly _entries = new Map<string, ISubagentRegistryEntry>();

	register(entry: ISubagentRegistryEntry): void {
		this._entries.set(entry.subAgentInvocationId, entry);
	}

	get(subAgentInvocationId: string): ISubagentRegistryEntry | undefined {
		return this._entries.get(subAgentInvocationId);
	}

	list(): ISubagentRegistryEntry[] {
		return Array.from(this._entries.values());
	}
}
