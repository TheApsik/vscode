/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Emitter, type Event } from '../../../../../../base/common/event.js';
import { IJSONSchema, IJSONSchemaMap } from '../../../../../../base/common/jsonSchema.js';
import { Disposable, DisposableStore } from '../../../../../../base/common/lifecycle.js';
import { ThemeIcon } from '../../../../../../base/common/themables.js';
import { localize } from '../../../../../../nls.js';
import { IConfigurationService } from '../../../../../../platform/configuration/common/configuration.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { ChatRequestVariableSet } from '../../attachments/chatVariableEntries.js';
import { IChatProgress, IChatService } from '../../chatService/chatService.js';
import { ChatAgentLocation, ChatConfiguration, ChatModeKind } from '../../constants.js';
import { ILanguageModelsService } from '../../languageModels.js';
import type { ChatModel } from '../../model/chatModel.js';
import { getChatSessionType } from '../../model/chatUri.js';
import { IChatAgentRequest, IChatAgentResult, IChatAgentService, UserSelectedTools } from '../../participants/chatAgents.js';
import { ComputeAutomaticInstructions } from '../../promptSyntax/computeAutomaticInstructions.js';
import { ChatRequestHooks, mergeHooks } from '../../promptSyntax/hookSchema.js';
import { IPromptsService } from '../../promptSyntax/service/promptsService.js';
import {
	CountTokensCallback,
	ILanguageModelToolsService,
	IPreparedToolInvocation,
	IToolData,
	IToolImpl,
	IToolInvocation,
	IToolInvocationPreparationContext,
	IToolResult,
	ToolDataSource,
	ToolProgress,
	VSCodeToolReference,
} from '../languageModelToolsService.js';
import { ManageTodoListToolToolId } from './manageTodoListTool.js';
import { RUN_SUBAGENT_MAX_NESTING_DEPTH, RunSubagentTool } from './runSubagentTool.js';
import { ISubagentRegistryService } from './subagentRegistryService.js';
import { createToolSimpleTextResult } from './toolHelpers.js';

const ResumeSubagentModelDescription = `Send a follow-up task to a subagent that was previously launched with the Run Subagent tool. The subagent retains its full conversation history, so it can build on its prior work.

- Use the \`subAgentInvocationId\` from the result of the original Run Subagent call.
- The subagent keeps its original agent, model, tools, and instructions. Only the new prompt changes.
- You will wait for the subagent's result, just like with Run Subagent.
- The result returned by the subagent is not visible to the user. To show the user the result, send a text message back with a concise summary.
- If the subAgentInvocationId is not found, the subagent may have been from a previous session. In that case, use Run Subagent to start a fresh agent instead.`;

export interface IResumeSubagentToolInputParams {
	subAgentInvocationId: string;
	prompt: string;
	description: string;
}

export class ResumeSubagentTool extends Disposable implements IToolImpl {

	static readonly Id = 'resumeSubagent';

	private readonly _onDidUpdateToolData = this._register(new Emitter<void>());
	readonly onDidUpdateToolData: Event<void> = this._onDidUpdateToolData.event;

	/** Tracks the current subagent nesting depth per session to detect and limit recursion. */
	private readonly _sessionDepth = new Map<string, number>();

	constructor(
		@IChatAgentService private readonly chatAgentService: IChatAgentService,
		@IChatService private readonly chatService: IChatService,
		@ILanguageModelToolsService private readonly languageModelToolsService: ILanguageModelToolsService,
		@ILanguageModelsService private readonly languageModelsService: ILanguageModelsService,
		@ILogService private readonly logService: ILogService,
		@IConfigurationService private readonly configurationService: IConfigurationService,
		@IPromptsService private readonly promptsService: IPromptsService,
		@IInstantiationService private readonly instantiationService: IInstantiationService,
		@ISubagentRegistryService private readonly subagentRegistryService: ISubagentRegistryService,
	) {
		super();
	}

	getToolData(): IToolData {
		const properties: IJSONSchemaMap = {
			subAgentInvocationId: {
				type: 'string',
				description: 'The subAgentInvocationId from the result of a previous Run Subagent call. This identifies which subagent to resume.'
			},
			prompt: {
				type: 'string',
				description: 'A detailed description of the follow-up task for the subagent to perform. The subagent retains its prior conversation context.'
			},
			description: {
				type: 'string',
				description: 'A short (3-5 word) description of the follow-up task'
			}
		};

		const inputSchema: IJSONSchema & { properties: IJSONSchemaMap } = {
			type: 'object',
			properties,
			required: ['subAgentInvocationId', 'prompt', 'description']
		};

		return {
			id: ResumeSubagentTool.Id,
			toolReferenceName: VSCodeToolReference.resumeSubagent,
			icon: ThemeIcon.fromId(Codicon.arrowRight.id),
			displayName: localize('tool.resumeSubagent.displayName', 'Resume Subagent'),
			userDescription: localize('tool.resumeSubagent.userDescription', 'Send a follow-up task to a previously launched subagent, preserving its conversation history.'),
			modelDescription: ResumeSubagentModelDescription,
			source: ToolDataSource.Internal,
			inputSchema
		};
	}

	async invoke(invocation: IToolInvocation, _countTokens: CountTokensCallback, _progress: ToolProgress, token: CancellationToken): Promise<IToolResult> {
		const args = invocation.parameters as IResumeSubagentToolInputParams;

		this.logService.debug(`ResumeSubagentTool: Invoking for subagent ${args.subAgentInvocationId} with prompt: ${args.prompt.substring(0, 100)}...`);

		if (!invocation.context) {
			throw new Error('toolInvocationToken is required for this tool');
		}

		// Look up the registered subagent
		const entry = this.subagentRegistryService.get(args.subAgentInvocationId);
		if (!entry) {
			return createToolSimpleTextResult(`Error: No subagent found with invocation ID '${args.subAgentInvocationId}'. The subagent may have been from a previous session. Use Run Subagent to start a fresh agent instead.`);
		}

		// Get the chat model and request for writing progress
		const model = this.chatService.getSession(invocation.context.sessionResource) as ChatModel | undefined;
		if (!model) {
			throw new Error('Chat model not found for session');
		}

		const request = model.getRequests().at(-1)!;
		let subagentCredits: number | undefined;

		const store = new DisposableStore();

		try {
			// Get the default agent
			const defaultAgent = this.chatAgentService.getDefaultAgent(ChatAgentLocation.Chat, ChatModeKind.Agent);
			if (!defaultAgent) {
				return createToolSimpleTextResult('Error: No default agent available');
			}

			// Use the registered subagent's configuration
			const modeModelId = entry.modeModelId;
			const resolvedModelName = entry.resolvedModelName;
			let modeTools: UserSelectedTools | undefined = { ...entry.tools };
			const modeInstructions = entry.modeInstructions;
			const agentHooks = entry.hooks;

			// Reuse the same subAgentInvocationId so the agent host routes
			// the new turn to the existing subagent chat (resume, not restart).
			const subAgentInvocationId = entry.subAgentInvocationId;

			// Track whether we should collect markdown (after the last tool invocation)
			const markdownParts: string[] = [];

			const progressCallback = (parts: IChatProgress[]) => {
				for (const part of parts) {
					if (part.kind === 'usage') {
						if (typeof part.copilotCredits === 'number' && Number.isFinite(part.copilotCredits) && part.copilotCredits >= 0) {
							subagentCredits = Math.max(subagentCredits ?? 0, part.copilotCredits);
						}
						continue;
					}
					if (part.kind === 'textEdit' || part.kind === 'notebookEdit' || part.kind === 'codeblockUri' || part.kind === 'thinking' || part.kind === 'toolInvocation') {
						if (part.kind === 'codeblockUri') {
							model.acceptResponseProgress(request, { ...part, subAgentInvocationId, isStandalone: true });
						} else {
							model.acceptResponseProgress(request, part);
						}
					} else if (part.kind === 'hook') {
						model.acceptResponseProgress(request, { ...part, subAgentInvocationId });
					} else if (part.kind === 'markdownContent') {
						markdownParts.push(part.content.value);
					}
				}
			};

			// Determine whether the subagent should be allowed to spawn its own subagents.
			const allowInvocationsFromSubagents = this.configurationService.getValue<boolean>(ChatConfiguration.SubagentsAllowInvocationsFromSubagents) ?? false;
			const maxDepth = allowInvocationsFromSubagents ? RUN_SUBAGENT_MAX_NESTING_DEPTH : 0;
			const sessionKey = invocation.context.sessionResource.toString();
			const currentDepth = this._sessionDepth.get(sessionKey) ?? 0;
			const depthAllowed = currentDepth + 1 <= maxDepth;

			if (!modeTools) {
				modeTools = {};
			}

			// Only further-restrict RunSubagentTool: do not re-enable it if it was explicitly disabled.
			const existingRunSubagentEnablement = modeTools[RunSubagentTool.Id];
			if (existingRunSubagentEnablement !== false) {
				modeTools[RunSubagentTool.Id] = depthAllowed;
			}

			modeTools[ManageTodoListToolToolId] = false;
			modeTools.copilot_askQuestions = false;

			const variableSet = new ChatRequestVariableSet();
			if (this.configurationService.getValue<boolean>(ChatConfiguration.CollectInstructionsInExtension) !== true) {
				const computer = this.instantiationService.createInstance(ComputeAutomaticInstructions, ChatModeKind.Agent, modeTools, modeInstructions?.allowedSubagents, getChatSessionType(invocation.context.sessionResource));
				await computer.collect(variableSet, token);
			}

			// Merge the subagent's hooks with global hooks
			let collectedHooks: ChatRequestHooks | undefined;
			try {
				const info = await this.promptsService.getHooks(token);
				collectedHooks = info?.hooks;
			} catch (error) {
				this.logService.warn('[ResumeSubagentTool] Failed to collect hooks:', error);
			}
			if (agentHooks) {
				collectedHooks = mergeHooks(collectedHooks, agentHooks);
			}

			// Build the agent request, reusing the original subAgentInvocationId
			const agentRequest: IChatAgentRequest = {
				sessionResource: invocation.context.sessionResource,
				requestId: invocation.callId ?? `subagent-resume-${Date.now()}`,
				agentId: defaultAgent.id,
				message: args.prompt,
				variables: { variables: variableSet.asArray() },
				location: ChatAgentLocation.Chat,
				subAgentInvocationId: subAgentInvocationId,
				subAgentName: entry.subAgentName,
				userSelectedModelId: modeModelId,
				modelConfiguration: modeModelId ? this.languageModelsService.getModelConfiguration(modeModelId) : undefined,
				userSelectedTools: modeTools,
				modeInstructions,
				parentRequestId: invocation.chatRequestId,
				hooks: collectedHooks,
				hasHooksEnabled: !!collectedHooks && Object.values(collectedHooks).some(arr => arr && arr.length > 0),
			};
			if (invocation.toolSpecificData?.kind === 'subagent') {
				invocation.toolSpecificData.modelConfiguration = agentRequest.modelConfiguration;
			}

			// Subscribe to tool invocations to clear markdown parts when a tool is invoked
			store.add(this.languageModelToolsService.onDidInvokeTool(e => {
				if (e.subagentInvocationId === subAgentInvocationId) {
					markdownParts.length = 0;
				}
			}));

			// Invoke the agent, tracking nesting depth for recursion detection
			this._sessionDepth.set(sessionKey, currentDepth + 1);
			let result: IChatAgentResult | undefined;
			try {
				result = await this.chatAgentService.invokeAgent(
					defaultAgent.id,
					agentRequest,
					progressCallback,
					[],
					token
				);
			} finally {
				const newDepth = (this._sessionDepth.get(sessionKey) ?? 1) - 1;
				if (newDepth <= 0) {
					this._sessionDepth.delete(sessionKey);
				} else {
					this._sessionDepth.set(sessionKey, newDepth);
				}
			}

			// Check for errors
			if (result?.errorDetails) {
				return createToolSimpleTextResult(`Agent error: ${result.errorDetails.message}`);
			}

			const resultText = markdownParts.join('').replace(/^\n*```\n+```\n*/g, '').trim() || 'Agent completed with no output';

			// Store result in toolSpecificData for serialization
			if (invocation.toolSpecificData?.kind === 'subagent') {
				invocation.toolSpecificData.result = resultText;
				invocation.toolSpecificData.modelId = modeModelId;
				invocation.toolSpecificData.modelName = resolvedModelName;
			}

			return {
				content: [{
					kind: 'text',
					value: `${resultText}\n\nsubAgentInvocationId: ${subAgentInvocationId}`
				}],
				toolMetadata: {
					subAgentInvocationId,
					description: args.description,
					agentName: entry.subAgentName,
					modelName: resolvedModelName,
				}
			};

		} catch (error) {
			const errorMessage = `Error resuming subagent: ${error instanceof Error ? error.message : 'Unknown error'}`;
			this.logService.error(errorMessage, error);
			return createToolSimpleTextResult(errorMessage);
		} finally {
			if (subagentCredits !== undefined) {
				request.response?.setSubagentCopilotCredits(invocation.callId, subagentCredits);
				if (invocation.toolSpecificData?.kind === 'subagent') {
					invocation.toolSpecificData.credits = subagentCredits;
				}
			}
			store.dispose();
		}
	}

	async prepareToolInvocation(context: IToolInvocationPreparationContext, _token: CancellationToken): Promise<IPreparedToolInvocation | undefined> {
		const args = context.parameters as IResumeSubagentToolInputParams;
		const entry = this.subagentRegistryService.get(args.subAgentInvocationId);

		if (!entry) {
			return {
				invocationMessage: localize('tool.resumeSubagent.notFound', "Subagent '{0}' not found", args.subAgentInvocationId),
				toolSpecificData: {
					kind: 'subagent',
					description: args.description,
					agentName: undefined,
					prompt: args.prompt,
				},
			};
		}

		const modelConfiguration = entry.modeModelId ? this.languageModelsService.getModelConfiguration(entry.modeModelId) : undefined;

		return {
			invocationMessage: args.description,
			toolSpecificData: {
				kind: 'subagent',
				description: args.description,
				agentName: entry.subAgentName,
				prompt: args.prompt,
				modelId: entry.modeModelId,
				modelName: entry.resolvedModelName,
				...(modelConfiguration ? { modelConfiguration } : {}),
			},
		};
	}
}
