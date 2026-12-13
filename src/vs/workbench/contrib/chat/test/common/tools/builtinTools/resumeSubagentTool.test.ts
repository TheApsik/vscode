/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { CancellationToken } from '../../../../../../../base/common/cancellation.js';
import { Event } from '../../../../../../../base/common/event.js';
import { MarkdownString } from '../../../../../../../base/common/htmlContent.js';
import { URI } from '../../../../../../../base/common/uri.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { NullLogService } from '../../../../../../../platform/log/common/log.js';
import { TestConfigurationService } from '../../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { ResumeSubagentTool } from '../../../../common/tools/builtinTools/resumeSubagentTool.js';
import { ISubagentRegistryService, ISubagentRegistryEntry, SubagentRegistryService } from '../../../../common/tools/builtinTools/subagentRegistryService.js';
import { MockLanguageModelToolsService } from '../mockLanguageModelToolsService.js';
import { IChatAgentHistoryEntry, IChatAgentRequest, IChatAgentResult, IChatAgentService, UserSelectedTools } from '../../../../common/participants/chatAgents.js';
import { IChatProgress, IChatService } from '../../../../common/chatService/chatService.js';
import { COPILOT_VENDOR_ID, ILanguageModelChatMetadata, ILanguageModelsService } from '../../../../common/languageModels.js';
import { IInstantiationService } from '../../../../../../../platform/instantiation/common/instantiation.js';
import { ICustomAgent, PromptsStorage } from '../../../../common/promptSyntax/service/promptsService.js';
import { Target } from '../../../../common/promptSyntax/promptTypes.js';
import { MockPromptsService } from '../../promptSyntax/service/mockPromptsService.js';
import { ExtensionIdentifier } from '../../../../../../../platform/extensions/common/extensions.js';
import { IToolInvocation, ToolProgress } from '../../../../common/tools/languageModelToolsService.js';
import { IChatModel, IChatRequestModeInstructions } from '../../../../common/model/chatModel.js';
import { ChatConfiguration } from '../../../../common/constants.js';

suite('ResumeSubagentTool', () => {
	const testDisposables = ensureNoDisposablesAreLeakedInTestSuite();

	function createMetadata(name: string, vendor: string = 'TestVendor'): ILanguageModelChatMetadata {
		return {
			extension: new ExtensionIdentifier('test.extension'),
			name,
			id: name.toLowerCase().replace(/\s+/g, '-'),
			vendor,
			version: '1.0',
			family: 'test',
			maxInputTokens: 128000,
			maxOutputTokens: 8192,
			isDefaultForLocation: {},
			capabilities: { toolCalling: true },
			isBYOK: vendor !== COPILOT_VENDOR_ID,
		};
	}

	function createLanguageModelsServiceMock(models = new Map<string, ILanguageModelChatMetadata>()): ILanguageModelsService {
		const service: Partial<ILanguageModelsService> = {
			onDidChangeLanguageModels: Event.None,
			getLanguageModelIds: () => Array.from(models.keys()),
			lookupLanguageModel: modelId => models.get(modelId),
			getModelConfiguration: () => undefined,
		};
		return service as ILanguageModelsService;
	}

	let callIdCounter = 0;
	function createInvokableTool(opts: {
		allowInvocationsFromSubagents: boolean;
		capturedRequests: IChatAgentRequest[];
		capturedProgress?: IChatProgress[];
		currentModeInstructions?: IChatRequestModeInstructions;
		registryEntry?: ISubagentRegistryEntry;
	}) {
		const mockToolsService = testDisposables.add(new MockLanguageModelToolsService());
		const configService = new TestConfigurationService({
			[ChatConfiguration.SubagentsAllowInvocationsFromSubagents]: opts.allowInvocationsFromSubagents,
		});
		const promptsService = new MockPromptsService();

		const mockChatAgentService: Pick<IChatAgentService, 'getDefaultAgent' | 'invokeAgent'> = {
			getDefaultAgent() {
				return { id: 'default-agent' } as IChatAgentService extends { getDefaultAgent(...args: infer _A): infer R } ? NonNullable<R> : never;
			},
			async invokeAgent(_id: string, request: IChatAgentRequest, _progress: (parts: IChatProgress[]) => void, _history: IChatAgentHistoryEntry[], _token: CancellationToken): Promise<IChatAgentResult> {
				opts.capturedRequests.push(request);
				return {};
			},
		};

		const mockChatService: Pick<IChatService, 'getSession'> = {
			getSession() {
				return {
					getRequests: () => [{
						id: 'req-1',
						modeInfo: opts.currentModeInstructions ? {
							kind: undefined,
							isBuiltin: false,
							modeInstructions: opts.currentModeInstructions,
							telemetryModeId: 'custom',
							applyCodeBlockSuggestionId: undefined,
						} : undefined
					}],
					acceptResponseProgress: (_request: object, part: IChatProgress) => { opts.capturedProgress?.push(part); },
				} as unknown as IChatModel;
			},
		};

		const mockInstantiationService: Pick<IInstantiationService, 'createInstance'> = {
			createInstance(..._args: never[]): { collect: () => Promise<void> } {
				return { collect: async () => { } };
			},
		};

		const registryService = testDisposables.add(new SubagentRegistryService());
		if (opts.registryEntry) {
			registryService.register(opts.registryEntry);
		}

		const tool = testDisposables.add(new ResumeSubagentTool(
			mockChatAgentService as IChatAgentService,
			mockChatService as IChatService,
			mockToolsService,
			createLanguageModelsServiceMock(),
			new NullLogService(),
			configService,
			promptsService,
			mockInstantiationService as IInstantiationService,
			registryService,
		));

		return { tool, mockChatAgentService, registryService };
	}

	function createInvocation(sessionUri: URI, subAgentInvocationId: string, userSelectedTools?: UserSelectedTools): IToolInvocation {
		return {
			callId: `call-${++callIdCounter}`,
			toolId: 'resumeSubagent',
			parameters: { subAgentInvocationId, prompt: 'do more work', description: 'follow-up task' },
			context: { sessionResource: sessionUri },
			userSelectedTools: userSelectedTools ?? { resumeSubagent: true },
		} as IToolInvocation;
	}

	const countTokens = async () => 0;
	const noProgress: ToolProgress = { report() { } };

	test('returns error when subagent not found in registry', async () => {
		const { tool } = createInvokableTool({ allowInvocationsFromSubagents: true, capturedRequests: [] });
		const invocation = createInvocation(URI.parse('test://session'), 'nonexistent-id');
		const result = await tool.invoke(invocation, countTokens, noProgress, CancellationToken.None);
		assert.ok(result.content.some(p => p.kind === 'text' && p.value.includes('No subagent found')));
	});

	test('reuses subagent configuration from registry', async () => {
		const capturedRequests: IChatAgentRequest[] = [];
		const registryEntry: ISubagentRegistryEntry = {
			subAgentInvocationId: 'subagent-123',
			subAgentName: 'TestAgent',
			modeInstructions: { content: 'test instructions', toolReferences: [] },
			modeModelId: 'test-model',
			resolvedModelName: 'Test Model',
			tools: { tool1: true, tool2: false },
			hooks: undefined,
		};
		const { tool, mockChatAgentService } = createInvokableTool({
			allowInvocationsFromSubagents: true,
			capturedRequests,
			registryEntry,
		});

		mockChatAgentService.invokeAgent = async (_id, request, progress) => {
			capturedRequests.push(request);
			progress([{ kind: 'markdownContent', content: new MarkdownString('Follow-up completed.') }]);
			return {};
		};

		const invocation = createInvocation(URI.parse('test://session'), 'subagent-123');
		const result = await tool.invoke(invocation, countTokens, noProgress, CancellationToken.None);

		assert.strictEqual(capturedRequests.length, 1);
		const request = capturedRequests[0];
		assert.strictEqual(request.subAgentInvocationId, 'subagent-123');
		assert.strictEqual(request.subAgentName, 'TestAgent');
		assert.strictEqual(request.userSelectedModelId, 'test-model');
		// The tool reuses the registered tools and adds its own restrictions:
		// runSubagent is enabled (nested invocations allowed), manage_todo_list and
		// copilot_askQuestions are always disabled during a subagent invocation.
		assert.deepStrictEqual(request.userSelectedTools, {
			tool1: true,
			tool2: false,
			runSubagent: true,
			manage_todo_list: false,
			copilot_askQuestions: false,
		});
		assert.strictEqual(request.modeInstructions?.content, 'test instructions');
		assert.strictEqual(request.message, 'do more work');
		assert.ok(result.content.some(p => p.kind === 'text' && p.value.includes('Follow-up completed.')));
		// The subAgentInvocationId must be visible to the model in the result content
		assert.ok(result.content.some(p => p.kind === 'text' && p.value.includes('subAgentInvocationId: subagent-123')),
			'subAgentInvocationId should be included in the result content so the model can resume the subagent again');
	});

	test('forwards edits as standalone structured metadata', async () => {
		const capturedProgress: IChatProgress[] = [];
		const registryEntry: ISubagentRegistryEntry = {
			subAgentInvocationId: 'subagent-456',
			subAgentName: undefined,
			modeInstructions: undefined,
			modeModelId: undefined,
			resolvedModelName: undefined,
			tools: {},
			hooks: undefined,
		};
		const { tool, mockChatAgentService } = createInvokableTool({
			allowInvocationsFromSubagents: true,
			capturedRequests: [],
			capturedProgress,
			registryEntry,
		});

		const uri = URI.file('/workspace/edited.ts');
		mockChatAgentService.invokeAgent = async (_id, _request, progress) => {
			progress([{ kind: 'codeblockUri', uri, isEdit: true }]);
			progress([{ kind: 'markdownContent', content: new MarkdownString('Done.') }]);
			return {};
		};

		const invocation = createInvocation(URI.parse('test://session'), 'subagent-456');
		await tool.invoke(invocation, countTokens, noProgress, CancellationToken.None);

		// The codeblockUri is tagged with the registry entry's subAgentInvocationId so the
		// agent host routes the edit to the existing subagent chat (resume, not restart).
		assert.deepStrictEqual(capturedProgress, [{
			kind: 'codeblockUri', uri, isEdit: true, subAgentInvocationId: 'subagent-456', isStandalone: true,
		}]);
	});

	test('disables ManageTodoListTool and copilot_askQuestions during invocation', async () => {
		const capturedRequests: IChatAgentRequest[] = [];
		const registryEntry: ISubagentRegistryEntry = {
			subAgentInvocationId: 'subagent-789',
			subAgentName: undefined,
			modeInstructions: undefined,
			modeModelId: undefined,
			resolvedModelName: undefined,
			tools: {},
			hooks: undefined,
		};
		const { tool, mockChatAgentService } = createInvokableTool({
			allowInvocationsFromSubagents: true,
			capturedRequests,
			registryEntry,
		});

		mockChatAgentService.invokeAgent = async (_id, request, _progress) => {
			capturedRequests.push(request);
			return {};
		};

		const invocation = createInvocation(URI.parse('test://session'), 'subagent-789');
		await tool.invoke(invocation, countTokens, noProgress, CancellationToken.None);

		const request = capturedRequests[0];
		// Nested invocations are allowed, so the subagent may spawn its own subagents.
		assert.strictEqual(request.userSelectedTools?.runSubagent, true);
		// ManageTodoListTool and copilot_askQuestions are always disabled during a subagent invocation.
		assert.strictEqual(request.userSelectedTools?.manage_todo_list, false);
		assert.strictEqual(request.userSelectedTools?.copilot_askQuestions, false);
	});

	test('disables RunSubagentTool for the resumed subagent when nested invocations are not allowed', async () => {
		const capturedRequests: IChatAgentRequest[] = [];
		const registryEntry: ISubagentRegistryEntry = {
			subAgentInvocationId: 'subagent-depth',
			subAgentName: undefined,
			modeInstructions: undefined,
			modeModelId: undefined,
			resolvedModelName: undefined,
			tools: {},
			hooks: undefined,
		};
		const { tool, mockChatAgentService } = createInvokableTool({
			allowInvocationsFromSubagents: false,
			capturedRequests,
			registryEntry,
		});

		mockChatAgentService.invokeAgent = async (_id, request, _progress) => {
			capturedRequests.push(request);
			return {};
		};

		const invocation = createInvocation(URI.parse('test://session'), 'subagent-depth');
		await tool.invoke(invocation, countTokens, noProgress, CancellationToken.None);

		// The subagent is still invoked, but it cannot spawn further subagents.
		assert.strictEqual(capturedRequests.length, 1);
		assert.strictEqual(capturedRequests[0].userSelectedTools?.runSubagent, false);
	});

	test('prepareToolInvocation returns correct toolSpecificData for found subagent', async () => {
		const registryEntry: ISubagentRegistryEntry = {
			subAgentInvocationId: 'subagent-prep',
			subAgentName: 'PrepAgent',
			modeInstructions: undefined,
			modeModelId: 'prep-model',
			resolvedModelName: 'Prep Model',
			tools: { tool1: true },
			hooks: undefined,
		};
		const { tool } = createInvokableTool({
			allowInvocationsFromSubagents: true,
			capturedRequests: [],
			registryEntry,
		});

		const result = await tool.prepareToolInvocation(
			{
				parameters: {
					subAgentInvocationId: 'subagent-prep',
					prompt: 'Test follow-up',
					description: 'Test follow-up task',
				},
				toolCallId: 'test-call-1',
				chatSessionResource: URI.parse('test://session'),
			},
			CancellationToken.None
		);

		assert.ok(result);
		assert.strictEqual(result.invocationMessage, 'Test follow-up task');
		assert.deepStrictEqual(result.toolSpecificData, {
			kind: 'subagent',
			description: 'Test follow-up task',
			agentName: 'PrepAgent',
			prompt: 'Test follow-up',
			modelId: 'prep-model',
			modelName: 'Prep Model',
		});
	});

	test('prepareToolInvocation returns not-found message for unknown subagent', async () => {
		const { tool } = createInvokableTool({
			allowInvocationsFromSubagents: true,
			capturedRequests: [],
		});

		const result = await tool.prepareToolInvocation(
			{
				parameters: {
					subAgentInvocationId: 'unknown-id',
					prompt: 'Test',
					description: 'Test task',
				},
				toolCallId: 'test-call-2',
				chatSessionResource: URI.parse('test://session'),
			},
			CancellationToken.None
		);

		assert.ok(result);
		assert.ok(result.invocationMessage.includes('not found'));
		assert.strictEqual(result.toolSpecificData?.kind, 'subagent');
		assert.strictEqual(result.toolSpecificData?.agentName, undefined);
	});

	test('trims leading empty codeblocks from result', () => {
		const testCases = [
			{ input: '```\n```\nActual content', expected: 'Actual content' },
			{ input: '\n```\n```\nActual content', expected: 'Actual content' },
			{ input: 'No codeblock here', expected: 'No codeblock here' },
			{ input: '```\n```\n', expected: '' },
			{ input: '', expected: '' },
		];

		for (const { input, expected } of testCases) {
			const result = input.replace(/^\n*```\n+```\n*/g, '').trim();
			assert.strictEqual(result, expected, `Failed for input: ${JSON.stringify(input)}`);
		}
	});
});
