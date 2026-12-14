/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { coalesce } from '../../../../../base/common/arrays.js';
import { raceCancellation, Throttler } from '../../../../../base/common/async.js';
import { CancellationToken, CancellationTokenSource } from '../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { onUnexpectedError } from '../../../../../base/common/errors.js';
import { Emitter } from '../../../../../base/common/event.js';
import { Disposable, DisposableResourceMap, DisposableStore, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { ResourceMap, ResourceSet } from '../../../../../base/common/map.js';
import { equals } from '../../../../../base/common/objects.js';
import { autorun, observableSignalFromEvent } from '../../../../../base/common/observable.js';
import { isEqual } from '../../../../../base/common/resources.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { URI } from '../../../../../base/common/uri.js';
import { IWorkbenchContribution } from '../../../../common/contributions.js';
import { convertLegacyChatSessionTiming, IChatDetail, IChatService, IChatSessionTiming, ResponseModelState } from '../../common/chatService/chatService.js';
import { chatModelToChatDetail } from '../../common/chatService/chatServiceImpl.js';
import { ChatSessionStatus, IChatSessionItem, IChatSessionItemController, IChatSessionItemMetadata, IChatSessionItemsDelta, IChatSessionsService, localChatSessionType } from '../../common/chatSessionsService.js';
import { IChatModel } from '../../common/model/chatModel.js';
import { getChatSessionType } from '../../common/model/chatUri.js';
import { ISubagentRegistryEntry, ISubagentRegistryService } from '../../common/tools/builtinTools/subagentRegistryService.js';
import { getInProgressSessionDescription } from '../chatSessions/chatSessionDescription.js';
import { chatResponseStateToSessionStatus, getSessionStatusForModel } from '../chatSessions/chatSessions.contribution.js';
import { Schemas } from '../../../../../base/common/network.js';

export class LocalAgentsSessionsController extends Disposable implements IChatSessionItemController, IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.localAgentsSessionsController';

	readonly chatSessionType = localChatSessionType;

	readonly _onDidChangeChatSessionItems = this._register(new Emitter<IChatSessionItemsDelta>());
	readonly onDidChangeChatSessionItems = this._onDidChangeChatSessionItems.event;

	private readonly _modelListeners = this._register(new DisposableResourceMap<DisposableStore>());
	private readonly _refreshThrottler = this._register(new Throttler());
	private readonly _refreshCancellation = this._register(new MutableDisposable<CancellationTokenSource>());

	constructor(
		@IChatService private readonly chatService: IChatService,
		@IChatSessionsService private readonly chatSessionsService: IChatSessionsService,
		@ISubagentRegistryService private readonly subagentRegistryService: ISubagentRegistryService,
	) {
		super();

		this._register(this.chatSessionsService.registerChatSessionItemController(this.chatSessionType, this));

		this.registerListeners();
	}

	private _items = new ResourceMap<LocalChatSessionItem>();
	get items(): readonly IChatSessionItem[] {
		return Array.from(this._items.values());
	}

	/** Caller cancellation stops waiting without cancelling the shared refresh. */
	refresh(token: CancellationToken): Promise<void> {
		if (token.isCancellationRequested) {
			return Promise.resolve();
		}

		return raceCancellation(this._refreshThrottler.queue(lifetimeToken => this.doRefresh(lifetimeToken)), token);
	}

	private async doRefresh(token: CancellationToken): Promise<void> {
		const cancellation = this._refreshCancellation.value = new CancellationTokenSource(token);
		let newItems: LocalChatSessionItem[];
		try {
			newItems = await this.provideChatSessionItems(cancellation.token);
		} finally {
			this._refreshCancellation.clear();
		}
		if (cancellation.token.isCancellationRequested) {
			return;
		}

		const newResources = new ResourceSet(newItems.map(i => i.resource));
		const addedOrUpdated: LocalChatSessionItem[] = [];
		const removed: URI[] = [];

		for (const item of newItems) {
			if (!this._items.get(item.resource)?.isEqual(item)) {
				addedOrUpdated.push(item);
			}
		}
		for (const resource of this._items.keys()) {
			if (!newResources.has(resource)) {
				removed.push(resource);
			}
		}

		this._items.clear();
		for (const item of newItems) {
			this._items.set(item.resource, item);
		}

		if (addedOrUpdated.length > 0 || removed.length > 0) {
			this._onDidChangeChatSessionItems.fire({
				...(addedOrUpdated.length > 0 ? { addedOrUpdated } : undefined),
				...(removed.length > 0 ? { removed } : undefined),
			});
		}
	}

	private registerListeners(): void {
		const addModelListeners = async (model: IChatModel) => {
			if (getChatSessionType(model.sessionResource) !== this.chatSessionType) {
				return;
			}

			const modelListeners = new DisposableStore();
			this._modelListeners.set(model.sessionResource, modelListeners);
			await this.refresh(CancellationToken.None);
			if (modelListeners.isDisposed || this.chatService.getSession(model.sessionResource) !== model) {
				return;
			}

			const requestChangeListener = model.lastRequestObs.map(last => last?.response && observableSignalFromEvent('chatSessions.modelRequestChangeListener', last.response.onDidChange));
			const modelChangeListener = observableSignalFromEvent('chatSessions.modelChangeListener', model.onDidChange);
			modelListeners.add(autorun(reader => {
				requestChangeListener.read(reader)?.read(reader);
				modelChangeListener.read(reader);

				this.tryUpdateLiveSessionItem(model, modelListeners).catch(onUnexpectedError);
			}));
		};

		this._register(this.chatService.onDidCreateModel(model => addModelListeners(model).catch(onUnexpectedError)));
		for (const model of this.chatService.chatModels.get()) {
			addModelListeners(model).catch(onUnexpectedError);
		}

		this._register(this.chatService.onDidDisposeSession(e => {
			for (const sessionResource of e.sessionResources) {
				this._modelListeners.deleteAndDispose(sessionResource);
			}

			const localSessionResources = e.sessionResources.filter(resource => getChatSessionType(resource) === this.chatSessionType);
			if (!localSessionResources.length) {
				return;
			}

			// Invalidate snapshots captured before the model was unloaded or its history was deleted.
			this._refreshCancellation.value?.cancel();
			if (e.reason === 'cleared') {
				for (const resource of localSessionResources) {
					this._items.delete(resource);
				}
				this._onDidChangeChatSessionItems.fire({ removed: localSessionResources });
			}
			this.refresh(CancellationToken.None).catch(onUnexpectedError);
		}));

		// When a subagent is spawned with its own session, refresh so it can be
		// attached as a child of its parent session in the session list.
		this._register(this.subagentRegistryService.onDidSpawnSubagent(() => {
			this.refresh(CancellationToken.None).catch(onUnexpectedError);
		}));
	}

	private async tryUpdateLiveSessionItem(model: IChatModel, modelListeners: DisposableStore): Promise<void> {
		// Subagent sessions are only ever shown nested under their parent (via
		// attachSubagentChildren in the refresh path). The live-update path must not
		// add them as top-level items, otherwise a subagent would appear both on the
		// main list and under its parent. Instead, trigger a throttled refresh so the
		// subagent is (re)attached as a child of its parent.
		if (this.isSubagentSession(model.sessionResource)) {
			// Clean up any stale top-level entry for this subagent (e.g. from a previous
			// live-update before the guard was in place, or from a race with the refresh).
			if (this._items.has(model.sessionResource)) {
				this._items.delete(model.sessionResource);
				this._onDidChangeChatSessionItems.fire({ removed: [model.sessionResource] });
			}
			this.refresh(CancellationToken.None).catch(onUnexpectedError);
			return;
		}

		const updated = this.toChatSessionItem(await chatModelToChatDetail(model));
		if (modelListeners.isDisposed || this.chatService.getSession(model.sessionResource) !== model) {
			return;
		}

		if (!updated) {
			// The session no longer qualifies as a list item (e.g. it has no requests
			// yet, or its requests were removed). Drop any stale item we were showing.
			if (this._items.has(model.sessionResource)) {
				this._items.delete(model.sessionResource);
				this._onDidChangeChatSessionItems.fire({ removed: [model.sessionResource] });
			}
			return;
		}

		const existing = this._items.get(updated.resource);
		// Preserve children from the existing item: the live-update path creates a fresh
		// item without children, but the refresh path (attachSubagentChildren) may have
		// already attached subagent children. Without this, a parent's children would be
		// stripped every time the parent model fires onDidChange.
		if (existing?.children && !updated.children) {
			updated.children = existing.children;
		}
		if (existing?.isEqual(updated)) {
			return;
		}

		this._items.set(updated.resource, updated);
		this._onDidChangeChatSessionItems.fire({ addedOrUpdated: [updated] });
	}

	private async provideChatSessionItems(token: CancellationToken): Promise<LocalChatSessionItem[]> {
		const sessions: LocalChatSessionItem[] = [];
		const sessionsByResource = new ResourceSet();

		for (const sessionDetail of await this.chatService.getLiveSessionItems()) {
			const editorSession = this.toChatSessionItem(sessionDetail);
			if (!editorSession) {
				continue;
			}

			sessionsByResource.add(sessionDetail.sessionResource);
			sessions.push(editorSession);
		}

		if (!token.isCancellationRequested) {
			const history = await this.getHistoryItems();
			sessions.push(...history.filter(historyItem => !sessionsByResource.has(historyItem.resource)));
		}

		return this.attachSubagentChildren(sessions);
	}

	/**
	 * Returns true if the given session resource belongs to a subagent (i.e. it is
	 * registered in the subagent registry with a session resource). Subagent sessions
	 * are only ever shown nested under their parent, so the live-update path must not
	 * add them as top-level items.
	 */
	private isSubagentSession(resource: URI): boolean {
		return this.subagentRegistryService.list().some(entry => entry.sessionResource !== undefined && isEqual(entry.sessionResource, resource));
	}

	/**
	 * Pulls subagent sessions out of the top-level list and attaches them as `children`
	 * of their parent session, so the session bar shows them nested like a directory tree.
	 * Subagents are identified via the subagent registry (live) or the persisted
	 * `parentSessionResource` on the session (restart case).
	 */
	private attachSubagentChildren(sessions: LocalChatSessionItem[]): LocalChatSessionItem[] {
		const subagentEntries = this.subagentRegistryService.list().filter(e => e.sessionResource && e.parentSessionResource);
		const hasPersistedParents = sessions.some(s => s.parentSessionResource !== undefined);
		if (subagentEntries.length === 0 && !hasPersistedParents) {
			return sessions;
		}

		const entryByResource = new ResourceMap<ISubagentRegistryEntry>();
		for (const entry of subagentEntries) {
			entryByResource.set(entry.sessionResource!, entry);
		}

		// Pass 1: partition into top-level and subagent items.
		// A session is a subagent if it's in the registry (live) or has a persisted parent link (restart).
		const topLevel: LocalChatSessionItem[] = [];
		const subagentItems: { session: LocalChatSessionItem; parentResource: URI; entry?: ISubagentRegistryEntry }[] = [];
		for (const session of sessions) {
			const entry = entryByResource.get(session.resource);
			if (entry) {
				subagentItems.push({ session, parentResource: entry.parentSessionResource!, entry });
			} else if (session.parentSessionResource) {
				subagentItems.push({ session, parentResource: session.parentSessionResource });
			} else {
				topLevel.push(session);
			}
		}

		// Build a map of every item that will appear in the tree, keyed by resource.
		// This includes top-level sessions AND subagent sessions at any depth, so a
		// subagent whose parent is itself a subagent (a grandchild) can be resolved
		// against its parent regardless of nesting depth. The tree item for a subagent
		// is a fresh child item (live) or the session item itself (persisted/restart);
		// it is registered here — before parents are attached — so deeper descendants
		// can find their parent.
		const itemByResource = new ResourceMap<LocalChatSessionItem>();
		for (const session of topLevel) {
			itemByResource.set(session.resource, session);
		}
		for (const { session, entry } of subagentItems) {
			const treeItem = entry
				? this.toSubagentChildItem(session, entry)
				: (session.iconPath = Codicon.agent, session);
			itemByResource.set(session.resource, treeItem);
		}

		// Pass 2: attach each subagent as a child of its parent, resolved against the
		// full item map so nesting works at any depth.
		const parentToChildren = new ResourceMap<LocalChatSessionItem[]>();
		const attachChild = (parent: LocalChatSessionItem, child: LocalChatSessionItem) => {
			const children = parentToChildren.get(parent.resource) ?? [];
			children.push(child);
			parentToChildren.set(parent.resource, children);
		};
		for (const { session, parentResource } of subagentItems) {
			const treeItem = itemByResource.get(session.resource)!;
			const parent = itemByResource.get(parentResource);
			if (!parent) {
				// Parent not present (e.g. not a local session) — keep the subagent top-level.
				topLevel.push(treeItem);
				continue;
			}
			attachChild(parent, treeItem);
		}

		// Pass 3: for subagents whose session is not present in the list at all (e.g. its
		// model was just disposed and the store index has not been updated yet), create a
		// fallback item so the subagent stays visible under its parent instead of flickering
		// out of the list. In the steady state every subagent is found in `sessions`, so this
		// only bridges the brief dispose → store-update transition window.
		const foundSubagentResources = new ResourceSet(subagentItems.map(({ session }) => session.resource));
		for (const entry of subagentEntries) {
			if (foundSubagentResources.has(entry.sessionResource!)) {
				continue;
			}
			const fallback = this.toFallbackSubagentItem(entry);
			itemByResource.set(entry.sessionResource!, fallback);
			const parent = itemByResource.get(entry.parentSessionResource!);
			if (!parent) {
				topLevel.push(fallback);
				continue;
			}
			attachChild(parent, fallback);
		}

		for (const [resource, children] of parentToChildren) {
			const parent = itemByResource.get(resource);
			if (parent) {
				parent.children = children;
			}
		}

		return topLevel;
	}

	private toSubagentChildItem(session: LocalChatSessionItem, entry: ISubagentRegistryEntry): LocalChatSessionItem {
		const item = new LocalChatSessionItem({
			sessionResource: session.resource,
			title: entry.label ?? entry.subAgentName ?? 'Subagent',
			lastMessageDate: session.timing.lastRequestEnded ?? session.timing.created,
			timing: session.timing,
			isActive: false,
			lastResponseState: ResponseModelState.Complete,
		}, this.chatService.getSession(session.resource));
		item.iconPath = Codicon.agent;
		return item;
	}

	/**
	 * Builds a placeholder child item for a subagent whose session is not currently in the
	 * list (e.g. its model was just disposed and the store index has not been updated yet).
	 * This keeps the subagent visible under its parent during the brief transition window
	 * instead of letting it flicker out of the list.
	 */
	private toFallbackSubagentItem(entry: ISubagentRegistryEntry): LocalChatSessionItem {
		const now = Date.now();
		const item = new LocalChatSessionItem({
			sessionResource: entry.sessionResource!,
			title: entry.label ?? entry.subAgentName ?? 'Subagent',
			lastMessageDate: now,
			timing: { created: now, lastRequestStarted: now, lastRequestEnded: now },
			isActive: false,
			lastResponseState: ResponseModelState.Complete,
		}, this.chatService.getSession(entry.sessionResource!));
		item.iconPath = Codicon.agent;
		return item;
	}

	private async getHistoryItems(): Promise<LocalChatSessionItem[]> {
		try {
			const historyItems = await this.chatService.getHistorySessionItems();

			return coalesce(historyItems.map(history => this.toChatSessionItem(history)));
		} catch (error) {
			return [];
		}
	}

	private toChatSessionItem(chat: IChatDetail): LocalChatSessionItem | undefined {
		const model = this.chatService.getSession(chat.sessionResource);

		if (model) {
			if (!model.hasRequests) {
				return undefined; // ignore sessions without requests
			}
		} else if (chat.isActive) {
			// Sessions that are active but don't have a chat model are ultimately untitled with no requests
			return undefined;
		}

		return new LocalChatSessionItem(chat, model);
	}
}

class LocalChatSessionItem implements IChatSessionItem {
	readonly resource: URI;
	/** Not readonly so subagent children can override the default chat icon with the agent icon. */
	iconPath: ThemeIcon = Codicon.chatSparkle;

	readonly label: string;
	readonly description: string | undefined;
	readonly status: ChatSessionStatus | undefined;
	readonly timing: IChatSessionTiming;
	readonly changes: IChatSessionItem['changes'];
	readonly metadata: IChatSessionItemMetadata | undefined;
	/** Not readonly so subagent children can be attached to a parent item after creation. */
	children?: readonly IChatSessionItem[];
	/** The parent session resource (subagent sessions only). Persisted so the parent link survives window reload. */
	readonly parentSessionResource: URI | undefined;

	constructor(chatDetail: IChatDetail, model: IChatModel | undefined) {
		this.resource = chatDetail.sessionResource;
		this.label = chatDetail.title;
		this.description = model ? getInProgressSessionDescription(model) : undefined;
		this.status = (model && getSessionStatusForModel(model)) ?? chatResponseStateToSessionStatus(chatDetail.lastResponseState);
		this.timing = convertLegacyChatSessionTiming(chatDetail.timing);
		this.changes = chatDetail.stats ? {
			insertions: chatDetail.stats.added,
			deletions: chatDetail.stats.removed,
			files: chatDetail.stats.fileCount,
		} : undefined;
		const workingDirectoryPath = chatDetail.workingDirectory?.scheme === Schemas.file ? chatDetail.workingDirectory.fsPath : undefined;
		this.metadata = workingDirectoryPath ? { workingDirectoryPath: workingDirectoryPath } : undefined;
		this.parentSessionResource = chatDetail.parentSessionResource;
	}

	isEqual(other: LocalChatSessionItem): boolean {
		return isEqual(this.resource, other.resource)
			&& this.label === other.label
			&& this.description === other.description
			&& this.status === other.status
			&& this.timing.created === other.timing.created
			&& this.timing.lastRequestStarted === other.timing.lastRequestStarted
			&& this.timing.lastRequestEnded === other.timing.lastRequestEnded
			&& equals(this.changes, other.changes)
			&& equals(this.metadata, other.metadata)
			&& (this.children === undefined) === (other.children === undefined);
	}
}
