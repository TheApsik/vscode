/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/chatContextUsageDetails.css';
import * as dom from '../../../../../../base/browser/dom.js';
import { toAction, type IAction } from '../../../../../../base/common/actions.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { autorun, type IObservable } from '../../../../../../base/common/observable.js';
import { localize } from '../../../../../../nls.js';
import { IMenuService, MenuId } from '../../../../../../platform/actions/common/actions.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { WorkbenchButtonBar } from '../../../../../../platform/actions/browser/buttonbar.js';
import { IContextKeyService } from '../../../../../../platform/contextkey/common/contextkey.js';
import { getActionBarActions } from '../../../../../../platform/actions/browser/menuEntryActionViewItem.js';
import { formatCopilotCreditsLabel } from '../../../common/chatService/chatService.js';
import type { IChatWidget } from '../../chat.js';

const $ = dom.$;

const COMPACT_AGENT_HOST_CONVERSATION_ACTION_ID = 'workbench.action.chat.compactAgentHostConversation';

/**
 * Chart palette used to color-code the parts of the context window (tool
 * definitions, tool results, messages, ...). Colors are assigned per
 * breakdown label and stay stable across re-renders.
 */
const USAGE_SEGMENT_COLORS = [
	'--vscode-charts-blue',
	'--vscode-charts-orange',
	'--vscode-charts-green',
	'--vscode-charts-purple',
	'--vscode-charts-yellow',
	'--vscode-charts-red',
] as const;

export interface IChatContextUsagePromptTokenDetail {
	category: string;
	label: string;
	percentageOfPrompt: number;
}

export interface IChatContextUsageData {
	usedTokens: number;
	completionTokens: number;
	totalContextWindow: number;
	percentage: number;
	outputBufferPercentage?: number;
	promptTokenDetails?: readonly IChatContextUsagePromptTokenDetail[];
	sessionCost?: number;
}

/**
 * Detailed widget that shows context usage breakdown.
 * Displayed when the user clicks on the ChatContextUsageIcon.
 */
export class ChatContextUsageDetails extends Disposable {

	readonly domNode: HTMLElement;

	private readonly sessionCostSection: HTMLElement;
	private readonly sessionCostValue: HTMLElement;
	private readonly quotaItem: HTMLElement;
	private readonly percentageLabel: HTMLElement;
	private readonly tokenCountLabel: HTMLElement;
	private readonly usageSegmentsContainer: HTMLElement;
	private readonly outputBufferFill: HTMLElement;
	private readonly outputBufferLegend: HTMLElement;
	private readonly tokenDetailsContainer: HTMLElement;
	private readonly warningMessage: HTMLElement;
	private readonly actionsSection: HTMLElement;

	/**
	 * Maps each breakdown label to its palette color. Colors are assigned on
	 * first sight of a label and kept stable so a part of the context keeps
	 * the same color across re-renders and while the breakdown changes.
	 */
	private readonly _usageLabelColors = new Map<string, number>();

	constructor(
		private _chatWidget: IChatWidget | undefined,
		private readonly _dataObservable: IObservable<IChatContextUsageData | undefined>,
		@IInstantiationService private readonly instantiationService: IInstantiationService,
		@IMenuService private readonly menuService: IMenuService,
		@IContextKeyService private readonly contextKeyService: IContextKeyService,
	) {
		super();

		this.domNode = $('.chat-context-usage-details');

		// Top-level header
		const topHeader = this.domNode.appendChild($('div.header'));
		topHeader.textContent = localize('sessionInfo', "Session Info");

		// Session cost section (hidden until cost data is available)
		this.sessionCostSection = this.domNode.appendChild($('.session-cost-section'));
		this.sessionCostSection.style.display = 'none';
		const sessionCostRow = this.sessionCostSection.appendChild($('.session-cost-row'));
		const sessionCostLabel = sessionCostRow.appendChild($('span.session-cost-label'));
		sessionCostLabel.textContent = localize('sessionCost', "Session Cost");
		this.sessionCostValue = sessionCostRow.appendChild($('span.session-cost-value'));

		// Quota indicator — using same structure as ChatStatusDashboard
		this.quotaItem = this.domNode.appendChild($('.quota-indicator'));

		// Context Window header
		const header = this.domNode.insertBefore($('div.header'), this.quotaItem);
		header.textContent = localize('contextWindow', "Context Window");

		// Quota label row with token count + percentage
		const quotaLabel = this.quotaItem.appendChild($('.quota-label'));
		this.tokenCountLabel = quotaLabel.appendChild($('span'));
		this.percentageLabel = quotaLabel.appendChild($('span.quota-value'));

		// Progress bar. The usage part is rendered as one color-coded segment
		// per context breakdown part (tool definitions, tool results,
		// messages, ...) inside `usageSegmentsContainer`.
		const progressBar = this.quotaItem.appendChild($('.quota-bar'));
		this.usageSegmentsContainer = progressBar.appendChild($('.quota-bit.usage-segments'));
		this.outputBufferFill = progressBar.appendChild($('.quota-bit.output-buffer'));

		// Output buffer legend (shown only when outputBuffer is provided)
		this.outputBufferLegend = this.quotaItem.appendChild($('.output-buffer-legend'));
		this.outputBufferLegend.appendChild($('.output-buffer-swatch'));
		const legendLabel = this.outputBufferLegend.appendChild($('span'));
		legendLabel.textContent = localize('outputReserved', "Reserved for response");
		this.outputBufferLegend.style.display = 'none';

		// Token details container (for category breakdown)
		this.tokenDetailsContainer = this.domNode.appendChild($('.token-details-container'));

		// Warning message (shown when usage is high)
		this.warningMessage = this.domNode.appendChild($('div.description'));
		this.warningMessage.textContent = localize('qualityWarning', "Quality may decline as limit nears.");
		this.warningMessage.style.display = 'none';

		// Actions section with button bar
		this.actionsSection = this.domNode.appendChild($('.actions-section'));
		const buttonBarContainer = this.actionsSection.appendChild($('.button-bar-container'));
		const buttonBar = this._register(this.instantiationService.createInstance(WorkbenchButtonBar, buttonBarContainer, {
			buttonConfigProvider: () => ({ isSecondary: true })
		}));

		// Listen to menu changes to show/hide actions section
		const menu = this._register(this.menuService.createMenu(MenuId.ChatContextUsageActions, this.contextKeyService));
		const updateActions = () => {
			const actions = getActionBarActions(menu.getActions({ shouldForwardArgs: true }), () => true);
			const primaryActions = actions.primary.map(action => this.withActionContext(action));
			const secondaryActions = actions.secondary.map(action => this.withActionContext(action));
			buttonBar.update(primaryActions, secondaryActions);
			this.actionsSection.style.display = primaryActions.length > 0 || secondaryActions.length > 0 ? '' : 'none';
		};
		this._register(menu.onDidChange(updateActions));
		updateActions();

		this._register(autorun(reader => {
			const data = this._dataObservable.read(reader);
			// Re-render when the usage data changes; clear the UI when data becomes
			// undefined (e.g. after switching to a session without usage data)
			// instead of keeping stale values from the previous session.
			if (data) {
				this._render(data);
			} else {
				this._clear();
			}
		}));
	}

	setChatWidget(widget: IChatWidget): void {
		this._chatWidget = widget;
	}

	private withActionContext(action: IAction): IAction {
		// Only the workbench-owned compact action can receive the in-memory widget.
		// Extension-contributed commands must stay argument-free because widgets are not serializable across the extension host boundary.
		if (action.id !== COMPACT_AGENT_HOST_CONVERSATION_ACTION_ID) {
			return action;
		}

		return toAction({
			id: action.id,
			label: action.label,
			tooltip: action.tooltip,
			class: action.class,
			enabled: action.enabled,
			checked: action.checked,
			run: () => action.run(this._chatWidget),
		});
	}

	/**
	 * Resets the widget to its initial state when there is no usage data to
	 * show, e.g. after switching to a session that has no context usage.
	 */
	private _clear(): void {
		this.sessionCostSection.style.display = 'none';
		this.tokenCountLabel.textContent = '';
		this.percentageLabel.textContent = '';
		this.usageSegmentsContainer.style.width = '0%';
		dom.clearNode(this.usageSegmentsContainer);
		this.outputBufferFill.style.width = '0';
		this.outputBufferFill.style.display = 'none';
		this.outputBufferLegend.style.display = 'none';
		this.tokenDetailsContainer.style.display = 'none';
		dom.clearNode(this.tokenDetailsContainer);
		this.warningMessage.style.display = 'none';
		this.quotaItem.classList.remove('warning', 'error');
	}

	private _render(data: IChatContextUsageData): void {
		const { percentage, usedTokens, totalContextWindow, outputBufferPercentage, promptTokenDetails, sessionCost } = data;

		// Update session cost — hide section when no cost data is available
		if (typeof sessionCost === 'number' && sessionCost > 0) {
			this.sessionCostValue.textContent = formatCopilotCreditsLabel(sessionCost);
			this.sessionCostSection.style.display = '';
		} else {
			this.sessionCostSection.style.display = 'none';
		}

		// Update token count and percentage — reflects actual usage only
		this.tokenCountLabel.textContent = localize(
			'tokenCount',
			"{0} / {1} tokens",
			ChatContextUsageDetails.formatTokenCount(usedTokens, 1),
			ChatContextUsageDetails.formatTokenCount(totalContextWindow, 0)
		);
		this.percentageLabel.textContent = localize('quotaDisplay', "{0}%", Math.min(100, percentage).toFixed(0));

		// Progress bar: actual usage fill + remaining reserved output fill.
		// The usage fill is rendered as one color-coded segment per context
		// breakdown part (tool definitions, tool results, messages, ...).
		const usageBarWidth = Math.max(0, Math.min(100, percentage));
		this.renderUsageSegments(usageBarWidth, promptTokenDetails);

		if (outputBufferPercentage !== undefined && outputBufferPercentage > 0) {
			// Clamp so the reserve never overflows the bar
			this.outputBufferFill.style.width = `${Math.max(0, Math.min(100 - usageBarWidth, outputBufferPercentage))}%`;
			this.outputBufferFill.style.display = '';
			this.outputBufferLegend.style.display = '';
		} else {
			this.outputBufferFill.style.width = '0';
			this.outputBufferFill.style.display = 'none';
			this.outputBufferLegend.style.display = 'none';
		}

		// Color classes based on actual usage percentage
		this.quotaItem.classList.remove('warning', 'error');
		if (percentage >= 90) {
			this.quotaItem.classList.add('error');
		} else if (percentage >= 75) {
			this.quotaItem.classList.add('warning');
		}

		// Render token details breakdown if available
		this.renderTokenDetails(promptTokenDetails, percentage);

		// Show/hide warning message
		this.warningMessage.style.display = percentage >= 75 ? '' : 'none';
	}

	/**
	 * Formats a token count with K/M abbreviations.
	 * @internal - exported for testing
	 */
	static formatTokenCount(count: number, decimals: number): string {
		// Use M when count is >= 1M, or when K representation would round to 1000K
		const mThreshold = 1000000 - 500 * Math.pow(10, -decimals);

		if (count >= mThreshold) {
			return `${(count / 1000000).toFixed(decimals)}M`;
		} else if (count >= 1000) {
			return `${(count / 1000).toFixed(decimals)}K`;
		}
		return count.toString();
	}

	/**
	 * Returns the palette color for a breakdown label, assigning it on first
	 * sight. Colors stay stable across re-renders so each part of the context
	 * keeps the same color in the usage bar and in the breakdown list.
	 */
	private getUsageLabelColor(label: string): string {
		let colorIndex = this._usageLabelColors.get(label);
		if (colorIndex === undefined) {
			colorIndex = this._usageLabelColors.size;
			this._usageLabelColors.set(label, colorIndex);
		}
		return USAGE_SEGMENT_COLORS[colorIndex % USAGE_SEGMENT_COLORS.length];
	}

	/**
	 * Renders the usage part of the quota bar as one color-coded segment per
	 * breakdown part. Each segment is sized as a share of the total usage and
	 * colored to match the swatch shown next to the part in the breakdown list
	 * below. Without a breakdown the whole fill keeps the default usage color.
	 */
	private renderUsageSegments(usageBarWidth: number, details: readonly IChatContextUsagePromptTokenDetail[] | undefined): void {
		dom.clearNode(this.usageSegmentsContainer);

		if (!details || details.length === 0) {
			// No breakdown: keep a single fill in the default usage color.
			this.usageSegmentsContainer.style.width = `${usageBarWidth}%`;
			this.usageSegmentsContainer.appendChild($('.quota-bit.usage-fill'));
			return;
		}

		// Each breakdown part is a percentage of the prompt. The segments are
		// laid out inside the usage fill, so size the container to the used
		// portion of the window and scale the parts to fill it.
		this.usageSegmentsContainer.style.width = `${usageBarWidth}%`;
		const totalPromptPercentage = details.reduce((sum, detail) => sum + detail.percentageOfPrompt, 0);
		const scale = totalPromptPercentage > 0 ? 100 / totalPromptPercentage : 0;

		for (const detail of details) {
			const segment = this.usageSegmentsContainer.appendChild($('.quota-bit.usage-segment'));
			segment.style.width = `${Math.max(0, detail.percentageOfPrompt * scale)}%`;
			segment.style.backgroundColor = `var(${this.getUsageLabelColor(detail.label)})`;
		}
	}

	/**
	 * Renders the color swatch shown next to a breakdown label, matching the
	 * segment color used in the usage bar.
	 */
	private createUsageColorSwatch(label: string): HTMLElement {
		const swatch = dom.$('span.usage-color-swatch');
		swatch.style.backgroundColor = `var(${this.getUsageLabelColor(label)})`;
		return swatch;
	}

	private renderTokenDetails(details: readonly IChatContextUsagePromptTokenDetail[] | undefined, contextWindowPercentage: number): void {
		// Clear previous content
		dom.clearNode(this.tokenDetailsContainer);

		if (!details || details.length === 0) {
			this.tokenDetailsContainer.style.display = 'none';
			return;
		}

		this.tokenDetailsContainer.style.display = '';

		// Group details by category
		const categoryMap = new Map<string, { label: string; percentageOfPrompt: number }[]>();
		let totalPercentage = 0;

		for (const detail of details) {
			const existing = categoryMap.get(detail.category) || [];
			existing.push({ label: detail.label, percentageOfPrompt: detail.percentageOfPrompt });
			categoryMap.set(detail.category, existing);
			totalPercentage += detail.percentageOfPrompt;
		}

		// Add uncategorized if percentages don't sum to 100%
		if (totalPercentage < 100) {
			const uncategorizedPercentage = 100 - totalPercentage;
			categoryMap.set(localize('uncategorized', "Uncategorized"), [
				{ label: localize('other', "Other"), percentageOfPrompt: uncategorizedPercentage }
			]);
		}

		// Render each category
		for (const [category, items] of categoryMap) {
			// Filter out items with 0% usage
			const visibleItems = items.filter(item => {
				const contextRelativePercentage = (item.percentageOfPrompt / 100) * contextWindowPercentage;
				return contextRelativePercentage >= 0.05; // Show if at least 0.1% when rounded
			});

			if (visibleItems.length === 0) {
				continue;
			}

			const categorySection = this.tokenDetailsContainer.appendChild($('.token-category'));

			// Category header
			const categoryHeader = categorySection.appendChild($('.token-category-header'));
			categoryHeader.textContent = category;

			// Category items
			for (const item of visibleItems) {
				const itemRow = categorySection.appendChild($('.token-detail-item'));

				const itemLabel = itemRow.appendChild($('.token-detail-label'));
				itemLabel.appendChild(this.createUsageColorSwatch(item.label));
				const itemText = itemLabel.appendChild($('span'));
				itemText.textContent = item.label;

				// Calculate percentage relative to context window
				// E.g., if context window is at 10% and item uses 10% of prompt, show 1%
				const contextRelativePercentage = (item.percentageOfPrompt / 100) * contextWindowPercentage;

				const itemValue = itemRow.appendChild($('.token-detail-value'));
				itemValue.textContent = `${contextRelativePercentage.toFixed(1)}%`;
			}
		}
	}

	focus(): void {
		this.domNode.focus();
	}
}
