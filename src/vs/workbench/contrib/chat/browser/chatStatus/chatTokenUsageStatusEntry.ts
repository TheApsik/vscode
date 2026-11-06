/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/chatTokenUsage.css';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IWorkbenchContribution } from '../../../../common/contributions.js';
import { IStatusbarEntry, IStatusbarEntryAccessor, IStatusbarService, StatusbarAlignment } from '../../../../services/statusbar/browser/statusbar.js';
import { IChatWidgetService } from '../chat.js';
import { aggregateChatUsage, IChatUsageSummary } from '../../common/chatUsage.js';
import { formatTokenCount } from '../../../../../base/common/numbers.js';
import { IChatModel, IChatResponseModel } from '../../common/model/chatModel.js';
import { $, append, disposableWindowInterval } from '../../../../../base/browser/dom.js';
import { mainWindow } from '../../../../../base/browser/window.js';
import { CancellationToken } from '../../../../../base/common/cancellation.js';
import { IManagedHoverTooltipHTMLElement } from '../../../../../base/browser/ui/hover/hover.js';
import { asCssVariable } from '../../../../../platform/theme/common/colorUtils.js';
import { chartsBlue, chartsForeground, chartsLines } from '../../../../../platform/theme/common/colorRegistry.js';

/**
 * A status bar entry that shows the token usage for the currently focused
 * chat session. The entry is visible when the focused session has at least
 * one response with usage data, or when a response is actively generating
 * (in which case the token count is estimated from the streaming content).
 */
export class ChatTokenUsageStatusEntry extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.chatTokenUsageStatusEntry';

	private entry: IStatusbarEntryAccessor | undefined;
	private readonly modelListener = this._register(new MutableDisposable());
	private readonly responseListener = this._register(new MutableDisposable());
	private readonly tickTimer = this._register(new MutableDisposable());

	/**
	 * Samples of the output token rate over time for the current response,
	 * used to draw the "tokens per second over time" chart in the tooltip.
	 * Each sample records the wall-clock time and the rate at that moment.
	 */
	private readonly rateHistory: { time: number; rate: number }[] = [];
	private readonly maxRateHistorySamples = 300; // ~5 minutes at 1s sampling

	/** The stats section inside the current tooltip element, if any. */
	private statsContainer: HTMLElement | undefined;
	/** The per-model breakdown section inside the current tooltip element, if any. */
	private modelsContainer: HTMLElement | undefined;
	/** The chart container inside the current tooltip element, if any. */
	private chartContainer: HTMLElement | undefined;
	private readonly tooltipStore = this._register(new DisposableStore());

	/**
	 * The tooltip object, created once and reused across all entry updates.
	 * The status bar compares tooltips by reference, so reusing the same
	 * object avoids tearing down and re-creating the hover widget (and its
	 * chart) on every update while the hover is open.
	 */
	private readonly tooltip: IManagedHoverTooltipHTMLElement;
	/** The latest usage summary and rate, read by the tooltip element factory. */
	private latestSummary: IChatUsageSummary | undefined;
	private latestRate: number | undefined;

	constructor(
		@IChatWidgetService private readonly chatWidgetService: IChatWidgetService,
		@IStatusbarService private readonly statusbarService: IStatusbarService,
	) {
		super();

		this.tooltip = this.createTooltip();
		this.update();
		this._register(this.chatWidgetService.onDidChangeFocusedSession(() => this.update()));
	}

	private update(): void {
		this.modelListener.clear();
		this.responseListener.clear();
		this.tickTimer.clear();
		this.rateHistory.length = 0;
		this.tooltipStore.clear();
		this.statsContainer = undefined;
		this.modelsContainer = undefined;
		this.chartContainer = undefined;
		this.latestSummary = undefined;
		this.latestRate = undefined;

		const model = this.chatWidgetService.lastFocusedWidget?.viewModel?.model;
		if (!model) {
			this.entry?.dispose();
			this.entry = undefined;
			return;
		}

		this.modelListener.value = model.onDidChange(e => {
			if (e.kind === 'addRequest' || e.kind === 'removeRequest' || e.kind === 'addResponse') {
				// The last request or its response may have changed, so
				// re-subscribe to the response's change event to keep
				// tracking usage updates.
				this.responseListener.clear();
				const lastRequest = model.lastRequest;
				if (lastRequest?.response) {
					this.responseListener.value = lastRequest.response.onDidChange(() => this.updateEntry());
				}
			}
			this.updateEntry();
		});

		const lastRequest = model.lastRequest;
		if (lastRequest?.response) {
			this.responseListener.value = lastRequest.response.onDidChange(() => this.updateEntry());
		}

		this.updateEntry();
	}

	private updateEntry(): void {
		const model = this.chatWidgetService.lastFocusedWidget?.viewModel?.model;
		if (!model) {
			this.entry?.dispose();
			this.entry = undefined;
			return;
		}

		const usages = model.getRequests().map(r => r.response?.usage);
		const summary = aggregateChatUsage(usages);
		const rate = this.computeTokensPerSecond(model);

		// Hide the entry when there is neither usage data nor an active
		// generation to estimate from.
		if (!summary && rate === undefined) {
			this.entry?.dispose();
			this.entry = undefined;
			return;
		}

		// While streaming without reported usage, show the estimated output
		// token count; once usage is reported, show the real total.
		const totalTokens = summary
			? summary.inputTokens + summary.outputTokens
			: this.estimateOutputTokens(model.lastRequest?.response) ?? 0;

		// Sample the current rate into the history so the tooltip chart can
		// show how the generation rate changed over time.
		this.sampleRateHistory(model, rate);

		// Keep the latest values so the (reused) tooltip element factory can
		// render up-to-date statistics and the chart.
		this.latestSummary = summary;
		this.latestRate = rate;

		const text = `$(symbol-gauge) ${formatTokenCount(totalTokens)}${rate !== undefined ? ` · ${formatTokensPerSecond(rate)}/s` : ''}`;
		const ariaLabel = localize('chatTokenUsageAria', "Token usage: {0} tokens", formatTokenCount(totalTokens));

		const props: IStatusbarEntry = {
			name: localize('chatTokenUsage', "Token Usage"),
			text,
			ariaLabel,
			tooltip: this.tooltip,
			showInAllWindows: true,
		};

		if (this.entry) {
			this.entry.update(props);
		} else {
			this.entry = this.statusbarService.addEntry(props, 'chat.tokenUsageStatusEntry', StatusbarAlignment.RIGHT, {
				location: { id: 'chat.statusBarEntry', priority: 100.2 },
				alignment: StatusbarAlignment.RIGHT,
			});
		}

		this.updateTickTimer(model);

		// If the tooltip is currently open, keep its statistics in sync with
		// the latest values (the chart is updated separately, once per new
		// sample, from {@link sampleRateHistory}).
		this.updateTooltipStats();
	}

	/**
	 * Records a sample of the current token rate into the rate history,
	 * which is used to draw the "tokens per second over time" chart in the
	 * tooltip. Samples are taken at most once per second while the response
	 * is generating (driven by the tick timer and response change events).
	 */
	private sampleRateHistory(model: IChatModel, rate: number | undefined): void {
		const response = model.lastRequest?.response;
		if (!response || rate === undefined) {
			return;
		}

		const now = Date.now();
		const last = this.rateHistory[this.rateHistory.length - 1];

		// Avoid recording more than one sample per second.
		if (last && now - last.time < 1000) {
			return;
		}

		this.rateHistory.push({ time: now, rate });

		// Cap the history so the chart stays readable and memory bounded.
		if (this.rateHistory.length > this.maxRateHistorySamples) {
			this.rateHistory.splice(0, this.rateHistory.length - this.maxRateHistorySamples);
		}

		// If the tooltip is currently open, update it in place.
		this.updateTooltipChart();
	}

	/**
	 * Computes the output token rate for the last request. While the response
	 * is still generating, the rate is measured against the current time so it
	 * updates every second; once complete, it is the average rate over the
	 * whole generation.
	 *
	 * During streaming, the agent host has not yet reported the final token
	 * count, so we estimate output tokens from the length of the accumulated
	 * markdown content (~4 chars per token). Once the actual count is
	 * available, it takes precedence.
	 */
	private computeTokensPerSecond(model: IChatModel): number | undefined {
		const response = model.lastRequest?.response;
		if (!response) {
			return undefined;
		}

		let outputTokens = response.completionTokenCount;
		if ((outputTokens === undefined || outputTokens <= 0) && !response.isComplete) {
			outputTokens = this.estimateOutputTokens(response);
		}
		if (outputTokens === undefined || outputTokens <= 0) {
			return undefined;
		}

		const start = response.confirmationAdjustedTimestamp.get();
		const end = response.isComplete ? (response.completedAt ?? Date.now()) : Date.now();
		const elapsedMs = Math.max(0, end - start);
		if (elapsedMs <= 0) {
			return undefined;
		}

		return outputTokens / (elapsedMs / 1000);
	}

	/**
	 * Estimates the number of output tokens from the length of the streaming
	 * markdown content. Uses a rough ~4 chars per token ratio, which is a
	 * common approximation for English text. Returns `undefined` when there is
	 * no content yet.
	 */
	private estimateOutputTokens(response: IChatResponseModel | undefined): number | undefined {
		if (!response) {
			return undefined;
		}
		const markdown = response.response.getMarkdown();
		if (!markdown) {
			return undefined;
		}
		const estimated = Math.round(markdown.length / 4);
		return estimated > 0 ? estimated : undefined;
	}

	/**
	 * Keeps a one-second interval running while the last response is still
	 * generating, so the token rate in the status bar updates every second.
	 */
	private updateTickTimer(model: IChatModel): void {
		const response = model.lastRequest?.response;
		const generating = !!response && !response.isComplete;

		if (generating && !this.tickTimer.value) {
			this.tickTimer.value = disposableWindowInterval(mainWindow, () => this.updateEntry(), 1000);
		} else if (!generating) {
			this.tickTimer.clear();
		}
	}

	/**
	 * Creates the tooltip content as an `IManagedHoverTooltipHTMLElement` so
	 * that it can contain a live-updating SVG chart in addition to the
	 * static usage statistics. The object is created once and reused across
	 * all entry updates; the element factory is invoked each time the hover
	 * is shown and reads the latest summary and rate from the class fields.
	 * The chart container is kept in `this.chartContainer` so that the chart
	 * can be updated in place while the hover is open.
	 */
	private createTooltip(): IManagedHoverTooltipHTMLElement {
		return {
			element: (token: CancellationToken) => {
				// Dispose any previous tooltip element and its listeners.
				this.tooltipStore.clear();
				this.statsContainer = undefined;
				this.modelsContainer = undefined;
				this.chartContainer = undefined;

				const element = this.renderTooltipElement();

				// Clean up when the hover is cancelled (e.g. mouse leaves).
				this.tooltipStore.add(token.onCancellationRequested(() => {
					this.tooltipStore.clear();
					this.statsContainer = undefined;
					this.modelsContainer = undefined;
					this.chartContainer = undefined;
				}));

				return element;
			},
			contentOwnsPadding: true,
		};
	}

	/**
	 * Renders the full tooltip element: a header, usage statistics, a
	 * per-model breakdown, and a "tokens per second over time" chart. The
	 * stats, models, and chart sections are kept in class fields so they can
	 * be re-rendered in place while the hover is open.
	 */
	private renderTooltipElement(): HTMLElement {
		const root = $('div.chat-token-usage-tooltip');

		// Header
		append(root, $('div.header', {}, localize('chatTokenUsageTooltip', "Token Usage")));

		// Stats section
		const stats = $('div.stats');
		append(root, stats);
		this.statsContainer = stats;
		this.renderStats(stats);

		// Per-model breakdown
		const models = $('div.models');
		append(root, models);
		this.modelsContainer = models;
		this.renderModels(models);

		// Chart section
		const chartSection = $('div.chart-section');
		append(chartSection, $('div.chart-header', {}, localize('chatTokenUsageRateOverTime', "Tokens per second over time")));
		const chartContainer = $('div.chart-container');
		append(chartSection, chartContainer);
		append(root, chartSection);

		// Keep a reference so the chart can be re-rendered in place while
		// the hover is open.
		this.chartContainer = chartContainer;

		// Render the initial chart.
		this.renderChart(chartContainer);

		return root;
	}

	/**
	 * Renders the usage statistics (total, input, generated, cached, rate)
	 * into the given stats container. Called when the tooltip is first shown
	 * and again on each update while the hover is open.
	 */
	private renderStats(stats: HTMLElement): void {
		stats.textContent = '';

		const summary = this.latestSummary;
		const rate = this.latestRate;

		if (summary) {
			const totalTokens = summary.inputTokens + summary.outputTokens;
			append(stats, this.renderStatRow(localize('chatTokenUsageTotal', "Total"), formatTokenCount(totalTokens)));
			append(stats, this.renderStatRow(localize('chatTokenUsageInput', "Input"), formatTokenCount(summary.inputTokens)));
			append(stats, this.renderStatRow(localize('chatTokenUsageGenerated', "Generated"), formatTokenCount(summary.outputTokens)));

			if (summary.cachedTokens !== undefined) {
				append(stats, this.renderStatRow(localize('chatTokenUsageCached', "Cached"), formatTokenCount(summary.cachedTokens)));
			}
		} else {
			const estimated = this.estimateOutputTokens(this.chatWidgetService.lastFocusedWidget?.viewModel?.model?.lastRequest?.response);
			if (estimated !== undefined) {
				append(stats, this.renderStatRow(localize('chatTokenUsageGenerated', "Generated"), `~${formatTokenCount(estimated)}`));
			}
		}

		if (rate !== undefined) {
			append(stats, this.renderStatRow(localize('chatTokenUsageRate', "Rate"), `${formatTokensPerSecond(rate)}/s`));
		}
	}

	/**
	 * Renders the per-model token breakdown into the given models container.
	 * The section is hidden when there is no per-model data.
	 */
	private renderModels(models: HTMLElement): void {
		models.textContent = '';

		const summary = this.latestSummary;
		if (!summary || summary.models.length === 0) {
			models.style.display = 'none';
			return;
		}

		models.style.display = '';
		append(models, $('div.header', {}, localize('chatTokenUsageModels', "By Model")));
		for (const model of summary.models) {
			const modelTotal = model.inputTokens + model.outputTokens;
			append(models, this.renderStatRow(model.model, formatTokenCount(modelTotal)));
		}
	}

	private renderStatRow(label: string, value: string): HTMLElement {
		const row = $('div.stat-row');
		append(row, $('span.label', {}, label));
		append(row, $('span.value', {}, value));
		return row;
	}

	/**
	 * Re-renders the stats and per-model breakdown inside the current
	 * tooltip element, if one is open. Called from {@link updateEntry} on
	 * every update while the hover is visible, so the statistics stay in
	 * sync with the status bar text (including the switch from estimated to
	 * reported usage when the response completes).
	 */
	private updateTooltipStats(): void {
		if (!this.chartContainer) {
			return;
		}
		if (this.statsContainer) {
			this.renderStats(this.statsContainer);
		}
		if (this.modelsContainer) {
			this.renderModels(this.modelsContainer);
		}
	}

	/**
	 * Re-renders the chart inside the current tooltip element, if one is
	 * open. Called from {@link sampleRateHistory} only when a new rate
	 * sample is recorded (at most once per second), so the chart is not
	 * re-rendered on every streamed chunk.
	 */
	private updateTooltipChart(): void {
		if (!this.chartContainer) {
			return;
		}
		this.renderChart(this.chartContainer);
	}

	/**
	 * Renders an SVG line chart of the token generation rate over time into
	 * the given container. The chart shows the rate (tokens/second) on the
	 * y-axis and elapsed time (seconds) on the x-axis.
	 */
	private renderChart(container: HTMLElement): void {
		// Clear previous chart content.
		container.textContent = '';

		const samples = this.rateHistory;
		if (samples.length < 2) {
			append(container, $('div.chart-no-data', {}, localize('chatTokenUsageNoChartData', "Not enough data yet")));
			return;
		}

		const width = 320;
		const height = 120;
		const margin = { top: 10, right: 10, bottom: 25, left: 40 };
		const innerWidth = width - margin.left - margin.right;
		const innerHeight = height - margin.top - margin.bottom;

		const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
		svg.setAttribute('width', `${width}px`);
		svg.setAttribute('height', `${height}px`);
		svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
		svg.style.display = 'block';
		container.appendChild(svg);

		const g = document.createElementNS('http://www.w3.org/2000/svg', 'g');
		g.setAttribute('transform', `translate(${margin.left},${margin.top})`);
		svg.appendChild(g);

		// Compute scales.
		const startTime = samples[0].time;
		const endTime = samples[samples.length - 1].time;
		const timeSpan = Math.max(1, endTime - startTime);

		const maxRate = Math.max(...samples.map(s => s.rate), 1);
		// Round up to a nice number for the y-axis.
		const yMax = this.niceCeil(maxRate);

		const xScale = (time: number) => ((time - startTime) / timeSpan) * innerWidth;
		const yScale = (rate: number) => innerHeight - (rate / yMax) * innerHeight;

		// Draw axes.
		const xAxisLine = document.createElementNS('http://www.w3.org/2000/svg', 'line');
		xAxisLine.setAttribute('x1', '0');
		xAxisLine.setAttribute('y1', `${innerHeight}`);
		xAxisLine.setAttribute('x2', `${innerWidth}`);
		xAxisLine.setAttribute('y2', `${innerHeight}`);
		xAxisLine.setAttribute('stroke', asCssVariable(chartsLines));
		xAxisLine.setAttribute('stroke-width', '1px');
		g.appendChild(xAxisLine);

		const yAxisLine = document.createElementNS('http://www.w3.org/2000/svg', 'line');
		yAxisLine.setAttribute('x1', '0');
		yAxisLine.setAttribute('y1', '0');
		yAxisLine.setAttribute('x2', '0');
		yAxisLine.setAttribute('y2', `${innerHeight}`);
		yAxisLine.setAttribute('stroke', asCssVariable(chartsLines));
		yAxisLine.setAttribute('stroke-width', '1px');
		g.appendChild(yAxisLine);

		// Y-axis labels and grid lines.
		const yTicks = 4;
		for (let i = 0; i <= yTicks; i++) {
			const value = (yMax / yTicks) * i;
			const y = yScale(value);

			const label = document.createElementNS('http://www.w3.org/2000/svg', 'text');
			label.setAttribute('x', '-4');
			label.setAttribute('y', `${y + 3}`);
			label.setAttribute('text-anchor', 'end');
			label.setAttribute('fill', asCssVariable(chartsForeground));
			label.setAttribute('font-size', '9px');
			label.textContent = formatTokensPerSecond(value);
			g.appendChild(label);

			if (i > 0) {
				const gridLine = document.createElementNS('http://www.w3.org/2000/svg', 'line');
				gridLine.setAttribute('x1', '0');
				gridLine.setAttribute('y1', `${y}`);
				gridLine.setAttribute('x2', `${innerWidth}`);
				gridLine.setAttribute('y2', `${y}`);
				gridLine.setAttribute('stroke', asCssVariable(chartsLines));
				gridLine.setAttribute('stroke-width', '0.5px');
				gridLine.setAttribute('stroke-dasharray', '2,2');
				g.appendChild(gridLine);
			}
		}

		// X-axis labels (start, middle, end in seconds).
		const xLabelCount = 3;
		for (let i = 0; i < xLabelCount; i++) {
			const fraction = i / (xLabelCount - 1);
			const time = startTime + fraction * timeSpan;
			const x = xScale(time);
			const seconds = Math.round((time - startTime) / 1000);

			const label = document.createElementNS('http://www.w3.org/2000/svg', 'text');
			label.setAttribute('x', `${x}`);
			label.setAttribute('y', `${innerHeight + 14}`);
			label.setAttribute('text-anchor', i === 0 ? 'start' : (i === xLabelCount - 1 ? 'end' : 'middle'));
			label.setAttribute('fill', asCssVariable(chartsForeground));
			label.setAttribute('font-size', '9px');
			label.textContent = `${seconds}s`;
			g.appendChild(label);
		}

		// Draw the line.
		const points = samples.map(s => `${xScale(s.time)},${yScale(s.rate)}`).join(' ');
		const polyline = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
		polyline.setAttribute('points', points);
		polyline.setAttribute('fill', 'none');
		polyline.setAttribute('stroke', asCssVariable(chartsBlue));
		polyline.setAttribute('stroke-width', '1.5px');
		polyline.setAttribute('stroke-linejoin', 'round');
		g.appendChild(polyline);

		// Highlight the most recent sample with a single dot.
		const latest = samples[samples.length - 1];
		const dot = document.createElementNS('http://www.w3.org/2000/svg', 'circle');
		dot.setAttribute('cx', `${xScale(latest.time)}`);
		dot.setAttribute('cy', `${yScale(latest.rate)}`);
		dot.setAttribute('r', '2.5');
		dot.setAttribute('fill', asCssVariable(chartsBlue));
		g.appendChild(dot);
	}

	/**
	 * Rounds a value up to a "nice" number for use as a chart axis maximum.
	 */
	private niceCeil(value: number): number {
		if (value <= 0) {
			return 1;
		}
		const exponent = Math.floor(Math.log10(value));
		const fraction = value / Math.pow(10, exponent);
		let niceFraction: number;
		if (fraction <= 1) {
			niceFraction = 1;
		} else if (fraction <= 2) {
			niceFraction = 2;
		} else if (fraction <= 5) {
			niceFraction = 5;
		} else {
			niceFraction = 10;
		}
		return niceFraction * Math.pow(10, exponent);
	}

	override dispose(): void {
		super.dispose();
		this.entry?.dispose();
		this.entry = undefined;
	}
}

function formatTokensPerSecond(rate: number): string {
	if (rate >= 1000) {
		return formatTokenCount(rate);
	}
	if (rate >= 100) {
		return rate.toFixed(0);
	}
	return rate.toFixed(1);
}
