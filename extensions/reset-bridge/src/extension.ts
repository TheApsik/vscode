/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

// Delivers queued follow-up messages from the reset_vscode MCP server
// (vscode-tools/scripts/reset_mcp_server.py) into chat sessions.
//
// The MCP server is an external process and has no supported way to inject a
// message into a chat session, so it appends JSONL entries to
// reset-requests.jsonl in the run/ directory. This extension polls that file
// and dispatches each entry via the public workbench chat commands.
//
// Local sessions (`vscode-chat-session://local/<id>`) have NO
// `openSessionWithPrompt.<type>` command — those per-type commands are only
// registered for extension-contributed session types, and `local` is a
// built-in provider. Local sessions are therefore shown in the Chat view
// (sidebar) via `workbench.action.chat.openSessionInSidebar`. The prompt
// must be sent with `workbench.action.chat.sendPrompt`, which sends to the
// session of the currently open widget. `workbench.action.chat.open` only
// opens a chat widget and accepts the prompt into it; when no widget was
// focused yet, `revealWidget()` creates a NEW session and the message
// lands there instead of in the requested one.
// Contributed types (agent-host-*, copilot-cloud-agent, ...) keep the
// single-call openSessionWithPrompt.<type> path.

import { promises as fs } from 'fs';
import * as path from 'path';
import * as vscode from 'vscode';

interface QueueEntry {
	readonly id: string;
	readonly kind: 'send' | 'new-session' | 'failure';
	readonly target: string;
	readonly message: string;
	readonly requestId?: string;
	readonly ts?: string;
}

const QUEUE_FILENAME = 'reset-requests.jsonl';
const DIAGNOSTIC_LOG_FILENAME = 'reset-diagnostic.log';

/** Append one timestamped JSONL diagnostic line; best-effort, never throws. */
async function diagnosticLog(queueDir: string, event: string, fields: Record<string, unknown> = {}): Promise<void> {
	try {
		await fs.appendFile(path.join(queueDir, DIAGNOSTIC_LOG_FILENAME), JSON.stringify({
			ts: new Date().toISOString(), source: 'reset-bridge', event, ...fields,
		}) + '\n', 'utf8');
	} catch {
		// Diagnostics must never break delivery.
	}
}

/**
 * Whether this window was launched by the reset supervisor. The supervisor
 * sets RESET_LAUNCHED_BY=reset_supervisor on run-code-logged.sh, which is
 * inherited through code.sh -> Electron -> the extension host. A manually
 * launched window has no such marker, so the bridge must NOT dispatch
 * queued chat messages there (that was hijacking the user's chat).
 */
function wasLaunchedByResetSupervisor(): boolean {
	return process.env.RESET_LAUNCHED_BY === 'reset_supervisor';
}

function resolveQueueDir(): string | undefined {
	const configured = vscode.workspace.getConfiguration('resetBridge').get<string>('queueDir');
	if (configured) {
		return configured;
	}
	const folder = vscode.workspace.workspaceFolders?.[0];
	if (!folder) {
		return undefined;
	}
	// The vscode-tools repo is a sibling of the vscode repo.
	return path.join(folder.uri.fsPath, '..', 'vscode-tools', 'run');
}

/** Mirror of getChatSessionType() for vscode-chat-session:// URIs. */
function sessionTypeFromUri(uri: string): string {
	const separator = uri.indexOf('://');
	if (separator !== -1) {
		const scheme = uri.slice(0, separator);
		if (scheme === 'vscode-chat-session') {
			return uri.slice(separator + 3).split('/')[0] || 'local';
		}
		return scheme;
	}
	const colon = uri.indexOf(':');
	return colon !== -1 ? uri.slice(0, colon) : 'local';
}

/** Whether `uri` is a built-in local session (no per-type command exists). */
function isLocalSessionUri(uri: string): boolean {
	return uri.startsWith('vscode-chat-session://local/');
}

async function dispatch(entry: QueueEntry, queueDir: string): Promise<void> {
	const target = entry.target;
	await diagnosticLog(queueDir, 'dispatch_start', { entryId: entry.id, kind: entry.kind, target, message: entry.message, requestId: entry.requestId });
	if (entry.kind === 'new-session') {
		// No resource to open: the command allocates a new session of the
		// requesting session's type. Bare ids are local sessions.
		const type = target.includes('://') ? sessionTypeFromUri(target) : 'local';
		if (type === 'local') {
			// No openNewSessionSidebar.local either: open the plain chat view
			// and submit the launch prompt there.
			await vscode.commands.executeCommand('workbench.action.chat.open', { query: entry.message });
			return;
		}
		await vscode.commands.executeCommand(
			`workbench.action.chat.openNewSessionSidebar.${type}`,
			{ prompt: entry.message }
		);
		return;
	}
	// 'send' and 'failure' both go to the requesting session.
	const resource = vscode.Uri.parse(target);
	if (isLocalSessionUri(target)) {
		// Local sessions: show the session in the Chat view (sidebar) via
		// openSessionInSidebar (opens by URI with ChatViewPaneTarget), then
		// submit the prompt into that session. chat.open must NOT be used
		// here: it reveals a chat widget and submits the query into it, but
		// after a restart no widget is focused, so revealWidget() creates a
		// new session. sendPrompt instead sends to the session of the widget
		// the open just revealed. The wait lets openSession's async widget
		// creation settle; polling would be better, but the extension has
		// no API to observe the active widget.
		await vscode.commands.executeCommand('workbench.action.chat.openSessionInSidebar', resource.toJSON());
		await diagnosticLog(queueDir, 'local_session_opened', { entryId: entry.id, target });
		await new Promise(resolve => setTimeout(resolve, 500));
		await vscode.commands.executeCommand('workbench.action.chat.sendPrompt', entry.message);
		await diagnosticLog(queueDir, 'local_sendPrompt_done', { entryId: entry.id, target });
		return;
	}
	await vscode.commands.executeCommand(
		`workbench.action.chat.openSessionWithPrompt.${sessionTypeFromUri(target)}`,
		{ resource: resource.toJSON(), prompt: entry.message }
	);
	await diagnosticLog(queueDir, 'dispatch_done', { entryId: entry.id, kind: entry.kind, target });
}

async function readEntries(queueFile: string): Promise<QueueEntry[]> {
	let raw: string;
	try {
		raw = await fs.readFile(queueFile, 'utf8');
	} catch {
		return [];
	}
	const entries: QueueEntry[] = [];
	for (const line of raw.split('\n')) {
		if (!line.trim()) {
			continue;
		}
		try {
			const parsed = JSON.parse(line) as QueueEntry;
			if (parsed && typeof parsed.id === 'string' && typeof parsed.message === 'string'
				&& (parsed.kind === 'send' || parsed.kind === 'new-session' || parsed.kind === 'failure')) {
				entries.push(parsed);
			}
		} catch {
			// Skip malformed lines; they are dropped on the next rewrite.
		}
	}
	return entries;
}

async function rewriteRemaining(queueFile: string, remaining: QueueEntry[]): Promise<void> {
	const tmp = `${queueFile}.tmp-${process.pid}`;
	await fs.writeFile(tmp, remaining.map(entry => JSON.stringify(entry)).join('\n') + (remaining.length ? '\n' : ''), 'utf8');
	await fs.rename(tmp, queueFile);
}

async function drainQueue(queueDir: string): Promise<void> {
	const queueFile = path.join(queueDir, QUEUE_FILENAME);
	let entries: QueueEntry[];
	try {
		entries = await readEntries(queueFile);
	} catch {
		return;
	}
	if (entries.length === 0) {
		return;
	}
	// Gate: only a window launched by the reset supervisor may dispatch
	// chat messages. Any other window (manually launched, reset failed) is
	// NOT hijacked: entries are dropped and only the failure case gets a
	// notification. This must be checked before dispatching, on every
	// drain, because the marker is a property of this process, not of the
	// queue.
	if (!wasLaunchedByResetSupervisor()) {
		const failures = entries.filter(entry => entry.kind === 'failure');
		await diagnosticLog(queueDir, 'gate_blocked', { count: entries.length, failures: failures.length });
		if (failures.length > 0) {
			void vscode.window.showWarningMessage(
				'Reset VS Code nie powiódł się (reset_vscode). Wiadomość została zapisana w kolejce; nie została wysłana do czatu, bo to okno nie zostało uruchomione przez narzędzie.'
			);
		}
		await rewriteRemaining(queueFile, []);
		return;
	}
	// Dispatch first, then remove only the entries that succeeded. The old
	// consume-then-dispatch order dropped entries whose command was not
	// registered yet (chat contributions activate lazily), silently losing
	// the follow-up message.
	const remaining: QueueEntry[] = [];
	await diagnosticLog(queueDir, 'drain', { count: entries.length });
	for (const entry of entries) {
		try {
			await dispatch(entry, queueDir);
		} catch (error) {
			console.error(`[reset-bridge] Failed to deliver entry ${entry.id}:`, error);
			await diagnosticLog(queueDir, 'dispatch_error', { entryId: entry.id, kind: entry.kind, target: entry.target, error: String(error) });
			remaining.push(entry);
		}
	}
	await diagnosticLog(queueDir, 'drain_done', { remaining: remaining.length });
	if (remaining.length !== entries.length) {
		await rewriteRemaining(queueFile, remaining);
	}
}

export function activate(context: vscode.ExtensionContext): void {
	const queueDir = resolveQueueDir();
	if (!queueDir) {
		console.warn('[reset-bridge] No workspace folder; queue polling disabled.');
		return;
	}
	const intervalMs = vscode.workspace.getConfiguration('resetBridge').get<number>('pollIntervalMs', 2000);
	void diagnosticLog(queueDir, 'activated', { queueDir, pollIntervalMs: intervalMs, launchedByResetSupervisor: wasLaunchedByResetSupervisor() });
	const timer = setInterval(() => { void drainQueue(queueDir); }, intervalMs);
	context.subscriptions.push({ dispose: () => clearInterval(timer) });
	void drainQueue(queueDir);
}

export function deactivate(): void {
	// The interval is disposed via context.subscriptions.
}
