/* global require -- the CommonJS require Obsidian gives main.js, passed on to the grid code */
import {
	Notice,
	Plugin,
	TFolder,
	View,
	WorkspaceLeaf,
	normalizePath,
} from 'obsidian';
import { inflateSync, strFromU8 } from 'fflate';
import packedViewBundle from 'virtual:sheet-view';
import {
	DEFAULT_SETTINGS,
	PluginSettings,
	SettingsTab,
	sanitizeSettings,
} from './settings';
import {
	FALLBACK_SHEET_EXT,
	SHEET_EXT,
	VIEW_TYPE,
	createDefaultModel,
	defaultSheetRtl,
	serializeWorkbook,
} from './model';
import type { SheetView } from './view';

type ViewModule = typeof import('./view');

/**
 * The grid (Handsontable, ExcelJS, the formula engine and src/view.ts) is about 2.4 MB
 * of code. It is stored in main.js deflate-compressed and base64-encoded (see
 * esbuild.config.mjs) so Windows Defender does not scan it as script at startup, and it
 * is only inflated and run when the first sheet opens, so loading the plugin stays fast.
 */
let viewModule: ViewModule | null = null;

function loadViewModule(): ViewModule {
	if (!viewModule) {
		const bytes = Uint8Array.from(atob(packedViewBundle), (c) =>
			c.charCodeAt(0),
		);
		const source = strFromU8(inflateSync(bytes));
		// The grid bundle is a CommonJS module: run it with require/module/exports.
		// `source` is this plugin's own build output embedded in main.js, not external
		// input, so this is as safe as calling the uncompressed bundle directly; it is
		// stored compressed only so Windows Defender does not scan it as script at startup.
		// (The lint rules against Function are turned off for this file in eslint.config.mts.)
		const factory = new Function(
			'require',
			'module',
			'exports',
			source,
		) as (require: unknown, module: { exports: unknown }, exports: unknown) => void;
		const module = { exports: {} };
		factory(require, module, module.exports);
		viewModule = module.exports as ViewModule;
	}
	return viewModule;
}

function asSheetView(view: View | null | undefined): SheetView | null {
	return view?.getViewType() === VIEW_TYPE ? (view as SheetView) : null;
}

export default class RtlSpreadsheetPlugin extends Plugin {
	settings: PluginSettings = { ...DEFAULT_SETTINGS };
	/** The file extension actually registered for spreadsheet files. */
	sheetExt: string = SHEET_EXT;

	async onload(): Promise<void> {
		await this.loadSettings();

		this.registerView(
			VIEW_TYPE,
			(leaf: WorkspaceLeaf) => new (loadViewModule().SheetView)(leaf, this),
		);
		this.registerSheetExtension();

		this.addRibbonIcon('table', 'New spreadsheet', () => {
			void this.createNewSheet();
		});

		this.addCommand({
			id: 'create-new-sheet',
			name: 'Create new spreadsheet',
			callback: () => {
				void this.createNewSheet();
			},
		});

		// "New spreadsheet" next to "New note" and "New canvas" in the file explorer menu.
		this.registerEvent(
			this.app.workspace.on('file-menu', (menu, file) => {
				const folder = file instanceof TFolder ? file : file.parent;
				if (!folder) return;
				menu.addItem((item) =>
					item
						.setTitle('New spreadsheet')
						.setIcon('table')
						.setSection('action-primary')
						.onClick(() => {
							void this.createNewSheet(folder);
						}),
				);
			}),
		);

		this.addSheetCommand('find-in-active-sheet', 'Find in spreadsheet', (view) =>
			view.openFind(),
		);
		this.addSheetCommand('save-active-sheet', 'Save active spreadsheet', (view) => {
			void view.saveNow();
		});
		this.addSheetCommand(
			'export-active-sheet-xlsx',
			'Export active spreadsheet to Excel (.xlsx)',
			(view) => {
				void view.exportToXlsx();
			},
		);

		this.addSettingTab(new SettingsTab(this.app, this));
	}

	/** A command that is only available while a spreadsheet is the active view. */
	private addSheetCommand(
		id: string,
		name: string,
		run: (view: SheetView) => void,
	): void {
		this.addCommand({
			id,
			name,
			checkCallback: (checking) => {
				const view = asSheetView(this.app.workspace.getActiveViewOfType(View));
				if (!view) return false;
				if (!checking) run(view);
				return true;
			},
		});
	}

	/** Every open spreadsheet view (none until the grid code has been loaded). */
	private sheetViews(): SheetView[] {
		if (!viewModule) return [];
		const views: SheetView[] = [];
		for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE)) {
			const view = asSheetView(leaf.view);
			if (view) views.push(view);
		}
		return views;
	}

	/**
	 * registerExtensions throws if the extension is already owned by another
	 * plugin (or by Obsidian). In that case fall back to a unique extension
	 * instead of failing to load the whole plugin.
	 */
	private registerSheetExtension(): void {
		try {
			this.registerExtensions([SHEET_EXT], VIEW_TYPE);
			this.sheetExt = SHEET_EXT;
		} catch (e) {
			console.warn(
				`[Free-Excel] ".${SHEET_EXT}" is already registered, using ".${FALLBACK_SHEET_EXT}"`,
				e,
			);
			try {
				this.registerExtensions([FALLBACK_SHEET_EXT], VIEW_TYPE);
				this.sheetExt = FALLBACK_SHEET_EXT;
				new Notice(
					`Free-Excel: the ".${SHEET_EXT}" extension is used by another plugin. ` +
						`New spreadsheets will use ".${FALLBACK_SHEET_EXT}" instead.`,
					10000,
				);
			} catch (e2) {
				this.reportError(
					'Could not register the spreadsheet file extension',
					e2,
				);
			}
		}
	}

	onunload(): void {
		for (const view of this.sheetViews()) view.destroyGrid();
	}

	async loadSettings(): Promise<void> {
		const stored =
			(await this.loadData()) as Partial<PluginSettings> | null;
		this.settings = sanitizeSettings(stored);
	}

	async saveSettings(): Promise<void> {
		this.settings = sanitizeSettings(this.settings);
		await this.saveData(this.settings);
		for (const view of this.sheetViews()) view.applySettings();
	}

	reportError(message: string, error: unknown): void {
		console.error(`[Free-Excel] ${message}`, error);
		const detail = error instanceof Error ? error.message : String(error);
		new Notice(`${message}: ${detail}`);
	}

	/** Creates a sheet file in `folder`, or where Obsidian puts new notes. */
	async createNewSheet(target?: TFolder): Promise<void> {
		try {
			const active = this.app.workspace.getActiveFile();
			const folder =
				target ??
				this.app.fileManager.getNewFileParent(active?.path ?? '');
			let path = normalizePath(
				`${folder.path}/Untitled sheet.${this.sheetExt}`,
			);
			let n = 1;
			while (this.app.vault.getAbstractFileByPath(path)) {
				path = normalizePath(
					`${folder.path}/Untitled sheet ${n++}.${this.sheetExt}`,
				);
			}
			const file = await this.app.vault.create(
				path,
				serializeWorkbook({
					sheets: [
						createDefaultModel(this.settings, defaultSheetRtl()),
					],
					active: 0,
				}),
			);
			await this.app.workspace.getLeaf(true).openFile(file);
		} catch (e) {
			this.reportError('Could not create spreadsheet', e);
		}
	}
}
