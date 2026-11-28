import obsidianmd from 'eslint-plugin-obsidianmd';
import globals from 'globals';
import { globalIgnores, defineConfig } from 'eslint/config';

export default defineConfig(
	globalIgnores([
		'node_modules',
		'dist',
		'esbuild.config.mjs',
		'version-bump.mjs',
		'versions.json',
		'main.js',
		'package.json',
		'package-lock.json',
		'tsconfig.json',
	]),
	{
		languageOptions: {
			globals: {
				...globals.browser,
			},
			parserOptions: {
				projectService: {
					allowDefaultProject: ['eslint.config.mts', 'manifest.json'],
				},
				tsconfigRootDir: import.meta.dirname,
				extraFileExtensions: ['.json'],
			},
		},
	},
	...obsidianmd.configs.recommended,
	{
		// main.ts runs the grid bundle, which is stored compressed so Windows Defender
		// does not scan it as script at startup (see loadViewModule); turning it back
		// into code needs the Function constructor. The source is this plugin's own build
		// output embedded in main.js, not external input, so it is as safe as importing it.
		// The obsidianmd rule cannot be disabled with an inline comment, so it is scoped here.
		files: ['src/main.ts'],
		rules: {
			'@typescript-eslint/no-implied-eval': 'off',
			'obsidianmd/rule-custom-message': 'off',
		},
	},
	{
		rules: {
			// Excel and function names such as SUM keep their capitals.
			'obsidianmd/ui/sentence-case': [
				'warn',
				{
					enforceCamelCaseLower: true,
					ignoreRegex: ['\\bExcel\\b', '\\bSUM\\b'],
				},
			],
		},
	},
);
