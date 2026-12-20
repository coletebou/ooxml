import { readFile } from 'node:fs/promises';
import { dirname, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { transform } from 'lightningcss';
import { defineConfig } from 'tsup';

const PACKAGE = dirname(fileURLToPath(import.meta.url));

// Component styles are real .css files imported as text (`import css from './x.css?raw'`), the
// same spelling Vite and Vitest use.
export const rawCss = {
	name: 'raw-css',
	setup(build: { onResolve: Function; onLoad: Function }) {
		build.onResolve({ filter: /\.css\?raw$/ }, (args: { resolveDir: string; path: string }) => {
			const file = resolve(args.resolveDir, args.path.replace(/\?raw$/, ''));
			return {
				// esbuild writes this path into the bundle as a comment, so it is relative: the
				// output then does not depend on (or reveal) where the package was built. Keep the
				// ?raw suffix: tsup's own CSS handling matches paths that end in .css.
				path: `${relative(PACKAGE, file).replaceAll('\\', '/')}?raw`,
				namespace: 'raw-css',
				pluginData: { file },
			};
		});
		build.onLoad(
			{ filter: /.*/, namespace: 'raw-css' },
			async (args: { path: string; pluginData: { file: string } }) => {
				const code = await readFile(args.pluginData.file);
				// OpenTeams ships its shadow-root styles as strings inside the JavaScript package.
				const css = args.path.startsWith('src/teams/')
					? transform({ filename: args.path, code, minify: true }).code
					: code;
				return { contents: `export default ${JSON.stringify(css.toString())};`, loader: 'js' };
			},
		);
	},
};

/**
 * The chart Format pane loads its translations on first use (`chart/format-pane-strings.ts`), which
 * keeps them out of a page that bundles the sources (the suite). This package's `controls` and
 * `chart-format-locales` entries export the whole table (`CHART_FORMAT_STRINGS`) anyway, so here
 * the pane reads it at once (`format-pane-strings-static.ts`): split out, the table would only be
 * gzipped as more, smaller files.
 */
export const chartFormatStringsStatic = {
	name: 'chart-format-strings-static',
	setup(build: { onResolve: Function }) {
		build.onResolve({ filter: /^\.\/format-pane-strings$/ }, (args: { resolveDir: string }) => ({
			path: resolve(args.resolveDir, 'format-pane-strings-static.ts'),
		}));
	},
};

/**
 * The VBA entry (`ooxml-ui/vba`) builds on the controls: its sources import everything from outside
 * `src/vba` through `src/controls` (a test holds them to that), and here that module stays external
 * as `ooxml-ui/controls`. So the VBA bundle shares the controls' modules (one element base, one
 * registry, one dialog queue, one early-properties store) instead of copying them, and bundling it
 * with the other entries would split their shared chunks into more, smaller files. The build checks
 * that every name the bundle imports is one the controls entry exports.
 */
export const vbaSharedControls = {
	name: 'vba-shared-controls',
	setup(build: { onResolve: Function }) {
		build.onResolve({ filter: /^\.\.\// }, (args: { resolveDir: string; path: string }) => {
			const target = relative(PACKAGE, resolve(args.resolveDir, args.path)).replaceAll('\\', '/');
			return target === 'src/controls' ? { path: 'ooxml-ui/controls', external: true } : undefined;
		});
	},
};

/**
 * The small `bindings/angular` and `bindings/element-state` entries take the kit from
 * `ooxml-ui/bindings` instead of sharing chunks with it: built with the other entries, they would
 * split the kit into more files for every framework. `handlers-within` is not in the kit's entry
 * (only Svelte bindings use it), so `element-state` holds it itself.
 */
export const bindingsKitShared = {
	name: 'bindings-kit-shared',
	setup(build: { onResolve: Function }) {
		build.onResolve({ filter: /^\.\// }, (args: { kind: string; path: string }) =>
			args.kind === 'entry-point' || args.path === './handlers-within'
				? undefined
				: { path: 'ooxml-ui/bindings', external: true },
		);
	},
};

/**
 * The binding features (`bindings/<feature>` and its framework subpaths). Built apart from the other
 * entries, they share chunks with each other only, so no existing entry is split or grows for them.
 * What must be one object per page (contexts, the mark of a join) is found through `globalThis` or
 * the element, never through module identity, so the few helpers they copy from the kit are safe.
 */
const bindingFeatures = Object.fromEntries(
	['collaboration', 'defaults', 'assistant'].flatMap((feature) =>
		['index', 'react', 'vue', 'solid'].map((file) => [
			`bindings/${feature}${file === 'index' ? '' : `/${file}`}`,
			`src/bindings/${feature}/${file}.ts`,
		]),
	),
);

const external = [/^ooxml-core(\/|$)/, /^ooxml-ui\/pptx(\/|$)/];

// ESM only: custom elements need a browser (or a DOM) anyway. Declarations come from tsc
// (tsconfig.build.json). The core package stays external: it is a real dependency.
export default defineConfig([
	{
		entry: {
			index: 'src/index.ts',
			theme: 'src/theme.ts',
			icons: 'src/icons.ts',
			controls: 'src/controls.ts',
			'chart-format-locales': 'src/chart/format-pane-locales/index.ts',
			presence: 'src/presence.ts',
			smartart: 'src/smartart.ts',
			teams: 'src/teams/index.ts',
			'teams/blocks': 'src/teams/blocks.ts',
			bindings: 'src/bindings/index.ts',
			'bindings/react': 'src/bindings/react.ts',
			'bindings/vue': 'src/bindings/vue.ts',
			'bindings/solid': 'src/bindings/solid.ts',
			suite: 'src/suite/index.ts',
			xlsx: 'src/xlsx/index.ts',
			docx: 'src/docx/index.ts',
			'docx/editor': 'src/docx/editor.ts',
			visio: 'src/visio/index.ts',
			'parse-worker': 'src/visio/parse-worker.ts',
			// Plays Word metafile pictures back off the main thread.
			'docx-metafile-worker': 'src/docx/metafile-worker.ts',
			'clipboard-worker': 'src/visio/clipboard-worker.ts',
			'stencil-worker': 'src/visio/stencil-worker.ts',
			'xlsx-open-worker': 'src/xlsx/xlsx-open-worker.ts',
			'xlsx-picture-compress-worker': 'src/xlsx/xlsx-picture-compress-worker.ts',
			'mailings-recipient-worker': 'src/docx/mailings/mailings-recipient-worker.ts',
			'vba/host': 'src/vba/host/index.ts',
			'vba/product': 'src/vba/product.ts',
		},
		outDir: 'dist',
		tsconfig: 'tsconfig.build.json',
		format: ['esm'],
		dts: false,
		esbuildPlugins: [rawCss, chartFormatStringsStatic],
		// Shared helpers (registry, styles, icons) would otherwise be duplicated per entry, which
		// would break the idempotent registration across entries.
		splitting: true,
		clean: false,
		treeshake: true,
		platform: 'browser',
		external,
		esbuildOptions(options) {
			options.minifySyntax = true;
		},
	},
	{
		entry: {
			'bindings/angular': 'src/bindings/angular.ts',
			'bindings/element-state': 'src/bindings/element-state.ts',
		},
		outDir: 'dist',
		tsconfig: 'tsconfig.build.json',
		format: ['esm'],
		dts: false,
		esbuildPlugins: [bindingsKitShared],
		splitting: false,
		clean: false,
		treeshake: true,
		platform: 'browser',
		external: [...external, 'ooxml-ui/bindings'],
		esbuildOptions(options) {
			options.minifySyntax = true;
		},
	},
	{
		// Built apart: it shares nothing with the other entries, so none is split or grows for it.
		entry: { 'rules-worker': 'src/visio/rules-worker.ts' },
		outDir: 'dist',
		tsconfig: 'tsconfig.build.json',
		format: ['esm'],
		dts: false,
		splitting: false,
		clean: false,
		treeshake: true,
		platform: 'browser',
		external,
		esbuildOptions(options) {
			options.minifySyntax = true;
		},
	},
	{
		entry: bindingFeatures,
		outDir: 'dist',
		tsconfig: 'tsconfig.build.json',
		format: ['esm'],
		dts: false,
		splitting: true,
		clean: false,
		treeshake: true,
		platform: 'browser',
		external,
		esbuildOptions(options) {
			options.minifySyntax = true;
		},
	},
	{
		entry: { vba: 'src/vba/index.ts' },
		outDir: 'dist',
		tsconfig: 'tsconfig.build.json',
		format: ['esm'],
		dts: false,
		esbuildPlugins: [rawCss, vbaSharedControls],
		splitting: false,
		clean: false,
		treeshake: true,
		platform: 'browser',
		external: [...external, 'ooxml-ui/controls'],
		esbuildOptions(options) {
			options.minifySyntax = true;
		},
	},
]);
