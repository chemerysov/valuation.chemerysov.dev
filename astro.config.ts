import { defineConfig } from "astro/config";

export default defineConfig({
	site: "https://valuation.chemerysov.dev",
	trailingSlash: "always",
	build: {
		format: "directory",
		// The site is to be served with a Content-Security-Policy that allows no
		// inline styles or scripts.
		inlineStylesheets: "never",
	},
	// One port for the dev server and the production preview, which fail on a
	// taken port rather than moving to another.
	server: { port: 8017 },
	scopedStyleStrategy: "class",
	devToolbar: { enabled: false },
	vite: {
		server: { strictPort: true },
		preview: { strictPort: true },
		build: {
			assetsInlineLimit: 0,
			// Baseline "widely available", so that stylesheets keep the prefixes
			// browsers of the last few years still need.
			cssTarget: ["chrome111", "edge111", "firefox114", "safari16.4", "ios16.4"],
		},
	},
});
