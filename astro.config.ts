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
			// Browsers back to March 2022. An older one drops a width range or a
			// nested rule whole, which breaks the page.
			cssTarget: ["chrome99", "edge99", "firefox97", "safari15.4", "ios15.4"],
		},
	},
});
