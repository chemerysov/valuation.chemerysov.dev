import type { APIRoute } from "astro";

// The sitemap follows the site's address in astro.config.ts.
export const GET: APIRoute = ({ site }) =>
	new Response(`User-agent: *\nAllow: /\n\nSitemap: ${new URL("/sitemap.xml", site)}\n`, {
		headers: { "Content-Type": "text/plain" },
	});
