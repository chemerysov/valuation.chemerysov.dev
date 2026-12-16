// Serves the built site on a port the system picks, so that checks and the PDF
// printer never touch the site's own port. `node tools/serve.mjs` prints the
// address and runs until stopped; the other scripts start one of their own.
import { createServer } from "node:http";
import { readFile, stat } from "node:fs/promises";
import { extname, join, normalize, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const TYPES = {
	".html": "text/html; charset=utf-8",
	".css": "text/css",
	".js": "text/javascript",
	".svg": "image/svg+xml",
	".woff2": "font/woff2",
	".woff": "font/woff",
	".png": "image/png",
	".ico": "image/x-icon",
	".txt": "text/plain; charset=utf-8",
	".pdf": "application/pdf",
	".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
	".xml": "application/xml",
};

// The policy the site is served with, from its block in
// infrastructure/proxy/Caddyfile.eu1; change both. The files under /files/
// open in the browser's own PDF viewer or in a spreadsheet, so they go without.
const POLICY =
	"default-src 'none'; script-src 'self'; style-src 'self'; img-src 'self'; font-src 'self'; connect-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors 'self'";

export function serve(dir = "dist") {
	const root = resolve(dir);
	const server = createServer(async (req, res) => {
		const path = decodeURIComponent(new URL(req.url ?? "/", "http://x").pathname);
		let file = normalize(join(root, path));
		if (!file.startsWith(root)) return res.writeHead(403).end();
		try {
			if ((await stat(file)).isDirectory()) file = join(file, "index.html");
			res.writeHead(200, {
				"content-type": TYPES[extname(file)] ?? "application/octet-stream",
				...(path.startsWith("/files/") ? {} : { "content-security-policy": POLICY }),
			});
			res.end(await readFile(file));
		} catch {
			res.writeHead(404).end("Not found");
		}
	});
	return new Promise((done) =>
		server.listen(0, "127.0.0.1", () => done({ url: `http://127.0.0.1:${server.address().port}`, close: () => server.close() })),
	);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
	console.log((await serve(process.argv[2])).url);
}
