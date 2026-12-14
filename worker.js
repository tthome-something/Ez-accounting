// Entry point when this site is deployed as a Cloudflare Worker.
// Serves the static files, and sends /api/sec to the SEC fetcher.
// (On a Cloudflare Pages project, functions/api/sec.js is used directly instead.)
import { onRequestGet } from "./functions/api/sec.js";

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.pathname === "/api/sec") return onRequestGet({ request, env });
    return env.ASSETS.fetch(request);
  },
};
