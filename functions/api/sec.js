// Cloudflare Pages Function: /api/sec
// The browser can't call SEC directly (no CORS, and SEC requires a User-Agent
// with a contact). This function fetches from SEC for the page.
// It only allows two requests, so it can't be used as an open proxy.

// SEC asks for a name and email in the User-Agent. The email is kept out of
// this public repo: it's read from a secret named SEC_CONTACT set in Cloudflare.

export async function onRequestGet({ request, env }) {
  const CONTACT = (env && env.SEC_CONTACT) || "Tyler Thome BMIS235 project";
  const url = new URL(request.url);
  const type = url.searchParams.get("type");
  let target;

  if (type === "search") {
    // EDGAR's company search (the www.sec.gov ticker file blocks Cloudflare servers)
    const q = (url.searchParams.get("q") || "").trim().slice(0, 60);
    if (!q) return json({ error: "Type a ticker or company name" }, 400);
    target = `https://efts.sec.gov/LATEST/search-index?keysTyped=${encodeURIComponent(q)}`;
  } else if (type === "facts") {
    const cik = (url.searchParams.get("cik") || "").replace(/\D/g, "");
    if (!cik || cik.length > 10) return json({ error: "Bad CIK" }, 400);
    target = `https://data.sec.gov/api/xbrl/companyfacts/CIK${cik.padStart(10, "0")}.json`;
  } else {
    return json({ error: "Unknown request" }, 400);
  }

  const res = await fetch(target, {
    headers: { "User-Agent": CONTACT, Accept: "application/json" },
    cf: { cacheTtl: 86400, cacheEverything: true },
  });

  if (!res.ok) {
    return json({ error: `SEC returned ${res.status}` }, res.status === 404 ? 404 : 502);
  }
  return new Response(res.body, {
    headers: { "Content-Type": "application/json", "Cache-Control": "public, max-age=3600" },
  });
}

function json(obj, status) {
  return new Response(JSON.stringify(obj), {
    status,
    headers: { "Content-Type": "application/json" },
  });
}
