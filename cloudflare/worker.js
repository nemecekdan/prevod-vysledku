// Prostředník pro webovou verzi převodníku (GitHub Pages): gymfed.cz neposílá CORS hlavičky,
// takže prohlížeč jeho stránky číst nesmí. Worker propustí jen vyhledávání a detail osoby.
const ALLOWED_ORIGIN = /^(https:\/\/nemecekdan\.github\.io|http:\/\/(127\.0\.0\.1|localhost)(:\d+)?)$/;
const ALLOWED_PATH = /^\/(vyhledat\/[^/]+|osoby\/\d+)$/;
const CLUB_DIRECTORY = /^\/adresar\/\?sport=SG[MZ]$/;       // adresář oddílů (č. oddílu)

export default {
  async fetch(req) {
    const origin = req.headers.get("Origin") || "";
    const cors = {
      "Access-Control-Allow-Origin": ALLOWED_ORIGIN.test(origin) ? origin : "https://nemecekdan.github.io",
      "Vary": "Origin",
    };
    if (req.method === "OPTIONS") return new Response(null, { headers: cors });
    const url = new URL(req.url);
    const path = ALLOWED_PATH.test(url.pathname) ? url.pathname : url.pathname + url.search;
    if (req.method !== "GET" || !(ALLOWED_PATH.test(path) || CLUB_DIRECTORY.test(path))) {
      return new Response("Nepovolená adresa.", { status: 404, headers: cors });
    }
    const r = await fetch("https://www.gymfed.cz" + path, {
      headers: { "User-Agent": "prevod-vysledku" },
      cf: { cacheTtl: 86400, cacheEverything: true },   // stejné jméno se během dne neptá znovu
    });
    return new Response(await r.text(), {
      status: r.status,
      headers: { ...cors, "Content-Type": "text/html; charset=utf-8", "Cache-Control": "public, max-age=3600" },
    });
  },
};
