const GITHUB_OWNER = "rob-hyrons";
const GITHUB_REPO = "SWS-stock-tool";
const GITHUB_BRANCH = "main";

const CORS_HEADERS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET, PUT, POST, OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type, Authorization",
  "Access-Control-Max-Age": "86400"
};

function jsonResponse(data, status = 200, extraHeaders = {}) {
  return new Response(JSON.stringify(data, null, 2), {
    status,
    headers: {
      "Content-Type": "application/json; charset=utf-8",
      ...CORS_HEADERS,
      ...extraHeaders
    }
  });
}

function isAuthorized(request, env) {
  if (!env.ADMIN_TOKEN) return false;
  const auth = request.headers.get("Authorization") || "";
  return auth === `Bearer ${env.ADMIN_TOKEN}`;
}

function utf8ToBase64(str) {
  const bytes = new TextEncoder().encode(str);
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function githubUpsertFile(env, filePath, contentString, commitMessage) {
  if (!env.GITHUB_TOKEN) return { skipped: true };

  const apiUrl = `https://api.github.com/repos/${GITHUB_OWNER}/${GITHUB_REPO}/contents/${filePath}`;
  const headers = {
    "Authorization": `Bearer ${env.GITHUB_TOKEN}`,
    "Accept": "application/vnd.github+json",
    "User-Agent": "sws-stock-tool-worker",
    "X-GitHub-Api-Version": "2022-11-28"
  };

  let existingSha = null;
  const getResp = await fetch(`${apiUrl}?ref=${GITHUB_BRANCH}`, { headers });
  if (getResp.ok) {
    const existing = await getResp.json();
    existingSha = existing.sha || null;
  }

  const body = {
    message: commitMessage,
    content: utf8ToBase64(contentString),
    branch: GITHUB_BRANCH
  };
  if (existingSha) body.sha = existingSha;

  const putResp = await fetch(apiUrl, {
    method: "PUT",
    headers: { ...headers, "Content-Type": "application/json" },
    body: JSON.stringify(body)
  });

  if (!putResp.ok) {
    const errText = await putResp.text();
    throw new Error(`GitHub commit failed for ${filePath}: ${putResp.status} ${errText}`);
  }
  return { ok: true, filePath };
}

export default {
  async fetch(request, env) {
    if (request.method === "OPTIONS") {
      return new Response(null, { status: 204, headers: CORS_HEADERS });
    }

    const url = new URL(request.url);
    const path = url.pathname;

    try {
      if (request.method === "GET" && path === "/health") {
        return jsonResponse({
          ok: true,
          service: "SWS Stock & Information Hub API",
          bucketBound: !!env.STOCK_BUCKET,
          githubConfigured: !!env.GITHUB_TOKEN
        });
      }

      if (
        request.method === "GET" &&
        (
          path === "/stock-data.json" ||
          path === "/part-images.json" ||
          path === "/part-pdfs.json" ||
          path === "/pack-overrides.json" ||
          path === "/stock-extras.json"
        )
      ) {
        if (!env.STOCK_BUCKET) return jsonResponse({ error: "STOCK_BUCKET not bound" }, 500);
        const key = path.slice(1);
        const obj = await env.STOCK_BUCKET.get(key);
        if (!obj) return jsonResponse({ error: `${key} not published yet` }, 404);
        return new Response(obj.body, {
          status: 200,
          headers: {
            "Content-Type": "application/json; charset=utf-8",
            "Cache-Control": "public, max-age=60, must-revalidate",
            ...CORS_HEADERS
          }
        });
      }

      if (request.method === "GET" && path.startsWith("/images/")) {
        if (!env.STOCK_BUCKET) return jsonResponse({ error: "STOCK_BUCKET not bound" }, 500);
        const filename = decodeURIComponent(path.slice("/images/".length));
        if (!filename || filename.includes("..")) {
          return jsonResponse({ error: "Invalid filename" }, 400);
        }
        const obj = await env.STOCK_BUCKET.get(`images/${filename}`);
        if (!obj) return new Response("Not Found", { status: 404, headers: CORS_HEADERS });

        return new Response(obj.body, {
          status: 200,
          headers: {
            "Content-Type": obj.httpMetadata?.contentType || "image/webp",
            "Cache-Control": "public, max-age=31536000, immutable",
            "ETag": obj.httpEtag,
            ...CORS_HEADERS
          }
        });
      }

      if (request.method === "GET" && path.startsWith("/pdfs/")) {
        if (!env.STOCK_BUCKET) return jsonResponse({ error: "STOCK_BUCKET not bound" }, 500);
        const filename = decodeURIComponent(path.slice("/pdfs/".length));
        if (!filename || filename.includes("..")) {
          return jsonResponse({ error: "Invalid filename" }, 400);
        }
        const obj = await env.STOCK_BUCKET.get(`pdfs/${filename}`);
        if (!obj) return new Response("Not Found", { status: 404, headers: CORS_HEADERS });

        return new Response(obj.body, {
          status: 200,
          headers: {
            "Content-Type": "application/pdf",
            "Content-Disposition": `inline; filename="${filename}"`,
            "Cache-Control": "no-store",
            ...CORS_HEADERS
          }
        });
      }

      if (request.method === "PUT" && path.startsWith("/api/image/")) {
        if (!isAuthorized(request, env)) return jsonResponse({ error: "Unauthorized" }, 401);
        if (!env.STOCK_BUCKET) return jsonResponse({ error: "STOCK_BUCKET not bound" }, 500);

        const filename = decodeURIComponent(path.slice("/api/image/".length));
        if (!filename || !/^[A-Za-z0-9._-]+$/.test(filename)) {
          return jsonResponse({ error: "Invalid image filename" }, 400);
        }

        const contentType = request.headers.get("Content-Type") || "image/webp";
        const body = await request.arrayBuffer();
        await env.STOCK_BUCKET.put(`images/${filename}`, body, {
          httpMetadata: { contentType }
        });

        return jsonResponse({ ok: true, key: `images/${filename}`, bytes: body.byteLength });
      }

      if (request.method === "PUT" && path.startsWith("/api/pdf/")) {
        if (!isAuthorized(request, env)) return jsonResponse({ error: "Unauthorized" }, 401);
        if (!env.STOCK_BUCKET) return jsonResponse({ error: "STOCK_BUCKET not bound" }, 500);

        const filename = decodeURIComponent(path.slice("/api/pdf/".length));
        if (!filename || !/^[A-Za-z0-9._-]+\.pdf$/i.test(filename)) {
          return jsonResponse({ error: "Invalid PDF filename" }, 400);
        }

        const body = await request.arrayBuffer();
        await env.STOCK_BUCKET.put(`pdfs/${filename}`, body, {
          httpMetadata: { contentType: "application/pdf" }
        });

        return jsonResponse({ ok: true, key: `pdfs/${filename}`, bytes: body.byteLength });
      }

      if (request.method === "POST" && path === "/api/publish") {
        if (!isAuthorized(request, env)) return jsonResponse({ error: "Unauthorized" }, 401);
        if (!env.STOCK_BUCKET) return jsonResponse({ error: "STOCK_BUCKET not bound" }, 500);

        const payload = await request.json();
        const results = { r2: [], github: [] };

        if (payload.stockData) {
          const stockJson = JSON.stringify(payload.stockData, null, 2);
          await env.STOCK_BUCKET.put("stock-data.json", stockJson, {
            httpMetadata: { contentType: "application/json; charset=utf-8" }
          });
          results.r2.push("stock-data.json");
          results.github.push(await githubUpsertFile(
            env,
            "stock-data.json",
            stockJson,
            `Update stock-data.json (${payload.stockData.count || 0} items)`
          ));
        }

        if (payload.partImages) {
          const imgJson = JSON.stringify(payload.partImages, null, 2);
          await env.STOCK_BUCKET.put("part-images.json", imgJson, {
            httpMetadata: { contentType: "application/json; charset=utf-8" }
          });
          results.r2.push("part-images.json");
          results.github.push(await githubUpsertFile(env, "part-images.json", imgJson, "Update part-images.json"));
        }

        if (payload.partPdfs) {
          const pdfJson = JSON.stringify(payload.partPdfs, null, 2);
          await env.STOCK_BUCKET.put("part-pdfs.json", pdfJson, {
            httpMetadata: { contentType: "application/json; charset=utf-8" }
          });
          results.r2.push("part-pdfs.json");
          results.github.push(await githubUpsertFile(env, "part-pdfs.json", pdfJson, "Update part-pdfs.json"));
        }

        if (payload.packOverrides) {
          const ovJson = JSON.stringify(payload.packOverrides, null, 2);
          await env.STOCK_BUCKET.put("pack-overrides.json", ovJson, {
            httpMetadata: { contentType: "application/json; charset=utf-8" }
          });
          results.r2.push("pack-overrides.json");
          results.github.push(await githubUpsertFile(env, "pack-overrides.json", ovJson, "Update pack-overrides.json"));
        }

        if (payload.stockExtras) {
          const extJson = JSON.stringify(payload.stockExtras, null, 2);
          await env.STOCK_BUCKET.put("stock-extras.json", extJson, {
            httpMetadata: { contentType: "application/json; charset=utf-8" }
          });
          results.r2.push("stock-extras.json");
          results.github.push(await githubUpsertFile(env, "stock-extras.json", extJson, "Update stock-extras.json"));
        }

        return jsonResponse({ ok: true, results });
      }

      return env.ASSETS.fetch(request);
    } catch (err) {
      return jsonResponse({ error: err.message || "Worker error" }, 500);
    }
  }
};