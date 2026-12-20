export default {
  async fetch(request, env) {
    const origin = request.headers.get("Origin") || "*";
    const allowedOrigin = env.ALLOWED_ORIGIN || "*";
    const corsOrigin = allowedOrigin === "*" || origin === allowedOrigin ? origin : allowedOrigin;
    const cors = {
      "Access-Control-Allow-Origin": corsOrigin,
      "Access-Control-Allow-Methods": "POST, OPTIONS",
      "Access-Control-Allow-Headers": "Content-Type",
      "Vary": "Origin"
    };
    if (request.method === "OPTIONS") return new Response(null, {status: 204, headers: cors});
    if (request.method !== "POST") return new Response("Method not allowed", {status: 405, headers: cors});
    if (!env.GAS_WEB_APP_URL) return new Response(JSON.stringify({__error:"GAS_WEB_APP_URL belum diatur pada Worker."}), {status:500, headers:{...cors,"Content-Type":"application/json"}});
    try {
      const payload = await request.text();
      const upstream = await fetch(env.GAS_WEB_APP_URL, {
        method: "POST",
        headers: {"Content-Type":"application/json"},
        body: payload,
        redirect: "follow"
      });
      const body = await upstream.text();
      return new Response(body, {status: upstream.status, headers:{...cors,"Content-Type":"application/json; charset=utf-8","Cache-Control":"no-store"}});
    } catch (err) {
      return new Response(JSON.stringify({__error:String(err && err.message || err)}), {status:502, headers:{...cors,"Content-Type":"application/json"}});
    }
  }
};
