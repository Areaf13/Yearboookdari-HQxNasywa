exports.handler = async (event) => {
  if (event.httpMethod === "OPTIONS") return { statusCode: 204, headers: cors(), body: "" };
  if (event.httpMethod !== "POST") return { statusCode: 405, headers: cors(), body: JSON.stringify({ok:false,error:"Method not allowed"}) };
  const endpoint = process.env.GAS_WEB_APP_URL;
  if (!endpoint) return { statusCode: 500, headers: cors(), body: JSON.stringify({ok:false,error:"GAS_WEB_APP_URL belum dikonfigurasi di Netlify."}) };
  try {
    const body = event.body || "{}";
    const upstream = await fetch(endpoint, { method:"POST", headers:{"Content-Type":"text/plain;charset=utf-8"}, body });
    const text = await upstream.text();
    let valid = false;
    try { const j = JSON.parse(text); valid = !!j && typeof j.ok === "boolean"; } catch (_) {}
    if (!valid) {
      const hint = !text.trim() ? "balasan kosong" : /^\s*</.test(text) ? "balasan HTML, cek akses deployment = Anyone dan URL /exec" : "format tidak dikenal";
      return { statusCode: 502, headers: {...cors(),"Content-Type":"application/json"}, body: JSON.stringify({ok:false,error:`Apps Script bermasalah (HTTP ${upstream.status}, ${hint}).`}) };
    }
    return { statusCode: 200, headers: {...cors(),"Content-Type":"application/json"}, body:text };
  } catch (e) {
    return { statusCode: 502, headers: cors(), body: JSON.stringify({ok:false,error:"Backend Google Apps Script tidak dapat dihubungi: "+e.message}) };
  }
};
function cors(){return {"Access-Control-Allow-Origin":"*","Access-Control-Allow-Headers":"Content-Type","Access-Control-Allow-Methods":"POST,OPTIONS"};}
