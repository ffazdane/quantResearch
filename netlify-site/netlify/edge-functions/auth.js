// Netlify Edge Function — site-wide auth with a styled, branded login page.
//
// The password is read from the SITE_PASSWORD environment variable (set in the
// Netlify dashboard or via `netlify env:set SITE_PASSWORD <value>`), so no
// secret is ever stored in this repository. Username defaults to "research"
// and can be overridden with SITE_USERNAME.
//
// Flow:
//   - Unauthenticated GET  -> styled login page (HTTP 401)
//   - POST /__login        -> validates credentials, sets a signed cookie, redirects
//   - GET  /__logout       -> clears the cookie
//   - Valid cookie present -> request passes through to the static site

const COOKIE = "fz_auth";

async function sha256hex(input) {
  const data = new TextEncoder().encode(input);
  const buf = await crypto.subtle.digest("SHA-256", data);
  return [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, "0")).join("");
}

function htmlEscape(s) {
  return String(s).replace(/[&<>"']/g, (c) => (
    { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]
  ));
}

function loginPage(error, next) {
  const err = error ? `<div class="error">${htmlEscape(error)}</div>` : "";
  const nextField = `<input type="hidden" name="next" value="${htmlEscape(next || "/")}">`;
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>FazDane Analytics — Sign In</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
*{box-sizing:border-box;margin:0;padding:0;}
body{
  font-family:'Inter','Segoe UI',Arial,sans-serif;
  min-height:100vh;display:flex;align-items:center;justify-content:center;
  background:linear-gradient(135deg,#0d1b2e 0%,#1F4E79 60%,#2E75B6 100%);
  color:#1a1a2e;padding:20px;position:relative;overflow:hidden;
}
body::before,body::after{content:'';position:absolute;border-radius:50%;background:rgba(255,255,255,0.04);}
body::before{width:420px;height:420px;top:-120px;right:-90px;}
body::after{width:300px;height:300px;bottom:-110px;left:-60px;}
.card{
  position:relative;z-index:2;background:#fff;width:100%;max-width:380px;
  border-radius:16px;padding:38px 34px 32px;
  box-shadow:0 24px 60px rgba(0,0,0,0.35);
}
.brand{text-align:center;margin-bottom:24px;}
.brand .name{font-size:1.35rem;font-weight:800;color:#0d1b2e;letter-spacing:0.3px;}
.brand .sub{font-size:0.7rem;font-weight:600;color:#2E75B6;letter-spacing:1.6px;text-transform:uppercase;margin-top:4px;}
h1{font-size:1.05rem;font-weight:700;color:#1a1a2e;margin-bottom:4px;}
.hint{font-size:0.82rem;color:#667;margin-bottom:22px;}
label{display:block;font-size:0.72rem;font-weight:600;color:#445;letter-spacing:0.4px;text-transform:uppercase;margin:14px 0 6px;}
input[type=text],input[type=password]{
  width:100%;padding:11px 13px;border:1.5px solid #d8dee8;border-radius:9px;
  font-size:0.95rem;font-family:inherit;transition:border-color .15s,box-shadow .15s;
}
input[type=text]:focus,input[type=password]:focus{
  outline:none;border-color:#2E75B6;box-shadow:0 0 0 3px rgba(46,117,182,0.15);
}
button{
  width:100%;margin-top:24px;padding:12px;border:none;border-radius:9px;cursor:pointer;
  background:linear-gradient(135deg,#1F4E79 0%,#2E75B6 100%);color:#fff;
  font-size:0.95rem;font-weight:700;font-family:inherit;letter-spacing:0.3px;
  transition:transform .08s,box-shadow .15s;
}
button:hover{box-shadow:0 8px 20px rgba(31,78,121,0.35);}
button:active{transform:translateY(1px);}
.error{
  background:#fdecec;border:1px solid #f5c2c2;color:#b42318;
  font-size:0.82rem;font-weight:500;padding:9px 12px;border-radius:8px;margin-bottom:18px;
}
.foot{text-align:center;font-size:0.68rem;color:#99a;margin-top:22px;letter-spacing:0.3px;}
</style>
</head>
<body>
  <form class="card" method="POST" action="/__login" autocomplete="off">
    <div class="brand">
      <div class="name">FazDane Analytics</div>
      <div class="sub">Research Platform</div>
    </div>
    <h1>Sign in</h1>
    <p class="hint">This site is private. Please enter your credentials.</p>
    ${err}
    ${nextField}
    <label for="username">Username</label>
    <input id="username" name="username" type="text" autocomplete="username" required autofocus>
    <label for="password">Password</label>
    <input id="password" name="password" type="password" autocomplete="current-password" required>
    <button type="submit">Sign in</button>
    <div class="foot">Authorized access only</div>
  </form>
</body>
</html>`;
}

export default async (request, context) => {
  const USER = Deno.env.get("SITE_USERNAME") || "research";
  const PASS = Deno.env.get("SITE_PASSWORD");

  // Fail closed if the password hasn't been configured yet.
  if (!PASS) {
    return new Response(
      "Site password is not configured. Set the SITE_PASSWORD environment variable in Netlify.",
      { status: 503, headers: { "content-type": "text/plain; charset=utf-8" } },
    );
  }

  const url = new URL(request.url);
  const token = await sha256hex(`${USER}:${PASS}:fazdane-research`);
  const cookieOpts = "Path=/; Max-Age=86400; HttpOnly; Secure; SameSite=Lax";

  // Logout
  if (url.pathname === "/__logout") {
    return new Response(null, {
      status: 302,
      headers: { location: "/", "set-cookie": `${COOKIE}=; Path=/; Max-Age=0; HttpOnly; Secure; SameSite=Lax` },
    });
  }

  // Login submission
  if (request.method === "POST" && url.pathname === "/__login") {
    const form = await request.formData();
    const u = String(form.get("username") || "");
    const p = String(form.get("password") || "");
    let next = String(form.get("next") || "/");
    if (!next.startsWith("/") || next.startsWith("//")) next = "/"; // open-redirect guard

    if (u === USER && p === PASS) {
      return new Response(null, {
        status: 302,
        headers: { location: next, "set-cookie": `${COOKIE}=${token}; ${cookieOpts}` },
      });
    }
    return new Response(loginPage("Invalid username or password.", next), {
      status: 401,
      headers: { "content-type": "text/html; charset=utf-8" },
    });
  }

  // Already authenticated?
  const cookie = request.headers.get("cookie") || "";
  const m = cookie.match(/(?:^|;\s*)fz_auth=([a-f0-9]+)/);
  if (m && m[1] === token) {
    return context.next();
  }

  // Not authenticated -> show styled login page
  return new Response(loginPage(null, url.pathname + url.search), {
    status: 401,
    headers: { "content-type": "text/html; charset=utf-8" },
  });
};
