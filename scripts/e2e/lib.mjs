/**
 * Helpers for the end-to-end test in Word desktop (Windows):
 *  - HTTPS static server for dist/ (self-signed cert, nothing installed in the Windows trust store)
 *  - sideload registration (HKCU\...\Wef\Developer)
 *  - embedding an auto-open task pane into a .docx copy
 *  - a tiny Chrome DevTools Protocol client for the WebView2 that hosts the task pane
 */
import fs from "node:fs";
import https from "node:https";
import path from "node:path";
import { execFileSync, spawn } from "node:child_process";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";

export const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
export const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/* ----------------------------------------------------------- HTTPS server */

const MIME = { ".html": "text/html", ".js": "text/javascript", ".png": "image/png", ".xml": "text/xml", ".map": "application/json", ".json": "application/json" };

export async function ensureCerts(dir) {
  const ca = path.join(dir, "ca.crt");
  const cert = path.join(dir, "localhost.crt");
  const key = path.join(dir, "localhost.key");
  if (!fs.existsSync(cert)) {
    fs.mkdirSync(dir, { recursive: true });
    const { generateCertificates } = await import("office-addin-dev-certs/lib/generate.js");
    await generateCertificates(ca, cert, key, 30);
  }
  return { cert: fs.readFileSync(cert), key: fs.readFileSync(key), ca: fs.readFileSync(ca) };
}

export function serveStatic(dir, port, tls) {
  const server = https.createServer(tls, (req, res) => {
    const url = new URL(req.url, "https://localhost");
    let file = path.join(dir, decodeURIComponent(url.pathname));
    if (file.endsWith(path.sep) || url.pathname === "/") file = path.join(file, "index.html");
    if (!file.startsWith(dir) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) {
      res.writeHead(404);
      res.end("not found");
      return;
    }
    res.writeHead(200, { "Content-Type": MIME[path.extname(file)] ?? "application/octet-stream", "Cache-Control": "no-store" });
    fs.createReadStream(file).pipe(res);
  });
  return new Promise((resolve, reject) => {
    server.on("error", reject);
    server.listen(port, () => resolve(server));
  });
}

/* --------------------------------------------------------- registration */

const DEV_KEY = "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer";

export function registerAddin(id, manifestPath) {
  execFileSync("reg", ["add", DEV_KEY, "/v", id, "/t", "REG_SZ", "/d", manifestPath, "/f"], { stdio: "ignore" });
}

export function unregisterAddin(id) {
  try {
    execFileSync("reg", ["delete", DEV_KEY, "/v", id, "/f"], { stdio: "ignore" });
  } catch {
    /* not registered */
  }
}

/** Manifest path currently registered for this add-in id (e.g. by `npm start`), or null. */
export function registeredManifest(id) {
  try {
    const out = execFileSync("reg", ["query", DEV_KEY, "/v", id], { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] });
    const line = out.split(/\r?\n/).find((l) => l.toLowerCase().includes(id.toLowerCase()) && l.includes("REG_SZ"));
    return line ? line.slice(line.indexOf("REG_SZ") + "REG_SZ".length).trim() : null;
  } catch {
    return null;
  }
}

export function manifestId(manifestPath) {
  return /<Id>([^<]+)<\/Id>/.exec(fs.readFileSync(manifestPath, "utf8"))[1].trim();
}

/** The manifest's <Version>: a document's add-in reference must carry it, or Word reports the add-in as unavailable. */
export function manifestVersion(manifestPath) {
  return /<Version>([^<]+)<\/Version>/.exec(fs.readFileSync(manifestPath, "utf8"))[1].trim();
}

/* ----------------------------------------------------- auto-open taskpane */

/** Copies a .docx and embeds a task pane part referencing the sideloaded add-in so Word opens it automatically. */
export async function embedTaskpane(src, dest, addinId, version) {
  const zip = await JSZip.loadAsync(fs.readFileSync(src));
  zip.file(
    "word/webextensions/webextension1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{8D7D4C38-2E6A-4F5B-9C7E-0A6B5C1D2E3F}">` +
      `<we:reference id="${addinId}" version="${version}" store="developer" storeType="Registry"/>` +
      `<we:alternateReferences/><we:properties/><we:bindings/><we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>` +
      `</we:webextension>`
  );
  zip.file(
    "word/webextensions/taskpanes.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">` +
      `<wetp:taskpane dockstate="right" visibility="1" width="420" row="0">` +
      `<wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdWe1"/>` +
      `</wetp:taskpane></wetp:taskpanes>`
  );
  zip.file(
    "word/webextensions/_rels/taskpanes.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rIdWe1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/>` +
      `</Relationships>`
  );
  let ct = await zip.file("[Content_Types].xml").async("string");
  if (!ct.includes("webextension1.xml")) {
    ct = ct.replace(
      "</Types>",
      `<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>` +
        `<Override PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/></Types>`
    );
    zip.file("[Content_Types].xml", ct);
  }
  let rels = await zip.file("_rels/.rels").async("string");
  if (!rels.includes("webextensiontaskpanes")) {
    rels = rels.replace(
      "</Relationships>",
      `<Relationship Id="rIdTp1" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"/></Relationships>`
    );
    zip.file("_rels/.rels", rels);
  }
  fs.writeFileSync(dest, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

/* ------------------------------------------------------------------ Word */

export const WINWORD = "C:\\Program Files\\Microsoft Office\\root\\Office16\\WINWORD.EXE";

export function wordRunning() {
  try {
    const out = execFileSync("tasklist", ["/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"], { encoding: "utf8" });
    return out.includes("WINWORD.EXE");
  } catch {
    return false;
  }
}

export function launchWord(docPath, debugPort) {
  const env = {
    ...process.env,
    WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: `--remote-debugging-port=${debugPort} --ignore-certificate-errors`,
  };
  const child = spawn(WINWORD, ["/q", docPath], { env, detached: true, stdio: "ignore" });
  child.unref();
}

/** Runs a PowerShell snippet and returns stdout. */
export function ps(script) {
  return execFileSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", script], { encoding: "utf8" });
}

const GET_WORD =
  `$w=$null; for($i=0;$i -lt 40 -and -not $w;$i++){ try{ $w=[Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application') } catch { Start-Sleep -Milliseconds 500 } }; ` +
  `if(-not $w){ 'nocom'; exit }; `;

const psq = (p) => `'${p.replace(/'/g, "''").toLowerCase()}'`;

/** Runs PowerShell with $d bound to the open document (matched by full path). */
export function withDoc(docPath, body) {
  return ps(
    GET_WORD +
      `$d=@($w.Documents) | Where-Object { $_.FullName.ToLower() -eq ${psq(docPath)} } | Select-Object -First 1; ` +
      `if(-not $d){ 'nodoc'; exit }; ` +
      body
  ).trim();
}

/** Closes the given documents in the running Word without saving; quits Word if nothing else is open. */
export function closeDocs(paths) {
  return ps(
    GET_WORD +
      `$mine=@(${paths.map(psq).join(",")}); ` +
      `foreach($d in @($w.Documents)){ if($mine -contains $d.FullName.ToLower()){ $d.Close([ref]0) } }; ` +
      `if($w.Documents.Count -eq 0){ $w.Quit([ref]0); 'quit' } else { 'left ' + $w.Documents.Count + ' open' }`
  ).trim();
}

export async function waitForWordExit(timeoutMs = 30000) {
  const end = Date.now() + timeoutMs;
  while (Date.now() < end) {
    if (!wordRunning()) return true;
    await sleep(500);
  }
  return false;
}

/* ------------------------------------------------------------------- CDP */

export async function listTargets(port) {
  const res = await fetch(`http://127.0.0.1:${port}/json/list`);
  return res.json();
}

export class Cdp {
  static async connect(wsUrl) {
    const ws = new WebSocket(wsUrl);
    await new Promise((resolve, reject) => {
      ws.onopen = resolve;
      ws.onerror = reject;
    });
    return new Cdp(ws);
  }
  constructor(ws) {
    this.ws = ws;
    this.id = 0;
    this.pending = new Map();
    ws.onmessage = (ev) => {
      const msg = JSON.parse(ev.data);
      if (msg.id && this.pending.has(msg.id)) {
        const { resolve, reject } = this.pending.get(msg.id);
        this.pending.delete(msg.id);
        if (msg.error) reject(new Error(msg.error.message));
        else resolve(msg.result);
      }
    };
  }
  send(method, params = {}) {
    const id = ++this.id;
    this.ws.send(JSON.stringify({ id, method, params }));
    return new Promise((resolve, reject) => this.pending.set(id, { resolve, reject }));
  }
  /** Evaluates an expression in the page; awaits promises and returns the JSON value. */
  async eval(expression, timeoutMs = 120000) {
    const p = this.send("Runtime.evaluate", { expression, awaitPromise: true, returnByValue: true });
    const r = await Promise.race([p, sleep(timeoutMs).then(() => ({ timeout: true }))]);
    if (r.timeout) throw new Error("evaluate timed out: " + expression.slice(0, 80));
    if (r.exceptionDetails) {
      throw new Error("page exception: " + (r.exceptionDetails.exception?.description ?? r.exceptionDetails.text));
    }
    return r.result.value;
  }
  close() {
    this.ws.close();
  }
}

/** Captures one Word document window (by Word's window handle) without capturing the rest of the screen. */
export function captureWordWindow(docFullName, file) {
  const doc = docFullName.replace(/'/g, "''").toLowerCase();
  return ps(
    `Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System; using System.Runtime.InteropServices;
public class WinCap {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
}
'@
[void][WinCap]::SetProcessDPIAware()
$w=[Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
$d=@($w.Documents) | Where-Object { $_.FullName.ToLower() -eq '${doc}' } | Select-Object -First 1
if(-not $d){ 'nodoc'; exit }
$h=[IntPtr]$d.ActiveWindow.Hwnd
$r=New-Object WinCap+RECT; [void][WinCap]::GetWindowRect($h,[ref]$r)
$bmp=New-Object System.Drawing.Bitmap ($r.Right-$r.Left),($r.Bottom-$r.Top)
$g=[System.Drawing.Graphics]::FromImage($bmp); $hdc=$g.GetHdc(); [void][WinCap]::PrintWindow($h,$hdc,2); $g.ReleaseHdc($hdc); $g.Dispose()
$bmp.Save('${file.replace(/'/g, "''")}'); $bmp.Dispose(); 'ok'`
  ).trim();
}

/** Screenshot of the task pane web content through CDP. */
export async function capturePane(cdp, file) {
  const r = await cdp.send("Page.captureScreenshot", { format: "png" });
  fs.writeFileSync(file, Buffer.from(r.data, "base64"));
}
