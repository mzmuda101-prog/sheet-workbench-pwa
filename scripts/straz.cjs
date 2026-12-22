// node -r: spowolniony procesor (RATE) i zrzut stosu strony, gdy test nie skończy się w LIMIT s
const pw = require("playwright");
const RATE = +process.env.RATE || 1, LIMIT = +process.env.LIMIT || 100;
const S = [];
const L = pw.chromium.launch.bind(pw.chromium);
pw.chromium.launch = async (...a) => { const b = await L(...a); const N = b.newContext.bind(b);
  b.newContext = async (...c) => { const x = await N(...c); const P = x.newPage.bind(x);
    x.newPage = async () => { const p = await P(); const s = await x.newCDPSession(p); if (RATE > 1) await s.send("Emulation.setCPUThrottlingRate", { rate: RATE }); S.push([p, s]); return p; }; return x; }; return b; };
setTimeout(async () => { console.log("ZAWIS po", LIMIT); for (const [p, s] of S) { let hit = false; s.on("Debugger.paused", (e) => { hit = true; console.log("STOS", JSON.stringify(e.callFrames.slice(0, 12).map((f) => `${f.functionName}@${f.url.split("/").pop()}:${f.location.lineNumber + 1}`))); s.send("Debugger.resume").catch(() => {}); });
  const alive = await Promise.race([s.send("Runtime.evaluate", { expression: "1" }).then(() => "odpowiada"), new Promise((r) => setTimeout(() => r("NIE odpowiada"), 3000))]); console.log("strona", alive); s.send("Debugger.enable").catch(() => {}); s.send("Debugger.pause").catch(() => {}); await new Promise((r) => setTimeout(r, 3000)); if (!hit) console.log("pauza nie trafiła w żaden skrypt (strona bezczynna albo stoi poza JS)"); } process.exit(99); }, LIMIT * 1000).unref();
