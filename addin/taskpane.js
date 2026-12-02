// Presenie task pane: runs the Rust engine (compiled to WebAssembly) entirely in the browser.
import init, { merge, inspect, version } from "./pkg/presenie_wasm.js";

const $ = (id) => document.getElementById(id);
let inOffice = false;

function setStatus(msg, kind = "") {
  const s = $("status");
  s.textContent = msg;
  s.className = kind;
}

function setWarnings(list) {
  const ul = $("warnings");
  ul.replaceChildren(...(list || []).map((w) => Object.assign(document.createElement("li"), { textContent: w })));
}

function toBase64(bytes) {
  let s = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    s += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
  }
  return btoa(s);
}

async function readFile(input) {
  const f = input.files && input.files[0];
  return f ? new Uint8Array(await f.arrayBuffer()) : null;
}

/** The open presentation as .pptx bytes (Office.FileType.Compressed, read in slices). */
function currentPresentation() {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4 * 1024 * 1024 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(res.error.message));
      const file = res.value;
      const parts = new Array(file.sliceCount);
      let got = 0;
      const done = (err) => {
        file.closeAsync();
        if (err) return reject(err);
        const total = parts.reduce((n, p) => n + p.length, 0);
        const out = new Uint8Array(total);
        let off = 0;
        for (const p of parts) { out.set(p, off); off += p.length; }
        resolve(out);
      };
      for (let i = 0; i < file.sliceCount; i++) {
        file.getSliceAsync(i, (sr) => {
          if (sr.status !== Office.AsyncResultStatus.Succeeded) return done(new Error(sr.error.message));
          parts[sr.value.index] = new Uint8Array(sr.value.data);
          if (++got === file.sliceCount) done();
        });
      }
    });
  });
}

async function templateBytes() {
  const mode = document.querySelector('input[name="tpl"]:checked').value;
  if (mode === "current") {
    if (!inOffice) throw new Error("Not running inside PowerPoint: choose “A .pptx file”.");
    return currentPresentation();
  }
  const b = await readFile($("tplFile"));
  if (!b) throw new Error("Choose a template .pptx file.");
  return b;
}

async function imageMap() {
  const map = {};
  for (const f of $("imageFiles").files || []) {
    map[f.name] = new Uint8Array(await f.arrayBuffer());
  }
  return map;
}

function supports(v) {
  return inOffice && Office.context.requirements.isSetSupported("PowerPointApi", v);
}

async function deliver(pptx, mode, slideCount, tplMode) {
  const b64 = toBase64(pptx);
  if (mode === "new") {
    if (!supports("1.1")) return download(pptx);
    await PowerPoint.createPresentation(b64);
    return "Opened the result as a new presentation.";
  }
  if (mode === "insert" || mode === "replace") {
    if (!supports("1.2")) throw new Error("This version of PowerPoint cannot insert slides from an add-in (needs PowerPointApi 1.2). Use “Open as a new presentation”.");
    if (mode === "replace" && !supports("1.3")) throw new Error("Replacing slides needs PowerPointApi 1.3. Use “Add the slides”.");
    // Never leave the deck empty: an all-repeat template over empty lists yields no slides.
    if (slideCount === 0) throw new Error("The merge produced no slides (every slide repeats over an empty list). Nothing was changed.");
    // Replacing the slides the template was read from would destroy the template itself.
    if (mode === "replace" && tplMode === "current") {
      throw new Error("Replace would delete the template slides this merge was read from. Choose “Open as a new presentation”, or pick a .pptx file as the template.");
    }
    await PowerPoint.run(async (ctx) => {
      const ids = async () => {
        const slides = ctx.presentation.slides;
        slides.load("items/id");
        await ctx.sync();
        return slides.items.map((s) => s.id);
      };
      const old = await ids();
      const opts = { formatting: "KeepSourceFormatting" };
      if (old.length) opts.targetSlideId = old[old.length - 1];
      ctx.presentation.insertSlidesFromBase64(b64, opts);
      await ctx.sync();
      if (mode === "replace") {
        const added = (await ids()).filter((id) => !old.includes(id));
        try {
          for (const id of old) ctx.presentation.slides.getItem(id).delete();
          await ctx.sync();
        } catch (e) {
          // Roll back: take the generated slides out again so the deck is not left half-replaced.
          for (const id of added) ctx.presentation.slides.getItem(id).delete();
          await ctx.sync();
          throw new Error(`Couldn't remove the original slides (${e.message || e}); the generated slides were removed again.`);
        }
      }
    });
    return mode === "replace" ? "Replaced the slides with the generated ones." : "Added the generated slides at the end.";
  }
  return download(pptx);
}

function download(pptx) {
  const blob = new Blob([pptx], { type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
  const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: "presenie-output.pptx" });
  document.body.append(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 10000);
  return "Downloaded presenie-output.pptx.";
}

async function busy(btn, fn) {
  btn.disabled = true;
  setWarnings([]);
  try {
    await fn();
  } catch (e) {
    console.error(e);
    setStatus(e.message || String(e), "err");
  } finally {
    btn.disabled = false;
  }
}

function renderFields(info) {
  const box = $("fields");
  box.replaceChildren();
  for (const s of info.slides) {
    const head = document.createElement("div");
    head.className = "slide";
    head.textContent = `Slide ${s.number}${s.layout ? ` (${s.layout})` : ""}`;
    box.append(head);
    if (s.repeat) box.append(line(`repeats for each ${s.repeat}`, "repeat"));
    const walk = (shapes) => {
      for (const sh of shapes) {
        if (sh.repeat && sh.kind !== "slide-repeat-control" && sh.kind !== "group-repeat-control") {
          box.append(line(`${sh.kind} “${sh.name}” repeats for each ${sh.repeat.path}`, "repeat"));
        }
        for (const p of sh.placeholders || []) box.append(line(p));
        if (sh.image) box.append(line(`image ← ${sh.image}`));
        walk(sh.children || []);
      }
    };
    walk(s.shapes);
    for (const p of s.notes_placeholders || []) box.append(line(`notes: ${p}`));
  }
  if (!box.childElementCount) box.textContent = "No slides.";
  box.hidden = false;
}

function line(text, cls = "") {
  const d = document.createElement("div");
  const c = document.createElement("code");
  c.textContent = text;
  if (cls) d.className = cls;
  d.append(c);
  return d;
}

async function main() {
  await init();
  $("version").textContent = `v${version()}`;

  document.querySelectorAll('input[name="tpl"]').forEach((r) =>
    r.addEventListener("change", () => { $("tplFile").hidden = r.value !== "file" || !r.checked; }));

  $("dataFile").addEventListener("change", async () => {
    const f = $("dataFile").files[0];
    if (f) $("dataText").value = await f.text();
  });

  $("inspectBtn").addEventListener("click", (e) => busy(e.target, async () => {
    setStatus("Reading template…");
    renderFields(inspect(await templateBytes()));
    setStatus("");
  }));

  $("mergeBtn").addEventListener("click", (e) => busy(e.target, async () => {
    const data = $("dataText").value.trim();
    if (!data) throw new Error("Paste or choose JSON / YAML data first.");
    setStatus("Reading template…");
    const tpl = await templateBytes();
    setStatus("Merging…");
    const { pptx, report } = merge(tpl, data, "auto", $("strict").checked, await imageMap());
    const mode = document.querySelector('input[name="out"]:checked').value;
    const tplMode = document.querySelector('input[name="tpl"]:checked').value;
    const msg = await deliver(pptx, mode, report.output_slides, tplMode);
    setStatus(`${msg} ${report.output_slides} slides, ${report.replacements} fields filled.`, "ok");
    setWarnings(report.warnings);
  }));

  if (!inOffice) {
    document.querySelector('input[name="tpl"][value="file"]').checked = true;
    $("tplFile").hidden = false;
    document.querySelector('input[name="out"][value="download"]').checked = true;
    setStatus("Running outside PowerPoint: upload a template and download the result.");
  }
}

// office.js is loaded by the page; outside Office, Office.onReady still resolves (host = null).
const ready = typeof Office !== "undefined" && Office.onReady ? Office.onReady() : Promise.resolve({});
ready.then((info) => {
  inOffice = !!(info && info.host);
  return main();
}).catch((e) => setStatus(`Failed to start: ${e.message || e}`, "err"));
