(() => {
  "use strict";

  // Upload ONE workbook  ->  File Name  ->  EXPORT  ->  Download
  const state = { batchId: null, workbook: null, jobId: null, logLen: 0, polling: null, log: [] };
  const $ = (id) => document.getElementById(id);
  const el = {
    dz: $("dz-workbook"), input: $("input-workbook"), btnUpload: $("btn-workbook"), btnReplace: $("btn-replace"),
    card: $("workbook-card"), dot: $("wb-dot"), name: $("wb-name"), sub: $("wb-sub"),
    details: $("wb-details"), detailsSummary: $("wb-details-summary"), body: $("wb-body"),
    outName: $("output-name"), btnExport: $("btn-export"), status: $("export-status"),
    progress: $("progress-block"), progFill: $("progress-fill"), progNow: $("progress-now"),
    pResult: $("panel-result"), resIcon: $("result-icon"), resTitle: $("result-title"), resSub: $("result-sub"),
    stats: $("stats"), btnDownload: $("btn-download"),
    failedBlock: $("failed-block"), failedList: $("failed-list"), unitsBody: $("units-body"),
    checksSummary: $("checks-summary"), checkList: $("check-list"), logFinal: $("log-final"),
    errBanner: $("error-banner"), errMsg: $("error-message"), btnErrClose: $("btn-error-close"),
  };

  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  function showError(msg) {
    el.errMsg.textContent = msg;
    el.errBanner.hidden = false;
    el.errBanner.scrollIntoView({ behavior: "smooth", block: "center" });
  }
  function clearError() { el.errBanner.hidden = true; }
  el.btnErrClose.addEventListener("click", clearError);

  async function api(url, opts) {
    let resp;
    try { resp = await fetch(url, opts); }
    catch (e) { throw new Error("Could not reach the tool. Is it still running?"); }
    let data = {};
    try { data = await resp.json(); } catch (e) { /* ignore */ }
    if (!resp.ok) throw new Error(data.error || ("Request failed (" + resp.status + ")."));
    return data;
  }

  // ---------------- upload (one workbook) ----------------
  async function uploadWorkbook(files) {
    const list = Array.from(files || []);
    if (!list.length) return;
    if (list.length > 1) { showError("Please upload ONE Excel workbook — it can contain many tracer worksheets."); return; }
    clearError();
    el.pResult.hidden = true;
    const fd = new FormData();
    if (state.batchId) fd.append("batch_id", state.batchId);
    fd.append("file", list[0]);
    el.status.textContent = "Reading " + list[0].name + "…";
    el.btnExport.disabled = true;
    try {
      const data = await api("/api/workbook", { method: "POST", body: fd });
      state.batchId = data.batch_id;
      state.workbook = data.workbook;
    } catch (e) { showError(e.message); }
    render();
  }

  el.btnUpload.addEventListener("click", () => el.input.click());
  el.btnReplace.addEventListener("click", () => el.input.click());
  el.input.addEventListener("change", () => { uploadWorkbook(el.input.files); el.input.value = ""; });
  ["dragenter", "dragover"].forEach((ev) => el.dz.addEventListener(ev, (e) => { e.preventDefault(); el.dz.classList.add("drag"); }));
  ["dragleave", "drop"].forEach((ev) => el.dz.addEventListener(ev, (e) => { e.preventDefault(); el.dz.classList.remove("drag"); }));
  el.dz.addEventListener("drop", (e) => uploadWorkbook(e.dataTransfer.files));
  el.dz.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); el.input.click(); } });

  // ---------------- render ----------------
  function render() {
    const wb = state.workbook;
    el.card.hidden = !wb;
    el.dz.hidden = !!wb;
    if (!wb) {
      el.btnExport.disabled = true;
      el.status.textContent = "Upload the Excel file to begin.";
      return;
    }
    const tracers = wb.tracers || [];
    const skipped = wb.skipped || [];
    const ok = tracers.filter((t) => t.ok);
    const bad = tracers.length - ok.length;
    const findings = ok.reduce((a, t) => a + (t.findings || 0), 0);
    const good = !wb.error && ok.length > 0;

    el.name.textContent = wb.filename;
    el.dot.classList.toggle("bad", !good);
    el.sub.classList.toggle("err", !good);
    if (wb.error) el.sub.textContent = wb.error;
    else if (!tracers.length) el.sub.textContent = "No Nursing Tracer worksheet was found in this workbook.";
    else el.sub.textContent = ok.length + " tracer worksheet" + (ok.length === 1 ? "" : "s") + " detected" +
      (bad ? " · " + bad + " with errors" : "") + (skipped.length ? " · " + skipped.length + " skipped" : "");

    el.details.hidden = !tracers.length && !skipped.length;
    el.detailsSummary.textContent = "Show worksheets (" + (tracers.length + skipped.length) + ")";
    let rows = tracers.map((t) => {
      let issues = "";
      (t.errors || []).forEach((m) => { issues += '<span class="issue err">' + esc(m) + "</span>"; });
      if (t.same_unit) issues += '<span class="issue warn">The same unit appears in another worksheet.</span>';
      (t.warnings || []).forEach((m) => { issues += '<span class="issue warn">' + esc(m) + "</span>"; });
      const badge = !t.ok ? ["badge-err", "Error"] : (t.same_unit || (t.warnings || []).length) ? ["badge-warn", "Tracer · check"] : ["badge-ok", "Tracer"];
      return "<tr><td><span dir=\"auto\">" + esc(t.sheet) + "</span>" + issues + "</td>" +
        '<td class="unit-cell" dir="auto">' + esc(t.unit || "—") + "</td>" +
        '<td class="c-right">' + esc(t.score_text || "—") + "</td>" +
        '<td class="c-right">' + (t.ok ? t.findings : "—") + "</td>" +
        '<td><span class="badge ' + badge[0] + '">' + badge[1] + "</span></td></tr>";
    }).join("");
    rows += skipped.map((s) =>
      '<tr class="row-skipped"><td><span dir="auto">' + esc(s.sheet) + '</span><span class="issue">' + esc(s.reason) + "</span></td>" +
      '<td>—</td><td class="c-right">—</td><td class="c-right">—</td><td><span class="badge badge-muted">Skipped</span></td></tr>').join("");
    el.body.innerHTML = rows;

    el.btnExport.disabled = !good || !!state.polling;
    if (state.polling) return;
    if (good) el.status.innerHTML = "<b>" + ok.length + "</b> unit" + (ok.length === 1 ? "" : "s") +
      " · <b>" + findings + "</b> findings ready to export" +
      (bad ? ' · <span class="txt-err">' + bad + " worksheet(s) with errors will be left out</span>" : "");
    else el.status.textContent = "This workbook cannot be exported — see the message above.";
  }

  // ---------------- export ----------------
  el.btnExport.addEventListener("click", async () => {
    clearError();
    let job;
    try {
      job = await api("/api/export", {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ batch_id: state.batchId, output_name: el.outName.value }),
      });
    } catch (e) { showError(e.message); return; }
    state.jobId = job.job_id;
    state.logLen = 0;
    state.log = [];
    el.pResult.hidden = true;
    el.progress.hidden = false;
    el.progFill.style.width = "0%";
    el.progNow.textContent = "Starting…";
    el.status.textContent = "Exporting…";
    state.polling = setInterval(poll, 300);
    render();
  });

  async function poll() {
    let data;
    try { data = await api("/api/job/" + state.jobId + "?since=" + state.logLen); }
    catch (e) { stopPolling(); showError(e.message); return; }
    state.log.push(...data.log);
    state.logLen = data.log_len;
    const total = Math.max(1, data.total);
    let pct = (data.current / total) * 85;
    if (data.stage === "writing") pct = 90;
    if (data.stage === "validating") pct = 96;
    if (data.stage === "done") pct = 100;
    el.progFill.style.width = pct + "%";
    if (data.stage === "processing") el.progNow.textContent = "Processing " + data.current + " of " + data.total + " — worksheet " + data.current_file;
    else if (data.stage === "writing") el.progNow.textContent = "Filling the Tracer Summary template…";
    else if (data.stage === "validating") el.progNow.textContent = "Checking the exported file…";
    if (data.status !== "running") { stopPolling(); showResult(data); }
  }

  function stopPolling() { clearInterval(state.polling); state.polling = null; render(); }

  function stat(num, label, err) {
    return '<div class="stat"><div class="stat-num' + (err ? " err" : "") + '">' + num + '</div><div class="stat-label">' + label + "</div></div>";
  }

  function showResult(data) {
    const r = data.result || {};
    el.progress.hidden = true;
    el.pResult.classList.remove("bad", "partial");
    el.logFinal.innerHTML = state.log.map((e) => '<div class="l-' + e.t + '">' + esc(e.m) + "</div>").join("");

    if (data.status !== "done") {
      el.pResult.classList.add("bad");
      el.resIcon.textContent = "!";
      el.resTitle.textContent = "EXPORT FAILED";
      el.resSub.textContent = r.message || "See the processing log below.";
      el.stats.innerHTML = stat(0, "units exported") + stat(r.errors || 0, "errors", true);
      el.btnDownload.hidden = true;
    } else {
      const partial = !r.success || r.errors > 0;
      if (partial) el.pResult.classList.add("partial");
      el.resIcon.textContent = partial ? "!" : "✓";
      el.resTitle.textContent = r.success && !r.errors ? "TRACER SUMMARY EXPORTED SUCCESSFULLY"
        : (r.success ? "EXPORTED — SOME WORKSHEETS WERE LEFT OUT" : "EXPORTED — PLEASE REVIEW THE CHECKS");
      el.resSub.textContent = "All output checks: " + r.checks_passed + " of " + r.checks_total + " passed" +
        (r.warnings ? " · " + r.warnings + " warning(s) in the log" : "");
      el.stats.innerHTML = stat(r.files_processed, "tracer worksheets") + stat(r.findings, "findings extracted") +
        stat(r.errors, r.errors === 1 ? "error" : "errors", r.errors > 0) + stat(r.rows, "unit rows written");
      el.btnDownload.hidden = false;
      el.btnDownload.href = r.download_url;
      el.btnDownload.textContent = "DOWNLOAD " + r.download_name;
      el.btnDownload.setAttribute("download", r.download_name);
      el.unitsBody.innerHTML = (r.units || []).map((u) =>
        "<tr><td dir=\"auto\"><b>" + esc(u.unit) + '</b></td><td class="c-right">' + esc(u.score) + '</td><td class="c-right">' + u.findings + '</td><td dir="auto">' + esc(u.file) + "</td></tr>").join("");
      el.checksSummary.textContent = "Output checks (" + r.checks_passed + "/" + r.checks_total + " passed)";
      el.checkList.innerHTML = (r.checks || []).map((c) => '<li class="' + (c.ok ? "ok" : "bad") + '">' + esc(c.m) + "</li>").join("");
    }
    const failed = r.failed || [];
    el.failedBlock.hidden = !failed.length;
    el.failedList.innerHTML = failed.map((f) => "<li><b>" + esc(f.filename) + "</b> — " + esc((f.errors || []).join("; ")) + "</li>").join("");
    el.status.textContent = data.status === "done" ? "Done — download the file below." : "Export failed.";
    el.pResult.hidden = false;
    el.pResult.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  el.outName.addEventListener("input", () => {
    const v = el.outName.value.replace(/[\\/:*?"<>|]/g, "");
    if (v !== el.outName.value) el.outName.value = v;
  });

  render();
})();
