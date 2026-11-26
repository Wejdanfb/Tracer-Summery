(() => {
  "use strict";

  // Upload one or MANY workbooks  ->  File Name  ->  EXPORT  ->  Download
  const state = { batchId: null, workbooks: [], jobId: null, logLen: 0, polling: null, log: [] };
  const $ = (id) => document.getElementById(id);
  const el = {
    dz: $("dz-workbook"), input: $("input-workbook"), btnUpload: $("btn-workbook"),
    block: $("wb-block"), count: $("wb-count"), list: $("wb-list"),
    btnAddMore: $("btn-add-more"), btnClear: $("btn-clear"),
    outName: $("output-name"), btnExport: $("btn-export"), status: $("export-status"),
    progress: $("progress-block"), progFill: $("progress-fill"), progNow: $("progress-now"),
    pResult: $("panel-result"), resIcon: $("result-icon"), resTitle: $("result-title"), resSub: $("result-sub"),
    stats: $("stats"), btnDownload: $("btn-download"),
    failedBlock: $("failed-block"), failedList: $("failed-list"), unitsBody: $("units-body"),
    skippedSummary: $("skipped-summary"), skippedList: $("skipped-list"),
    checksSummary: $("checks-summary"), checkList: $("check-list"), logFinal: $("log-final"),
    errBanner: $("error-banner"), errMsg: $("error-message"), btnErrClose: $("btn-error-close"),
  };

  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const plural = (n, one, many) => n + " " + (n === 1 ? one : (many || one + "s"));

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

  function apply(data) {
    state.batchId = data.batch_id;
    state.workbooks = data.workbooks || [];
    render();
  }

  // ---------------- upload (one or many workbooks) ----------------
  async function uploadWorkbooks(files) {
    const list = Array.from(files || []);
    if (!list.length) return;
    clearError();
    el.pResult.hidden = true;
    const fd = new FormData();
    if (state.batchId) fd.append("batch_id", state.batchId);
    list.forEach((f) => fd.append("files", f));          // every selected workbook, same field
    el.status.textContent = "Reading " + plural(list.length, "file") + "…";
    el.btnExport.disabled = true;
    try {
      const data = await api("/api/workbooks", { method: "POST", body: fd });
      apply(data);
      if (data.rejected && data.rejected.length) showError("Skipped: " + data.rejected.join(", "));
    } catch (e) { showError(e.message); render(); }
  }

  async function removeWorkbook(id) {
    try { apply(await api("/api/workbooks/" + state.batchId + "/" + id, { method: "DELETE" })); }
    catch (e) { showError(e.message); }
  }

  async function clearAll() {
    if (!state.batchId) return;
    try { apply(await api("/api/workbooks/" + state.batchId + "/clear", { method: "POST" })); }
    catch (e) { showError(e.message); }
    el.pResult.hidden = true;
  }

  el.btnUpload.addEventListener("click", () => el.input.click());
  el.btnAddMore.addEventListener("click", () => el.input.click());
  el.btnClear.addEventListener("click", clearAll);
  el.input.addEventListener("change", () => { uploadWorkbooks(el.input.files); el.input.value = ""; });
  ["dragenter", "dragover"].forEach((ev) => el.dz.addEventListener(ev, (e) => { e.preventDefault(); el.dz.classList.add("drag"); }));
  ["dragleave", "drop"].forEach((ev) => el.dz.addEventListener(ev, (e) => { e.preventDefault(); el.dz.classList.remove("drag"); }));
  el.dz.addEventListener("drop", (e) => uploadWorkbooks(e.dataTransfer.files));
  el.dz.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); el.input.click(); } });
  el.list.addEventListener("click", (e) => {
    const b = e.target.closest("button[data-remove]");
    if (b) removeWorkbook(b.dataset.remove);
  });

  // ---------------- render ----------------
  function sheetRows(wb) {
    let rows = (wb.tracers || []).map((t) => {
      let issues = "";
      (t.errors || []).forEach((m) => { issues += '<span class="issue err">' + esc(m) + "</span>"; });
      if (t.same_unit_in && t.same_unit_in.length) issues += '<span class="issue warn">Same unit also in: ' + esc(t.same_unit_in.join(", ")) + "</span>";
      (t.warnings || []).forEach((m) => { issues += '<span class="issue warn">' + esc(m) + "</span>"; });
      const badge = !t.ok ? ["badge-err", "Error"] : ((t.same_unit_in || []).length || (t.warnings || []).length) ? ["badge-warn", "Tracer · check"] : ["badge-ok", "Tracer"];
      return "<tr><td><span dir=\"auto\">" + esc(t.sheet) + "</span>" + issues + "</td>" +
        '<td class="unit-cell" dir="auto">' + esc(t.unit || "—") + "</td>" +
        '<td class="c-right">' + esc(t.score_text || "—") + "</td>" +
        '<td class="c-right">' + (t.ok ? t.findings : "—") + "</td>" +
        '<td><span class="badge ' + badge[0] + '">' + badge[1] + "</span></td></tr>";
    }).join("");
    rows += (wb.skipped || []).map((s) =>
      '<tr class="row-skipped"><td><span dir="auto">' + esc(s.sheet) + '</span><span class="issue">' + esc(s.reason) + "</span></td>" +
      '<td>—</td><td class="c-right">—</td><td class="c-right">—</td><td><span class="badge badge-muted">Skipped</span></td></tr>').join("");
    return rows;
  }

  function render() {
    const wbs = state.workbooks;
    el.block.hidden = wbs.length === 0;
    el.dz.hidden = wbs.length > 0;
    let nOk = 0, nBad = 0, nSkip = 0, findings = 0, badFiles = 0;
    el.list.innerHTML = wbs.map((wb) => {
      const tracers = wb.tracers || [];
      const ok = tracers.filter((t) => t.ok);
      const bad = tracers.length - ok.length;
      const f = ok.reduce((a, t) => a + (t.findings || 0), 0);
      nOk += ok.length; nBad += bad; nSkip += (wb.skipped || []).length; findings += f;
      const good = !wb.error && ok.length > 0;
      if (!good) badFiles++;
      let sub;
      if (wb.error) sub = esc(wb.error);
      else if (!tracers.length) sub = "No Nursing Tracer worksheet found in this workbook.";
      else sub = plural(ok.length, "tracer worksheet") + " · " + f + " findings" +
        (bad ? " · " + bad + " with errors" : "") + ((wb.skipped || []).length ? " · " + (wb.skipped || []).length + " skipped" : "");
      const dup = wb.duplicate_of ? '<div class="workbook-sub warn">Duplicate file detected: same content as ' + esc(wb.duplicate_of) + ". Remove it, or keep it to include its units twice.</div>" : "";
      const total = tracers.length + (wb.skipped || []).length;
      return '<div class="workbook-card">' +
        '<div class="workbook-head"><span class="status-dot' + (good ? "" : " bad") + '"></span>' +
        '<div class="workbook-text"><div class="workbook-name" dir="auto">' + esc(wb.filename) + "</div>" +
        '<div class="workbook-sub' + (good ? "" : " err") + '">' + sub + "</div>" + dup + "</div>" +
        '<button type="button" class="icon-btn remove" title="Remove this file" aria-label="Remove ' + esc(wb.filename) + '" data-remove="' + esc(wb.id) + '">×</button></div>' +
        (total ? '<details class="details details-inline"><summary>Show worksheets (' + total + ')</summary><div class="table-wrap"><table class="file-table">' +
          '<thead><tr><th>Worksheet</th><th>Unit (C6)</th><th class="c-right">Final score</th><th class="c-right">Findings</th><th>Status</th></tr></thead>' +
          "<tbody>" + sheetRows(wb) + "</tbody></table></div></details>" : "") +
        "</div>";
    }).join("");
    el.count.textContent = plural(wbs.length, "file") + " · " + plural(nOk + nBad, "tracer worksheet") + (nBad ? " (" + nBad + " with errors)" : "");

    el.btnExport.disabled = nOk === 0 || !!state.polling;
    if (state.polling) return;
    if (!wbs.length) el.status.textContent = "Upload the Excel files to begin.";
    else if (!nOk) el.status.textContent = "No valid tracer worksheet found yet — check the files above.";
    else el.status.innerHTML = "<b>" + plural(nOk, "unit") + "</b> from <b>" + plural(wbs.length - badFiles, "workbook") + "</b> · <b>" +
      findings + "</b> findings ready to export" + (nSkip ? " · " + nSkip + " non-tracer worksheet(s) skipped" : "") +
      (nBad ? ' · <span class="txt-err">' + nBad + " worksheet(s) with errors will be left out</span>" : "");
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
    if (data.stage === "processing") el.progNow.textContent = data.total ? ("Processing " + data.current + " of " + data.total + " — " + data.current_file) : "Opening the workbooks…";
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
    const statsHtml = stat(r.files_uploaded || 0, "files uploaded") + stat(r.workbooks_processed || 0, "workbooks processed") +
      stat(r.tracers_detected || 0, "tracer worksheets detected") + stat(r.skipped || 0, "non-tracer worksheets skipped") +
      stat(r.findings || 0, "findings extracted") + stat(r.errors || 0, r.errors === 1 ? "error" : "errors", (r.errors || 0) > 0);

    if (data.status !== "done") {
      el.pResult.classList.add("bad");
      el.resIcon.textContent = "!";
      el.resTitle.textContent = "EXPORT FAILED";
      el.resSub.textContent = r.message || "See the processing log below.";
      el.stats.innerHTML = statsHtml;
      el.btnDownload.hidden = true;
    } else {
      const partial = !r.success || r.errors > 0;
      if (partial) el.pResult.classList.add("partial");
      el.resIcon.textContent = partial ? "!" : "✓";
      el.resTitle.textContent = r.success && !r.errors ? "TRACER SUMMARY EXPORTED SUCCESSFULLY"
        : (r.success ? "EXPORTED — SOME WORKSHEETS WERE LEFT OUT" : "EXPORTED — PLEASE REVIEW THE CHECKS");
      el.resSub.textContent = plural(r.rows, "unit row") + " in one summary · output checks: " + r.checks_passed + " of " + r.checks_total + " passed" +
        (r.warnings ? " · " + r.warnings + " warning(s) in the log" : "");
      el.stats.innerHTML = statsHtml;
      el.btnDownload.hidden = false;
      el.btnDownload.href = r.download_url;
      el.btnDownload.textContent = "DOWNLOAD " + r.download_name;
      el.btnDownload.setAttribute("download", r.download_name);
      el.unitsBody.innerHTML = (r.units || []).map((u) =>
        "<tr><td dir=\"auto\"><b>" + esc(u.unit) + '</b></td><td class="c-right">' + esc(u.score) + '</td><td class="c-right">' + u.findings + '</td><td dir="auto">' + esc(u.file) + "</td></tr>").join("");
      el.checksSummary.textContent = "Output checks (" + r.checks_passed + "/" + r.checks_total + " passed)";
      el.checkList.innerHTML = (r.checks || []).map((c) => '<li class="' + (c.ok ? "ok" : "bad") + '">' + esc(c.m) + "</li>").join("");
    }
    const sk = r.skipped_list || [];
    el.skippedSummary.textContent = "Skipped worksheets (" + sk.length + ")";
    el.skippedList.innerHTML = sk.length ? sk.map((s) => "<li><b>" + esc(s.workbook) + " › " + esc(s.sheet) + "</b> — " + esc(s.reason) + "</li>").join("") : "<li>None</li>";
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
