"use strict";

const byId = (id) => document.getElementById(id);
const input = byId("files");
const list = byId("file-list");
const drop = byId("drop");
const run = byId("run");
const clear = byId("clear");
const notice = byId("notice");
const results = byId("results");
const maxSize = 10 * 1024 * 1024;
let files = [];
let busy = false;
let detailView;
const detailPlatform = byId("detail-platform");
const detailPrevious = byId("detail-prev");
const detailNext = byId("detail-next");
const detailStatus = byId("detail-status");

function renderFiles() {
  list.replaceChildren();
  for (const entry of files) {
    const item = byId("file-template").content.cloneNode(true);
    item.querySelector(".file-name").textContent = entry.file.name;
    const size = new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 1 }).format(entry.file.size / 1024);
    item.querySelector(".file-state").textContent = [`${size} KB`, entry.status, entry.detected]
      .filter(Boolean).join(" · ");
    const select = item.querySelector("select");
    select.value = entry.platform;
    select.disabled = busy;
    select.addEventListener("change", () => {
      entry.platform = select.value;
      entry.status = "待汇总";
      entry.detected = "";
      select.closest("li").querySelector(".file-state").textContent = `${size} KB · 待汇总`;
      results.hidden = true;
      notice.textContent = "";
    });
    const remove = item.querySelector(".remove");
    remove.disabled = busy;
    remove.addEventListener("click", () => {
      files = files.filter((current) => current !== entry);
      results.hidden = true;
      notice.textContent = "";
      renderFiles();
    });
    list.append(item);
  }
  input.disabled = busy;
  run.disabled = busy || !files.length;
  clear.disabled = busy || !files.length;
}

function addFiles(incoming) {
  if (busy) return;
  const warnings = [];
  for (const file of incoming) {
    if (!file.name.toLowerCase().endsWith(".xlsx") || file.size > maxSize) {
      warnings.push(`${file.name}：请选择不超过 10 MB 的 .xlsx 文件。`);
      continue;
    }
    files.push({ file, platform: "", status: "待汇总", detected: "" });
    results.hidden = true;
  }
  notice.textContent = warnings.join(" ");
  renderFiles();
}

input.addEventListener("change", () => {
  addFiles(input.files);
  input.value = "";
});
drop.addEventListener("dragover", (event) => {
  event.preventDefault();
  if (!busy) drop.classList.add("dragging");
});
drop.addEventListener("dragleave", () => drop.classList.remove("dragging"));
drop.addEventListener("drop", (event) => {
  event.preventDefault();
  drop.classList.remove("dragging");
  addFiles(event.dataTransfer.files);
});
clear.addEventListener("click", () => {
  files = [];
  results.hidden = true;
  notice.textContent = "";
  renderFiles();
});

function table(target, records, columns, keys, emptyMessage, captionText) {
  target.replaceChildren();
  if (!records.length) {
    target.textContent = emptyMessage;
    return;
  }
  const table = document.createElement("table");
  if (captionText) table.createCaption().textContent = captionText;
  const header = table.createTHead().insertRow();
  for (const key of keys) {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = columns[key];
    header.append(cell);
  }
  const body = table.createTBody();
  for (const record of records) {
    const row = body.insertRow();
    for (const key of keys) row.insertCell().textContent = record[key] ?? "";
  }
  target.append(table);
}

function showResults(data) {
  const total = data.summary.at(-1);
  const metrics = [
    ["成功读取文件", data.read_files], ["有效订单行", total.rows],
    ["导入金额合计（元）", total.amount], ["异常数据行", data.abnormal_rows],
  ];
  byId("metrics").replaceChildren(...metrics.map(([label, value]) => {
    const item = document.createElement("div");
    const term = document.createElement("dt");
    const number = document.createElement("dd");
    term.textContent = label;
    number.textContent = value;
    item.append(term, number);
    return item;
  }));
  const summaryColumns = {
    platform: "平台", basis: "金额口径", rows: "订单行数", amount: "金额（元）",
    refunds: "已退款行数", cancellations: "已取消行数",
  };
  table(byId("summary"), data.summary, summaryColumns, Object.keys(summaryColumns));
  detailView = { url: data.detail_url, keys: data.detail_keys, columns: data.detail_columns };
  detailPlatform.value = "";
  renderDetails(data.detail_page);
  table(byId("issues"), data.issues, data.issue_columns, data.issue_keys, "未发现异常。",
    `显示 ${data.issues.length} / ${data.issue_count} 条异常记录`);
  byId("download").href = data.download;
  results.hidden = false;
}

function renderDetails(data) {
  detailView.page = data.page;
  detailView.pages = Math.max(1, Math.ceil(data.total / data.page_size));
  detailPrevious.disabled = data.page <= 1;
  detailNext.disabled = data.page >= detailView.pages;
  const first = (data.page - 1) * data.page_size + 1;
  detailStatus.textContent = `第 ${data.page} / ${detailView.pages} 页，共 ${data.total} 行`;
  table(byId("details"), data.details, detailView.columns, detailView.keys, "该平台没有有效订单。",
    `显示第 ${first}–${first + data.details.length - 1} 行`);
}

async function loadDetails(page) {
  const view = detailView;
  const params = new URLSearchParams({ platform: detailPlatform.value, page });
  detailPlatform.disabled = detailPrevious.disabled = detailNext.disabled = true;
  byId("details").replaceChildren();
  detailStatus.textContent = "正在加载明细…";
  try {
    const response = await fetch(`${view.url}?${params}`);
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "加载失败");
    if (detailView === view) renderDetails(data);
  } catch (error) {
    if (detailView === view) detailStatus.textContent = error.message;
  } finally {
    if (detailView === view) detailPlatform.disabled = false;
  }
}

detailPlatform.addEventListener("change", () => loadDetails(1));
detailPrevious.addEventListener("click", () => loadDetails(detailView.page - 1));
detailNext.addEventListener("click", () => loadDetails(detailView.page + 1));

run.addEventListener("click", async () => {
  const form = new FormData();
  for (const entry of files) {
    form.append("files", entry.file);
    form.append("platform", entry.platform);
  }
  busy = true;
  results.hidden = true;
  notice.textContent = "正在读取订单文件…";
  renderFiles();
  try {
    const response = await fetch("/api/import", { method: "POST", body: form });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error || "请求失败");
    data.files.forEach((file, index) => {
      files[index].status = `${file.status} · ${file.rows} 行`;
      files[index].detected = file.platform;
    });
    showResults(data);
    notice.textContent = data.issue_count ? "处理完成。请在异常数据中查看原因。" : "汇总完成。";
  } catch (error) {
    notice.textContent = `无法完成汇总。${error.message}`;
  } finally {
    busy = false;
    renderFiles();
  }
});

byId("startup-help").hidden = true;
byId("upload-panel").hidden = false;
