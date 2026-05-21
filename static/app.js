const form = document.getElementById("processForm");
const sourceFile = document.getElementById("sourceFile");
const allocationFiles = document.getElementById("allocationFiles");
const sourceName = document.getElementById("sourceName");
const allocationName = document.getElementById("allocationName");
const submitButton = document.getElementById("submitButton");
const resetButton = document.getElementById("resetButton");
const message = document.getElementById("message");
const runtimeStatus = document.getElementById("runtimeStatus");
const resultBody = document.getElementById("resultBody");
const zipLink = document.getElementById("zipLink");

const kpis = {
  fileCount: document.getElementById("fileCount"),
  filledRows: document.getElementById("filledRows"),
  hashRows: document.getElementById("hashRows"),
  filledGroups: document.getElementById("filledGroups"),
};

sourceFile.addEventListener("change", () => {
  sourceName.textContent = sourceFile.files[0]?.name || "选择 .xlsx 文件";
});

allocationFiles.addEventListener("change", () => {
  allocationName.textContent = fileListText(allocationFiles.files, "可一次选择多个文件");
});

resetButton.addEventListener("click", () => {
  setMessage("");
  setStatus("待处理");
  clearResults();
});

form.addEventListener("submit", async (event) => {
  event.preventDefault();
  if (!sourceFile.files.length || !allocationFiles.files.length) {
    setMessage("请先选择原表和 Allocation 文件。", true);
    return;
  }

  setStatus("处理中", "running");
  setMessage("文件上传处理中...");
  submitButton.disabled = true;
  clearResults(false);

  const formData = new FormData();
  formData.append("source", sourceFile.files[0]);
  Array.from(allocationFiles.files).forEach((file) => {
    formData.append("allocations", file);
  });

  try {
    const response = await fetch("/api/process", {
      method: "POST",
      body: formData,
    });
    const payload = await response.json();
    if (!response.ok || !payload.ok) {
      throw new Error(payload.message || "处理失败");
    }
    renderResults(payload);
    setStatus("处理完成", "success");
    setMessage(`已生成 ${payload.results.length} 个结果文件。`);
  } catch (error) {
    setStatus("处理失败", "error");
    setMessage(error.message, true);
  } finally {
    submitButton.disabled = false;
  }
});

function fileListText(files, emptyText) {
  if (!files.length) return emptyText;
  if (files.length === 1) return files[0].name;
  return Array.from(files).map((file) => file.name).join("、");
}

function setMessage(text, isError = false) {
  message.textContent = text;
  message.classList.toggle("error", isError);
}

function setStatus(text, state = "") {
  runtimeStatus.textContent = text;
  runtimeStatus.className = `status-pill ${state}`.trim();
}

function clearResults(resetKpi = true) {
  resultBody.innerHTML = '<tr class="empty-row"><td colspan="6">暂无结果</td></tr>';
  zipLink.classList.add("hidden");
  zipLink.removeAttribute("href");
  if (resetKpi) {
    setKpis({ fileCount: 0, filledRows: 0, hashRows: 0, filledGroups: 0 });
  }
}

function renderResults(payload) {
  const rows = payload.results || [];
  resultBody.innerHTML = "";
  rows.forEach((item) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td title="${escapeAttr(item.inputName)}">${escapeHtml(item.inputName)}</td>
      <td>${escapeHtml(item.outputHeader)} (${item.outputColumn})</td>
      <td>${item.filledRows}</td>
      <td>${item.hashRows}</td>
      <td>${item.filledGroups}</td>
      <td><a class="download-link" href="${item.downloadUrl}">下载</a></td>
    `;
    resultBody.appendChild(tr);
  });

  const totals = rows.reduce(
    (acc, item) => {
      acc.fileCount += 1;
      acc.filledRows += item.filledRows;
      acc.hashRows += item.hashRows;
      acc.filledGroups += item.filledGroups;
      return acc;
    },
    { fileCount: 0, filledRows: 0, hashRows: 0, filledGroups: 0 },
  );
  setKpis(totals);

  if (payload.zipUrl) {
    zipLink.href = payload.zipUrl;
    zipLink.classList.remove("hidden");
  }
}

function setKpis(values) {
  Object.entries(values).forEach(([key, value]) => {
    kpis[key].textContent = String(value);
  });
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function escapeAttr(value) {
  return escapeHtml(value).replaceAll("`", "&#096;");
}

for (const dropZone of document.querySelectorAll(".drop-zone")) {
  dropZone.addEventListener("dragover", (event) => {
    event.preventDefault();
    dropZone.classList.add("dragging");
  });
  dropZone.addEventListener("dragleave", () => {
    dropZone.classList.remove("dragging");
  });
  dropZone.addEventListener("drop", () => {
    dropZone.classList.remove("dragging");
  });
}
