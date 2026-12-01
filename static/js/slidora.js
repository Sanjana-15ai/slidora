(function () {
  const savedTheme = localStorage.getItem("slidora-theme") || "light";
  document.documentElement.setAttribute("data-theme", savedTheme);
  const btn = document.getElementById("themeToggle");
  if (btn) {
    btn.addEventListener("click", () => {
      const next = document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark";
      document.documentElement.setAttribute("data-theme", next);
      localStorage.setItem("slidora-theme", next);
    });
  }
})();

const docDropZone = document.getElementById("docDropZone");
const documentsInput = document.getElementById("documentsInput");
const docFileList = document.getElementById("docFileList");

if (docDropZone && documentsInput) {
  docDropZone.addEventListener("click", () => documentsInput.click());
  docDropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    docDropZone.classList.add("dragover");
  });
  docDropZone.addEventListener("dragleave", () => docDropZone.classList.remove("dragover"));
  docDropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    docDropZone.classList.remove("dragover");
    if (e.dataTransfer.files.length) {
      documentsInput.files = e.dataTransfer.files;
      renderSelectedDocs();
    }
  });
  documentsInput.addEventListener("change", renderSelectedDocs);
}

function renderSelectedDocs() {
  if (!docFileList || !documentsInput) return;
  docFileList.innerHTML = "";
  Array.from(documentsInput.files).slice(0, 10).forEach((f) => {
    const span = document.createElement("span");
    span.className = "chip";
    span.textContent = f.name;
    docFileList.appendChild(span);
  });
}

// ---- Visuals: upload your own images ----
const imageDropZone = document.getElementById("imageDropZone");
const customImagesInput = document.getElementById("customImagesInput");
const imagePreviewGrid = document.getElementById("imagePreviewGrid");
const imageModeSelect = document.getElementById("imageModeSelect");
const MAX_CUSTOM_IMAGES = 20;
const ALLOWED_IMG = ["image/png", "image/jpeg", "image/webp"];
let pickedImages = [];

function syncImageInput() {
  if (!customImagesInput) return;
  const dt = new DataTransfer();
  pickedImages.forEach((f) => dt.items.add(f));
  customImagesInput.files = dt.files;
}

function addImages(fileList) {
  let skipped = 0;
  Array.from(fileList).forEach((f) => {
    const okType = ALLOWED_IMG.includes(f.type) || /\.(png|jpe?g|webp)$/i.test(f.name);
    const dup = pickedImages.some((p) => p.name === f.name && p.size === f.size);
    if (!okType || dup || pickedImages.length >= MAX_CUSTOM_IMAGES) {
      skipped++;
      return;
    }
    pickedImages.push(f);
  });
  syncImageInput();
  renderImagePreviews();
  const hint = document.getElementById("imageUploadHint");
  if (hint) hint.textContent = skipped ? `${skipped} file(s) skipped (unsupported, duplicate, or over ${MAX_CUSTOM_IMAGES} limit).` : "";
}

function removePickedImage(idx) {
  pickedImages.splice(idx, 1);
  syncImageInput();
  renderImagePreviews();
}

function renderImagePreviews() {
  if (!imagePreviewGrid) return;
  imagePreviewGrid.innerHTML = "";
  pickedImages.forEach((f, i) => {
    const card = document.createElement("div");
    card.className = "img-preview";
    const img = document.createElement("img");
    img.src = URL.createObjectURL(f);
    img.onload = () => URL.revokeObjectURL(img.src);
    img.alt = f.name;
    const order = document.createElement("span");
    order.className = "img-order";
    order.textContent = i + 1;
    const rm = document.createElement("button");
    rm.type = "button";
    rm.className = "img-remove";
    rm.title = "Remove";
    rm.textContent = "\u00d7";
    rm.addEventListener("click", (e) => {
      e.stopPropagation();
      removePickedImage(i);
    });
    const name = document.createElement("div");
    name.className = "img-name";
    name.textContent = f.name;
    card.append(img, order, rm, name);
    imagePreviewGrid.appendChild(card);
  });
}

if (imageDropZone && customImagesInput) {
  imageDropZone.addEventListener("click", () => customImagesInput.click());
  imageDropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    imageDropZone.classList.add("dragover");
  });
  imageDropZone.addEventListener("dragleave", () => imageDropZone.classList.remove("dragover"));
  imageDropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    imageDropZone.classList.remove("dragover");
    addImages(e.dataTransfer.files);
  });
  customImagesInput.addEventListener("change", () => {
    // Browser replaces the selection on each pick, so merge it into our running list.
    const fresh = Array.from(customImagesInput.files).filter(
      (f) => !pickedImages.some((p) => p.name === f.name && p.size === f.size)
    );
    addImages(fresh);
  });
}

if (imageModeSelect) {
  const toggleUploadSection = () => {
    const sec = document.getElementById("imageUploadSection");
    if (sec) sec.style.display = imageModeSelect.value === "web" ? "none" : "block";
  };
  imageModeSelect.addEventListener("change", toggleUploadSection);
  toggleUploadSection();
}
// ---- end: upload your own images ----

function selectTemplate(tplId, el) {
  document.getElementById("selectedTemplateId").value = tplId;
  document.querySelectorAll(".tpl-option").forEach((node) => node.classList.remove("selected"));
  el.classList.add("selected");
}

function toggleAssetPick(assetId, el) {
  el.classList.toggle("selected");
  const selected = Array.from(document.querySelectorAll(".asset-pick.selected")).map((n) => n.dataset.assetId);
  document.getElementById("selectedAssetIds").value = selected.join(",");
}

async function handleTemplateUpload(fileInput, statusEl) {
  const file = fileInput.files[0];
  if (!file) return;
  if (statusEl) statusEl.textContent = "Uploading & inspecting masters...";
  const fd = new FormData();
  fd.append("file", file);
  const res = await fetch("/api/templates/upload", { method: "POST", body: fd });
  if (!res.ok) {
    alert("Failed to upload template. Please provide a valid .pptx or .potx file.");
    return;
  }
  const data = await res.json();
  if (statusEl) statusEl.textContent = `Uploaded '${data.name}' (${data.layouts_count} layouts)`;
  window.location.reload();
}

const customTemplateUpload = document.getElementById("customTemplateUpload");
if (customTemplateUpload) {
  customTemplateUpload.addEventListener("change", () =>
    handleTemplateUpload(customTemplateUpload, document.getElementById("customTemplateStatus"))
  );
}
const galleryTemplateUpload = document.getElementById("galleryTemplateUpload");
if (galleryTemplateUpload) {
  galleryTemplateUpload.addEventListener("change", () => handleTemplateUpload(galleryTemplateUpload, null));
}

const libraryImageUpload = document.getElementById("libraryImageUpload");
if (libraryImageUpload) {
  libraryImageUpload.addEventListener("change", async () => {
    if (!libraryImageUpload.files.length) return;
    const fd = new FormData();
    Array.from(libraryImageUpload.files).forEach((f) => fd.append("files", f));
    const res = await fetch("/api/assets/upload", { method: "POST", body: fd });
    if (res.ok) window.location.reload();
  });
}

const createDeckForm = document.getElementById("createDeckForm");
if (createDeckForm) {
  createDeckForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const btn = document.getElementById("generateBtn");
    const panel = document.getElementById("progressPanel");
    const stepText = document.getElementById("progressStepText");
    const pctText = document.getElementById("progressPctText");
    const fill = document.getElementById("progressFill");

    btn.disabled = true;
    panel.style.display = "block";

    const fd = new FormData(createDeckForm);
    const res = await fetch("/api/projects/generate", { method: "POST", body: fd });
    if (!res.ok) {
      const err = await res.json();
      alert(err.detail || "Generation failed to start.");
      btn.disabled = false;
      return;
    }
    const { project_id } = await res.json();

    const timer = setInterval(async () => {
      const sRes = await fetch(`/api/projects/${project_id}/status`);
      if (!sRes.ok) return;
      const status = await sRes.json();
      stepText.textContent = status.progress_step;
      pctText.textContent = `${status.progress_pct}%`;
      fill.style.width = `${status.progress_pct}%`;

      if (status.status === "ready") {
        clearInterval(timer);
        window.location.href = `/projects/${project_id}/editor`;
      } else if (status.status === "failed") {
        clearInterval(timer);
        alert("Generation error: " + (status.error_message || "Unknown error"));
        btn.disabled = false;
      }
    }, 1000);
  });
}

async function renameProject(id, currentTitle) {
  const next = prompt("Enter new presentation title:", currentTitle);
  if (!next || next.trim() === currentTitle) return;
  await fetch(`/api/projects/${id}/rename`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ title: next.trim() }),
  });
  window.location.reload();
}

async function duplicateProject(id) {
  await fetch(`/api/projects/${id}/duplicate`, { method: "POST" });
  window.location.reload();
}

async function trashProject(id) {
  await fetch(`/api/projects/${id}`, { method: "DELETE" });
  window.location.reload();
}

async function restoreProject(id) {
  await fetch(`/api/projects/${id}/restore`, { method: "POST" });
  window.location.reload();
}

async function permanentDeleteProject(id) {
  if (!confirm("Permanently delete this project? This cannot be undone.")) return;
  await fetch(`/api/projects/${id}/permanent`, { method: "DELETE" });
  window.location.reload();
}

async function trashAsset(id) {
  await fetch(`/api/assets/${id}`, { method: "DELETE" });
  window.location.reload();
}

async function restoreAsset(id) {
  await fetch(`/api/assets/${id}/restore`, { method: "POST" });
  window.location.reload();
}

async function permanentDeleteAsset(id) {
  if (!confirm("Permanently delete this image?")) return;
  await fetch(`/api/assets/${id}/permanent`, { method: "DELETE" });
  window.location.reload();
}

async function emptyTrash() {
  if (!confirm("Empty all items in Trash permanently?")) return;
  await fetch("/api/trash/empty", { method: "POST" });
  window.location.reload();
}

function selectEditorSlide(slideId) {
  document.querySelectorAll(".rail-item").forEach((el) => {
    el.classList.toggle("active", el.dataset.slideId === slideId);
  });
  document.querySelectorAll(".stage-pane").forEach((el) => {
    el.style.display = el.id === `pane-${slideId}` ? "block" : "none";
  });
  document.querySelectorAll(".inspector-pane").forEach((el) => {
    el.style.display = el.id === `insp-${slideId}` ? "flex" : "none";
  });
}

async function patchSlide(slideId, payload) {
  const badge = document.getElementById("autosaveStatus");
  if (badge) badge.textContent = "Saving...";
  const res = await fetch(`/api/slides/${slideId}`, {
    method: "PATCH",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (res.ok) {
    if (badge) badge.textContent = "Saved";
    window.location.reload();
  }
}

async function aiSlideAction(slideId, action) {
  const badge = document.getElementById("autosaveStatus");
  if (badge) badge.textContent = `Running AI: ${action}...`;
  const res = await fetch(`/api/slides/${slideId}/ai-action`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ action }),
  });
  if (res.ok) window.location.reload();
}

async function addNewSlide(projectId) {
  const res = await fetch(`/api/projects/${projectId}/slides`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ title: "New Slide", layout_type: "title_content" }),
  });
  if (res.ok) window.location.reload();
}

async function deleteEditorSlide(slideId) {
  if (!confirm("Delete this slide?")) return;
  const res = await fetch(`/api/slides/${slideId}`, { method: "DELETE" });
  if (res.ok) window.location.reload();
}

async function changeDeckTemplate(projectId, templateId) {
  const badge = document.getElementById("autosaveStatus");
  if (badge) badge.textContent = "Applying template...";
  const res = await fetch(`/api/projects/${projectId}/change-template`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ template_id: templateId }),
  });
  if (res.ok) window.location.reload();
}

const deckTitleInput = document.getElementById("deckTitleInput");
if (deckTitleInput) {
  deckTitleInput.addEventListener("change", async () => {
    const ws = document.querySelector(".editor-workspace");
    if (!ws) return;
    await fetch(`/api/projects/${ws.dataset.projectId}/rename`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ title: deckTitleInput.value }),
    });
  });
}

const slideRail = document.getElementById("slideRail");
if (slideRail) {
  let draggedItem = null;
  slideRail.querySelectorAll(".rail-item").forEach((item) => {
    item.addEventListener("dragstart", () => {
      draggedItem = item;
    });
    item.addEventListener("dragover", (e) => e.preventDefault());
    item.addEventListener("drop", async (e) => {
      e.preventDefault();
      if (!draggedItem || draggedItem === item) return;
      slideRail.insertBefore(draggedItem, item);
      const ws = document.querySelector(".editor-workspace");
      const slideIds = Array.from(slideRail.querySelectorAll(".rail-item")).map((n) => n.dataset.slideId);
      await fetch(`/api/projects/${ws.dataset.projectId}/reorder`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ slide_ids: slideIds }),
      });
      window.location.reload();
    });
  });
}