import { convertDocxToHtml, DocxConversionError } from "./docxParser.js";
import { cleanAndFormatHtml } from "./cleanHtml.js";

const uploadView = document.getElementById("upload-view");
const resultView = document.getElementById("result-view");
const dropzone = document.getElementById("dropzone");
const fileInput = document.getElementById("file-input");
const chooseFileBtn = document.getElementById("choose-file-btn");
const uploadError = document.getElementById("upload-error");
const uploadErrorText = document.getElementById("upload-error-text");
const viewToggle = document.getElementById("view-toggle");
const sectionsView = document.getElementById("sections-view");
const fullView = document.getElementById("full-view");
const fullHtmlOutput = document.getElementById("full-html-output");
const copyFullBtn = document.getElementById("copy-full-btn");
const startOverBtn = document.getElementById("start-over-btn");
const sectionCardTemplate = document.getElementById("section-card-template");

chooseFileBtn.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", () => {
  if (fileInput.files[0]) handleFile(fileInput.files[0]);
});

["dragenter", "dragover"].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropzone.classList.add("dragover");
  })
);
["dragleave", "drop"].forEach((evt) =>
  dropzone.addEventListener(evt, (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
  })
);
dropzone.addEventListener("drop", (e) => {
  const file = e.dataTransfer.files[0];
  if (file) handleFile(file);
});
dropzone.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    fileInput.click();
  }
});

async function handleFile(file) {
  hideError();
  try {
    const { sections, fullHtml } = await convertDocxToHtml(file);
    showResultView(sections, fullHtml);
  } catch (err) {
    if (err instanceof DocxConversionError) {
      showError(err.message);
    } else {
      console.error(err);
      showError("Something went wrong converting this document. Please try a different file.");
    }
  } finally {
    fileInput.value = "";
  }
}

function showError(message) {
  uploadError.textContent = message;
  uploadError.hidden = false;
}

function hideError() {
  uploadError.hidden = true;
}

function showResultView(sections, fullHtml) {
  uploadView.hidden = true;
  resultView.hidden = false;

  sectionsView.innerHTML = "";
  sections.forEach((section, index) => {
    const formatted = cleanAndFormatHtml(section.html);
    const card = sectionCardTemplate.content.firstElementChild.cloneNode(true);
    card.querySelector(".section-title").textContent = `Section ${index + 1}: ${section.label}`;
    card.querySelector(".section-html-output").textContent = formatted;
    card.querySelector(".copy-section-btn").addEventListener("click", (e) => copyText(formatted, e.target));
    sectionsView.appendChild(card);
  });

  fullHtmlOutput.textContent = cleanAndFormatHtml(fullHtml);
  setViewMode("sections");
}

viewToggle.addEventListener("click", (e) => {
  const btn = e.target.closest("button[data-view-mode]");
  if (!btn) return;
  setViewMode(btn.dataset.viewMode);
});

function setViewMode(mode) {
  sectionsView.hidden = mode !== "sections";
  fullView.hidden = mode !== "full";
  viewToggle.querySelectorAll("button[data-view-mode]").forEach((btn) => {
    const active = btn.dataset.viewMode === mode;
    btn.classList.toggle("is-active", active);
    btn.setAttribute("aria-selected", String(active));
  });
}

async function copyText(text, triggerBtn) {
  try {
    await navigator.clipboard.writeText(text);
    const original = triggerBtn.textContent;
    triggerBtn.textContent = "Copied!";
    setTimeout(() => (triggerBtn.textContent = original), 1500);
  } catch {
    showError("Couldn't copy to the clipboard. You can select the HTML output text manually.");
  }
}

copyFullBtn.addEventListener("click", (e) => copyText(fullHtmlOutput.textContent, e.target));

startOverBtn.addEventListener("click", () => {
  sectionsView.innerHTML = "";
  fullHtmlOutput.textContent = "";
  resultView.hidden = true;
  uploadView.hidden = false;
  hideError();
});
