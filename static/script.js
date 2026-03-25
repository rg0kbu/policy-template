const levelSelect = document.getElementById("level");
const categorySelect = document.getElementById("category");
const codeInput = document.getElementById("code");
const approvedByInput = document.getElementById("approved_by");
const policyForm = document.getElementById("policyForm");
let codeTouched = false;

function getApprovedBy(level) {
  if (level === "1") {
    return "Board";
  }
  if (level === "2") {
    return "CEO";
  }
  return "";
}

function extractCode(category) {
  const match = String(category).match(/^\(([^)]+)\)/);
  return match ? match[1].trim() : "";
}

levelSelect.addEventListener("change", (event) => {
  approvedByInput.value = getApprovedBy(event.target.value);
});

categorySelect.addEventListener("change", (event) => {
  if (!codeTouched) {
    codeInput.value = extractCode(event.target.value);
  }
});

codeInput.addEventListener("input", () => {
  codeTouched = true;
});

policyForm.addEventListener("submit", (event) => {
  if (!policyForm.reportValidity()) {
    event.preventDefault();
    return;
  }

  approvedByInput.value = getApprovedBy(levelSelect.value);
  if (!codeInput.value.trim()) {
    codeInput.value = extractCode(categorySelect.value);
  }
});
