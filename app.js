const STORAGE_KEY = "label-size-manager.items";
const seedLabels = [];

const form = document.querySelector("#labelForm");
const table = document.querySelector("#labelTable");
const rowTemplate = document.querySelector("#rowTemplate");
const emptyState = document.querySelector("#emptyState");
const totalCount = document.querySelector("#totalCount");
const favoriteCount = document.querySelector("#favoriteCount");
const submitButton = document.querySelector("#submitButton");

const fields = {
  id: document.querySelector("#labelId"),
  name: document.querySelector("#labelName"),
  category: document.querySelector("#labelCategory"),
  width: document.querySelector("#labelWidth"),
  height: document.querySelector("#labelHeight"),
  stock: document.querySelector("#labelStock"),
  printer: document.querySelector("#labelPrinter"),
  notes: document.querySelector("#labelNotes"),
  search: document.querySelector("#searchInput"),
  filter: document.querySelector("#categoryFilter"),
  sort: document.querySelector("#sortSelect"),
};

let labels = loadLabels();

function loadLabels() {
  const saved = localStorage.getItem(STORAGE_KEY);
  if (!saved) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(seedLabels));
    return seedLabels;
  }

  try {
    return JSON.parse(saved);
  } catch {
    return [];
  }
}

function saveLabels() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(labels));
}

function getFilteredLabels() {
  const query = fields.search.value.trim().toLowerCase();
  const category = fields.filter.value;

  return labels
    .filter((label) => {
      const matchesCategory = category === "all" || label.category === category;
      const text = `${label.name} ${label.category} ${label.stock} ${label.printer} ${label.notes}`.toLowerCase();
      return matchesCategory && text.includes(query);
    })
    .sort((a, b) => {
      if (fields.sort.value === "name") {
        return a.name.localeCompare(b.name, "ko");
      }
      if (fields.sort.value === "size") {
        return b.width * b.height - a.width * a.height;
      }
      return b.updatedAt - a.updatedAt;
    });
}

function render() {
  const visibleLabels = getFilteredLabels();
  table.replaceChildren();

  visibleLabels.forEach((label) => {
    const row = rowTemplate.content.firstElementChild.cloneNode(true);
    const favoriteButton = row.querySelector(".favorite-button");

    row.querySelector(".row-name").textContent = label.name;
    row.querySelector(".row-notes").textContent = label.notes || "메모 없음";
    row.querySelector(".row-category").textContent = label.category;
    row.querySelector(".row-size").textContent = `${formatNumber(label.width)} x ${formatNumber(label.height)} mm`;
    row.querySelector(".row-stock").textContent = label.stock || "-";
    row.querySelector(".row-printer").textContent = label.printer || "-";

    favoriteButton.textContent = label.favorite ? "★" : "☆";
    favoriteButton.classList.toggle("is-active", label.favorite);
    favoriteButton.addEventListener("click", () => toggleFavorite(label.id));

    row.querySelector(".edit-button").addEventListener("click", () => editLabel(label.id));
    row.querySelector(".delete-button").addEventListener("click", () => deleteLabel(label.id));

    table.append(row);
  });

  totalCount.textContent = labels.length;
  favoriteCount.textContent = labels.filter((label) => label.favorite).length;
  emptyState.classList.toggle("is-visible", visibleLabels.length === 0);
}

function formatNumber(value) {
  return Number(value).toLocaleString("ko-KR", { maximumFractionDigits: 1 });
}

function resetForm() {
  form.reset();
  fields.id.value = "";
  submitButton.textContent = "규격 저장";
  fields.name.focus();
}

function upsertLabel(event) {
  event.preventDefault();

  const id = fields.id.value || crypto.randomUUID();
  const existing = labels.find((label) => label.id === id);
  const nextLabel = {
    id,
    name: fields.name.value.trim(),
    category: fields.category.value,
    width: Number(fields.width.value),
    height: Number(fields.height.value),
    stock: fields.stock.value.trim(),
    printer: fields.printer.value.trim(),
    notes: fields.notes.value.trim(),
    favorite: existing?.favorite ?? false,
    updatedAt: Date.now(),
  };

  labels = existing
    ? labels.map((label) => (label.id === id ? nextLabel : label))
    : [nextLabel, ...labels];

  saveLabels();
  resetForm();
  render();
}

function editLabel(id) {
  const label = labels.find((item) => item.id === id);
  if (!label) return;

  fields.id.value = label.id;
  fields.name.value = label.name;
  fields.category.value = label.category;
  fields.width.value = label.width;
  fields.height.value = label.height;
  fields.stock.value = label.stock;
  fields.printer.value = label.printer;
  fields.notes.value = label.notes;
  submitButton.textContent = "수정 저장";
  window.scrollTo({ top: 0, behavior: "smooth" });
  fields.name.focus();
}

function deleteLabel(id) {
  const label = labels.find((item) => item.id === id);
  if (!label) return;

  if (!confirm(`"${label.name}" 규격을 삭제할까요?`)) return;

  labels = labels.filter((item) => item.id !== id);
  saveLabels();
  render();
}

function toggleFavorite(id) {
  labels = labels.map((label) =>
    label.id === id ? { ...label, favorite: !label.favorite, updatedAt: Date.now() } : label,
  );
  saveLabels();
  render();
}

function exportExcel() {
  const rows = getFilteredLabels();
  const workbook = `
    <html xmlns:o="urn:schemas-microsoft-com:office:office"
      xmlns:x="urn:schemas-microsoft-com:office:excel"
      xmlns="http://www.w3.org/TR/REC-html40">
      <head>
        <meta charset="UTF-8" />
        <!--[if gte mso 9]>
        <xml>
          <x:ExcelWorkbook>
            <x:ExcelWorksheets>
              <x:ExcelWorksheet>
                <x:Name>라벨 사이즈</x:Name>
                <x:WorksheetOptions><x:DisplayGridlines/></x:WorksheetOptions>
              </x:ExcelWorksheet>
            </x:ExcelWorksheets>
          </x:ExcelWorkbook>
        </xml>
        <![endif]-->
      </head>
      <body>
        <table border="1">
          <thead>
            <tr>
              <th>라벨명</th>
              <th>분류</th>
              <th>너비(mm)</th>
              <th>높이(mm)</th>
              <th>용지/롤</th>
              <th>프린터</th>
              <th>메모</th>
              <th>즐겨찾기</th>
            </tr>
          </thead>
          <tbody>
            ${rows
              .map(
                (label) => `
                  <tr>
                    <td>${escapeHtml(label.name)}</td>
                    <td>${escapeHtml(label.category)}</td>
                    <td>${escapeHtml(label.width)}</td>
                    <td>${escapeHtml(label.height)}</td>
                    <td>${escapeHtml(label.stock)}</td>
                    <td>${escapeHtml(label.printer)}</td>
                    <td>${escapeHtml(label.notes)}</td>
                    <td>${label.favorite ? "Y" : "N"}</td>
                  </tr>
                `,
              )
              .join("")}
          </tbody>
        </table>
      </body>
    </html>
  `;

  const blob = new Blob([workbook], { type: "application/vnd.ms-excel;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = "label-sizes.xls";
  anchor.click();
  URL.revokeObjectURL(url);
}

function escapeHtml(value) {
  const text = String(value ?? "");
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

form.addEventListener("submit", upsertLabel);
document.querySelector("#resetButton").addEventListener("click", resetForm);
document.querySelector("#exportButton").addEventListener("click", exportExcel);
fields.search.addEventListener("input", render);
fields.filter.addEventListener("change", render);
fields.sort.addEventListener("change", render);

render();
