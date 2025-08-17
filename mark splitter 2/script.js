const MODE_CONFIG = {
  "100": {
    weights: [...Array(10).fill(2), ...Array(5).fill(13), 15],
    columns: Array.from({ length: 16 }, (_, i) => `Q${i + 1}`)
  },
  "60": {
    weights: [...Array(10).fill(2), 13, 13, 14],
    columns: Array.from({ length: 13 }, (_, i) => `Q${i + 1}`)
  }
};

let workbook = null;

const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('upload');
const sheetSelect = document.getElementById('sheet-select');
const sheetSelectContainer = document.getElementById('sheet-select-container');
const previewSection = document.getElementById('preview-section');
const previewTable = document.getElementById('preview-table');
const status = document.getElementById('status');

dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', e => {
  e.preventDefault();
  dropZone.style.background = '#34344a';
});
dropZone.addEventListener('dragleave', () => {
  dropZone.style.background = '#2b2b3c';
});
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.style.background = '#2b2b3c';
  fileInput.files = e.dataTransfer.files;
  loadWorkbook();
});
fileInput.addEventListener('change', loadWorkbook);

function splitScore(total, weights) {
  const totalWeight = weights.reduce((a, b) => a + b, 0);
  const proportions = weights.map(w => w / totalWeight);

  let raw = proportions.map(p => p * total);
  let floors = raw.map(Math.floor);
  let remainder = total - floors.reduce((a, b) => a + b, 0);

  // Add randomness
  let indices = floors.map((_, i) => i);
  while (remainder > 0) {
    const i = indices[Math.floor(Math.random() * indices.length)];
    if (floors[i] < weights[i]) {
      floors[i]++;
      remainder--;
    }
  }

  // Final shuffle for randomness in order (optional)
  return floors;
}


function loadWorkbook() {
  const file = fileInput.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    workbook = XLSX.read(data, { type: "array" });

    sheetSelect.style.display = 'block';
    sheetSelectContainer.style.display = 'block';
    sheetSelect.innerHTML = workbook.SheetNames.map(name =>
      `<option value="${name}">${name}</option>`).join('');
  };
  reader.readAsArrayBuffer(file);
}

function processExcel() {
  if (!workbook) {
    alert("Please upload an Excel file.");
    return;
  }

  const mode = document.getElementById("mode").value;
  const { weights, columns } = MODE_CONFIG[mode];

  const sheetName = sheetSelect.value;
  const sheet = workbook.Sheets[sheetName];
  const json = XLSX.utils.sheet_to_json(sheet);

  if (!json[0] || !("Total" in json[0])) {
    alert("Excel must have a 'Total' column.");
    return;
  }

  const updated = json.map(row => {
    const total = parseInt(row.Total);
    const split = splitScore(total, weights);
    let result = { ...row };
    columns.forEach((col, i) => result[col] = split[i]);
    return result;
  });

  previewSection.style.display = 'block';
  renderPreview(updated);

  const newSheet = XLSX.utils.json_to_sheet(updated);
  const newWorkbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(newWorkbook, newSheet, "SplitMarks");
  XLSX.writeFile(newWorkbook, "split_marks.xlsx");

  status.textContent = "✓ Downloaded: split_marks.xlsx";
}

function renderPreview(data) {
  const columns = Object.keys(data[0]);
  let html = '<table><thead><tr>' + columns.map(c => `<th>${c}</th>`).join('') + '</tr></thead><tbody>';

  data.slice(0, 300).forEach(row => {
    html += '<tr>' + columns.map(c => `<td>${row[c] ?? ""}</td>`).join('') + '</tr>';
  });

  html += '</tbody></table>';
  previewTable.innerHTML = html;
}
