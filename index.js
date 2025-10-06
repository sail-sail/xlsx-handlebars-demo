const { init, render_template } = window.xlsxHandlebars;

init();

const fileInputEl = document.getElementById("fileInput");

const xlsxPreview0El = document.getElementById("xlsxPreview0");

const xlsxPreview0 = jsPreviewExcel.init(xlsxPreview0El);

const jsonInputEl = document.getElementById("jsonInput");
const msgDivEl = document.getElementById("msgDiv");
const downloadButtonEl = document.getElementById("downloadButton");

let restultArrayBuffer = null;

function downloadTemplate() {
  const file = fileInputEl.files[0];
  if (!file) {
    const a = document.createElement('a');
    a.href = 'examples/template.xlsx';
    a.download = 'template.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } else {
    const url = URL.createObjectURL(file);
    const a = document.createElement('a');
    a.href = url;
    a.download = file.name || 'template.xlsx';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }
}

async function processFile() {
  
  let arrayBuffer0 = await new Promise((resolve, reject) => {
    const file = fileInputEl.files[0];
    if (!file) {
      resolve(null);
      return;
    }
    const reader = new FileReader();
    reader.onload = (e) => resolve(e.target.result);
    reader.onerror = (e) => reject(e);
    reader.readAsArrayBuffer(file);
  });
  
  if (!arrayBuffer0) {
    const res = await fetch("examples/template.xlsx");
    arrayBuffer0 = await res.arrayBuffer();
  }
  
  await xlsxPreview0.preview(arrayBuffer0);
  
  let data = null;
  
  if (!jsonInputEl.value.trim()) {
    const res = await fetch("examples/data.json");
    data = await res.json();
    jsonInputEl.value = JSON.stringify(data, null, 2);
  }
  
  try {
    data = JSON.parse(jsonInputEl.value);
  } catch (e) {
    msgDivEl.innerText = '❌ JSON Error: ' + (e.message || e);
    downloadButtonEl.disabled = true;
    return;
  }
  
  try {
    restultArrayBuffer = render_template(new Uint8Array(arrayBuffer0), JSON.stringify(data));
    msgDivEl.innerText = '✅ Complete!';
    downloadButtonEl.disabled = false;
  } catch (error) {
    msgDivEl.innerText = '❌ Error: ' + (error.message || error);
    downloadButtonEl.disabled = true;
    return;
  }
  
}

function downloadRenderedExcel() {
  if (!restultArrayBuffer) return;
  const blob = new Blob([restultArrayBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'output_browser.xlsx';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

processFile();
