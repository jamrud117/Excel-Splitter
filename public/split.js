async function upload() {
  const file = document.getElementById("file").files[0];
  if (!file) {
    alert("Silakan pilih file Excel");
    return;
  }

  const fd = new FormData();
  fd.append("file", file);

  document.getElementById("result").innerHTML = "⏳ Processing...";

  const res = await fetch("/upload", { method: "POST", body: fd });
  const data = await res.json();

  if (data.error) {
    document.getElementById(
      "result"
    ).innerHTML = `<div class="alert alert-danger">${data.error}</div>`;
    return;
  }

  let html = "<h5>📥 Hasil Split</h5>";

  data.forEach((f) => {
    html += `
        <div class="result-item">
          <div class="result-name">${f.name}</div>
            <a href="${f.file}" download="${f.name}" class="btn btn-success btn-sm">
              Download
            </a>
        </div>
      `;
  });

  document.getElementById("result").innerHTML = html;
}
