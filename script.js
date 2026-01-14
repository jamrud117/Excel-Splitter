function splitExcel() {
  const file = document.getElementById("fileInput").files[0];
  if (!file) return;

  const reader = new FileReader();

  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });

    const result = document.getElementById("result");
    result.innerHTML = `
        <h5 class="mb-3">📥 Hasil Split</h5>
        <div class="list-group"></div>
      `;

    const list = result.querySelector(".list-group");

    workbook.SheetNames.forEach((sheetName) => {
      const newWB = XLSX.utils.book_new();
      const sheet = workbook.Sheets[sheetName];

      XLSX.utils.book_append_sheet(newWB, sheet, sheetName);

      const wbout = XLSX.write(newWB, { bookType: "xlsx", type: "array" });
      const blob = new Blob([wbout], { type: "application/octet-stream" });
      const url = URL.createObjectURL(blob);

      const link = document.createElement("a");
      link.href = url;
      link.download = sheetName + ".xlsx";
      link.className =
        "list-group-item list-group-item-action d-flex justify-content-between align-items-center sheet-btn";
      link.innerHTML = `
          <span>📄 ${sheetName}</span>
          <span class="badge bg-success">Download</span>
        `;

      list.appendChild(link);
    });
  };

  reader.readAsArrayBuffer(file);
}
