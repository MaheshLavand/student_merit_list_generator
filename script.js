let studentData = [];

document.getElementById("uploadArea").addEventListener("click", () => {
  document.getElementById("fileInput").click();
});

document.getElementById("fileInput").addEventListener("change", handleFile);

document.getElementById("uploadArea").addEventListener("dragover", (e) => {
  e.preventDefault();
  e.target.classList.add("dragover");
});

document.getElementById("uploadArea").addEventListener("dragleave", (e) => {
  e.target.classList.remove("dragover");
});

document.getElementById("uploadArea").addEventListener("drop", (e) => {
  e.preventDefault();
  e.target.classList.remove("dragover");
  handleFile({ target: { files: e.dataTransfer.files } });
});

// 📌 Helper function: format date to dd/MM/yyyy
function formatDate(date) {
  if (!date) return "";
  const d = new Date(date);
  const day = String(d.getDate()).padStart(2, "0");
  const month = String(d.getMonth() + 1).padStart(2, "0");
  const year = d.getFullYear();
  return `${day}/${month}/${year}`;
}

function handleFile(event) {
  const file = event.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = function (e) {
    const data = new Uint8Array(e.target.result);
    const workbook = XLSX.read(data, { type: "array" });
    const sheetName = workbook.SheetNames[0];
    studentData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);

    // Format DOB immediately after reading file
    studentData = studentData.map((s) => {
      if (s.DOB) {
        s.DOB = formatDate(s.DOB);
      }
      return s;
    });

    alert("✅ File uploaded successfully!");
  };
  reader.readAsArrayBuffer(file);
}

function generateMeritList(category) {
  if (studentData.length === 0) {
    alert("⚠️ Please upload an Excel file first.");
    return;
  }

  // Copy data
  let data = [...studentData];

  // Filter by category if not overall
  if (category !== "ALL") {
    data = data.filter((s) => s.Category === category);
  }

  // Sort using tie-break rules
  data.sort((a, b) => {
    if (b.CET_Marks !== a.CET_Marks) return b.CET_Marks - a.CET_Marks;

    // 📌 Convert back to Date for sorting, since now DOB is formatted
    const dateA = new Date(a.DOB.split("/").reverse().join("-"));
    const dateB = new Date(b.DOB.split("/").reverse().join("-"));
    if (dateA - dateB !== 0) return dateA - dateB;

    if (b.SSC_Total !== a.SSC_Total) return b.SSC_Total - a.SSC_Total;
    if (b.SSC_Maths !== a.SSC_Maths) return b.SSC_Maths - a.SSC_Maths;
    if (b.SSC_Science !== a.SSC_Science) return b.SSC_Science - a.SSC_Science;
    if (b.SSC_English !== a.SSC_English) return b.SSC_English - a.SSC_English;
    if (b.HSC_Percent !== a.HSC_Percent) return b.HSC_Percent - a.HSC_Percent;
    return 0;
  });


  const footer = document.querySelector("footer");
  footer.classList.remove("fixed");
  footer.classList.add("normal");

  displayTable(data, category);
}

function displayTable(data, category) {
  const output = document.getElementById("output");
  output.innerHTML = `<h2>${category} Merit List</h2>`;

  if (data.length === 0) {
    output.innerHTML += "<p>No students found for this category.</p>";
    return;
  }

  let table = "<table><thead><tr>";
  Object.keys(data[0]).forEach((col) => {
    table += `<th>${col}</th>`;
  });
  table += "</tr></thead><tbody>";

  data.forEach((row) => {
    table += "<tr>";
    Object.keys(row).forEach((key) => {
      let val = row[key];
      // 📌 Ensure DOB shows in dd/MM/yyyy
      if (key === "DOB") {
        val = formatDate(row[key]);
      }
      table += `<td>${val}</td>`;
    });
    table += "</tr>";
  });

  table += "</tbody></table>";
  output.innerHTML += table;

  // Enable download
  document.getElementById("downloadBtn").style.display = "block";
  document.getElementById("downloadBtn").onclick = () =>
    downloadCSV(data, category);
}

function downloadCSV(data, category) {
  const headers = Object.keys(data[0]).join(",");
  const rows = data
    .map((row) =>
      Object.keys(row)
        .map((key) => {
          if (key === "DOB") return formatDate(row[key]);
          return row[key];
        })
        .join(",")
    )
    .join("\n");

  const csv = headers + "\n" + rows;

  const blob = new Blob([csv], { type: "text/csv" });
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `${category}_Merit_List.csv`;
  a.click();
  window.URL.revokeObjectURL(url);
}
