function cellNumber(worksheet, addr) {
  const cell = worksheet[addr];
  if (!cell || cell.v === undefined || cell.v === null || cell.v === "") {
    throw new Error(`Missing value in ${addr}`);
  }
  return Number(cell.v);
}

function colName(n) {
  return String.fromCharCode("A".charCodeAt(0) + n);
}



function renderTable(worksheet) {
  const needed = ["A5", "A7", "A12", "A13", "A15", "A20"];

  let html = `<table>
    <tr><th>Cell</th><th>Value</th></tr>`;

  for (const addr of needed) {
    const v = worksheet[addr] ? worksheet[addr].v : "";
    html += `<tr>
      <td>${addr}</td>
      <td>${v === undefined || v === null ? "" : v}</td>
    </tr>`;
  }

  html += `</table>`;
  document.getElementById("table1").innerHTML = html;
}



async function main() {
  const res = await fetch("table.xlsx");
  if (!res.ok) throw new Error("Could not load table.xlsx. Make sure it is in the repo root.");

  const buf = await res.arrayBuffer();
  const workbook = XLSX.read(buf, { type: "array" });
  const worksheet = workbook.Sheets[workbook.SheetNames[0]];



  renderTable(worksheet);


  const A5 = cellNumber(worksheet, "A5");
  const A20 = cellNumber(worksheet, "A20");
  const A15 = cellNumber(worksheet, "A15");
  const A7 = cellNumber(worksheet, "A7");
  const A13 = cellNumber(worksheet, "A13");
  const A12 = cellNumber(worksheet, "A12");


  document.getElementById("alpha").textContent = Math.trunc(A5 + A20);
  document.getElementById("beta").textContent = A15 / A7;      // keep raw, as requested
  document.getElementById("charlie").textContent = Math.trunc(A13 * A12);

  
}

main().catch(err => {
  document.getElementById("table1").innerHTML =
    `<p class="error" style="color:red;">${err.message}</p>`;
  console.error(err);
  
});
