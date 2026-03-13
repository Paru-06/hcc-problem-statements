fetch("data.xlsx")
.then(res => res.arrayBuffer())
.then(data => {

let workbook = XLSX.read(data);
let sheet = workbook.Sheets[workbook.SheetNames[0]];
let rows = XLSX.utils.sheet_to_json(sheet);

let tableBody = document.querySelector("#problemTable tbody");
let themes = new Set();

rows.forEach((row,i)=>{

themes.add(row["Theme"]);

let tr = document.createElement("tr");

tr.innerHTML = `
<td>${i+1}</td>
<td>${row["Problem Statement ID"]}</td>
<td>${row["Title"]}</td>
<td>${row["Category"]}</td>
<td>${row["Theme"]}</td>
<td>${row["Problem Description"]}</td>
`;

tableBody.appendChild(tr);

});

populateFilter("themeFilter",themes);

let table = $('#problemTable').DataTable({
pageLength:10,
lengthMenu:[10,50,100,-1],
dom:'tpi'
});

$('#themeFilter').on('change',function(){
table.column(4).search(this.value).draw();
});

document.getElementById("customSearch").addEventListener("keyup",function(){
table.search(this.value).draw();
});

document.getElementById("entrySelect").addEventListener("change",function(){
table.page.len(this.value).draw();
});

});

function populateFilter(id,data){

let select = document.getElementById(id);

data.forEach(item=>{
let option = document.createElement("option");
option.value=item;
option.text=item;
select.appendChild(option);
});

}

document.getElementById("entrySelect").addEventListener("change",function(){
table.page.len(this.value).draw();
});