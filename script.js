
let graduates = [];
let filteredGraduates = [];
let statusChart = null;

const roleSelect = document.getElementById("roleSelect");
const municipalityFilter = document.getElementById("municipalityFilter");
const schoolFilter = document.getElementById("schoolFilter");
const socialFilter = document.getElementById("socialFilter");
const statusFilter = document.getElementById("statusFilter");

const metricTotal = document.getElementById("metricTotal");
const metricStudy = document.getElementById("metricStudy");
const metricWork = document.getElementById("metricWork");
const metricNeet = document.getElementById("metricNeet");

const heatmapContainer = document.getElementById("heatmapContainer");
const gradsTableBody = document.querySelector("#graduatesTable tbody");
const alertsList = document.getElementById("alertsList");
const roleTitle = document.getElementById("roleTitle");
const roleDesc = document.getElementById("roleDesc");

document.getElementById("fileInput").addEventListener("change", handleFiles);
document.getElementById("clearDataBtn").addEventListener("click", () => {
  graduates = [];
  filteredGraduates = [];
  refreshUI();
});

document.getElementById("exportBtn").addEventListener("click", exportFilteredToCSV);

roleSelect.addEventListener("change", () => {
  updateRoleDescription();
  applyFilters();
  refreshUI();
});

[municipalityFilter, schoolFilter, socialFilter, statusFilter].forEach(el => {
  el.addEventListener("change", () => {
    applyFilters();
    refreshUI();
  });
});

function handleFiles(evt) {
  const files = evt.target.files;
  if (!files || !files.length) return;

  const promises = [];
  for (let i = 0; i < files.length; i++) {
    promises.push(readExcelFile(files[i]));
  }

  Promise.all(promises).then(results => {
    graduates = results.flat();
    rebuildFilters();
    applyFilters();
    refreshUI();
  }).catch(err => {
    console.error(err);
    alert("Ошибка при чтении файлов. Проверьте формат шаблона.");
  });
}

function readExcelFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: "array" });
      const firstSheet = workbook.SheetNames[0];
      const ws = workbook.Sheets[firstSheet];
      const json = XLSX.utils.sheet_to_json(ws, { defval: "" });

      const mapped = json.map(row => ({
        municipality: row["Муниципалитет"] || "",
        school: row["Школа"] || "",
        fio: row["ФИО выпускника"] || row["ФИО"] || "",
        snils: row["СНИЛС / Идентификатор (если есть)"] || "",
        birthDate: row["Дата рождения (ГГГГ-ММ-ДД)"] || "",
        address: row["Адрес проживания"] || "",
        ovzGroup: row["Группа ОВЗ"] || "",
        gradYear: row["Год выпуска"] || "",
        status: (row["Статус (учится / работает / учится и работает / не учится и не работает)"] || row["Статус"] || "").toString().toLowerCase(),
        studyOrg: row["Организация обучения (если учится)"] || "",
        studySpec: row["Специальность (если учится)"] || "",
        workOrg: row["Организация работы (если работает)"] || "",
        workPos: row["Профессия / должность (если работает)"] || "",
        curator: row["Социальный работник (ФИО)"] || row["Социальный работник"] || "",
        notes: row["Примечание (комментарий школы / муниципалитета)"] || row["Примечания по сопровождению"] || ""
      }));

      resolve(mapped);
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function rebuildFilters() {
  const muniSet = new Set();
  const schoolSet = new Set();
  const socialSet = new Set();

  graduates.forEach(g => {
    if (g.municipality) muniSet.add(g.municipality);
    if (g.school) schoolSet.add(g.school);
    if (g.curator) socialSet.add(g.curator);
  });

  fillSelect(municipalityFilter, muniSet);
  fillSelect(schoolFilter, schoolSet);
  fillSelect(socialFilter, socialSet);
}

function fillSelect(select, valuesSet) {
  const current = select.value;
  select.innerHTML = '<option value="">Все</option>';
  Array.from(valuesSet).sort().forEach(v => {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    select.appendChild(opt);
  });
  const options = Array.from(select.options);
  const hasCurrent = options.some(o => o.value === current);
  if (hasCurrent) select.value = current;
}

function applyFilters() {
  const role = roleSelect.value;
  const muni = municipalityFilter.value;
  const school = schoolFilter.value;
  const social = socialFilter.value;
  const status = statusFilter.value;

  filteredGraduates = graduates.filter(g => {
    if (muni && g.municipality !== muni) return false;
    if (school && g.school !== school) return false;
    if (social && g.curator !== social) return false;
    if (status && g.status !== status.toLowerCase()) return false;

    if (role === "school" && school && g.school !== school) return false;
    if (role === "municipality" && muni && g.municipality !== muni) return false;
    if (role === "social" && social && g.curator !== social) return false;

    return true;
  });
}

function refreshUI() {
  updateMetrics();
  updateHeatmap();
  updateTable();
  updateAlerts();
  updateChart();
}

function updateMetrics() {
  const total = filteredGraduates.length;
  const study = filteredGraduates.filter(g => g.status.includes("учится")).length;
  const work = filteredGraduates.filter(g => g.status.includes("работает")).length;
  const neet = filteredGraduates.filter(g => g.status.includes("не учится") && g.status.includes("не работает")).length;

  metricTotal.textContent = total;
  metricStudy.textContent = study;
  metricWork.textContent = work;
  metricNeet.textContent = neet;
}

function updateHeatmap() {
  heatmapContainer.innerHTML = "";
  if (!filteredGraduates.length) return;

  const stats = {};
  filteredGraduates.forEach(g => {
    const k = g.municipality || "Не указано";
    if (!stats[k]) stats[k] = { total: 0, neet: 0 };
    stats[k].total++;
    if (g.status.includes("не учится") && g.status.includes("не работает")) {
      stats[k].neet++;
    }
  });

  Object.entries(stats)
    .sort((a, b) => (b[1].neet / b[1].total) - (a[1].neet / a[1].total))
    .forEach(([mun, s]) => {
      const rate = s.neet / s.total;
      const row = document.createElement("div");
      row.className = "heatmap-row";

      const bgIntensity = Math.min(1, rate * 3);
      const red = 254;
      const green = Math.round(226 - 100 * bgIntensity);
      const blue = Math.round(226 - 100 * bgIntensity);
      row.style.backgroundColor = `rgba(${red},${green},${blue},0.9)`;

      const nameSpan = document.createElement("span");
      nameSpan.className = "municipality-name";
      nameSpan.textContent = mun;

      const valSpan = document.createElement("span");
      valSpan.textContent = `NEET: ${s.neet} из ${s.total} (${(rate * 100).toFixed(1)}%)`;

      row.appendChild(nameSpan);
      row.appendChild(valSpan);
      heatmapContainer.appendChild(row);
    });
}

function updateTable() {
  gradsTableBody.innerHTML = "";
  filteredGraduates.slice(0, 500).forEach(g => {
    const tr = document.createElement("tr");
    const cells = [
      g.fio,
      g.municipality,
      g.school,
      g.gradYear,
      g.status,
      g.studyOrg,
      g.studySpec,
      g.workOrg,
      g.workPos,
      g.curator
    ];
    cells.forEach(val => {
      const td = document.createElement("td");
      td.textContent = val;
      tr.appendChild(td);
    });
    gradsTableBody.appendChild(tr);
  });
}

function updateAlerts() {
  alertsList.innerHTML = "";
  const attention = filteredGraduates.filter(g => {
    const isNeet = g.status.includes("не учится") && g.status.includes("не работает");
    const noCurator = !g.curator;
    return isNeet || noCurator;
  });

  attention.slice(0, 300).forEach(g => {
    const li = document.createElement("li");
    const issues = [];
    if (g.status.includes("не учится") && g.status.includes("не работает")) {
      issues.push("NEET");
    }
    if (!g.curator) {
      issues.push("нет куратора");
    }
    li.textContent = `${g.fio} — ${g.municipality}, ${g.school} (${issues.join(", ")})`;
    alertsList.appendChild(li);
  });
}

function updateChart() {
  const ctx = document.getElementById("statusChart");
  if (!ctx) return;
  const total = filteredGraduates.length;
  if (!total) {
    if (statusChart) {
      statusChart.destroy();
      statusChart = null;
    }
    return;
  }

  const data = {
    labels: ["Учится", "Работает", "Учится и работает", "Не учится и не работает"],
    datasets: [{
      label: "Количество",
      data: [
        filteredGraduates.filter(g => g.status === "учится").length,
        filteredGraduates.filter(g => г.status === "работает").length
      ]
    }]
  };

  if (statusChart) {
    statusChart.data = data;
    statusChart.update();
  } else {
    statusChart = new Chart(ctx, {
      type: "bar",
      data,
      options: {
        responsive: true,
        plugins: { legend: { display: false } },
        scales: { y: { beginAtZero: true, ticks: { precision: 0 } } }
      }
    });
  }
}

function updateRoleDescription() {
  const role = roleSelect.value;
  if (role === "school") {
    roleTitle.textContent = "Кабинет школы";
    roleDesc.innerHTML = "Школа видит только своих выпускников (при выборе школы в фильтре). Используйте шаблон Excel для передачи данных в муниципалитет и регион.";
  } else if (role === "municipality") {
    roleTitle.textContent = "Кабинет муниципалитета";
    roleDesc.innerHTML = "Муниципалитет анализирует свои школы. Выберите муниципалитет в фильтре, чтобы видеть только данные своей территории.";
  } else if (role === "social") {
    roleTitle.textContent = "Кабинет социального работника";
    roleDesc.innerHTML = "Соцработник работает с закреплёнными выпускниками. Выберите себя в фильтре «Соцработник», чтобы увидеть подопечных и тех, кто требует внимания.";
  } else if (role === "spo") {
    roleTitle.textContent = "Кабинет СПО (колледжа)";
    roleDesc.innerHTML = "СПО видит выпускников, обучающихся в их организациях (по полю «Организация обучения»).";
  } else if (role === "employment") {
    roleTitle.textContent = "Кабинет по трудоустройству";
    roleDesc.innerHTML = "Кабинет по труду видит тех, кто работает или ищет работу, и помогает отслеживать потерю занятости и вакансии.";
  } else if (role === "ministry") {
    roleTitle.textContent = "Кабинет министерства";
    roleDesc.innerHTML = "Министерство видит полную картину по Московской области: тепловую карту, распределение статусов, рейтинги муниципалитетов и школ.";
  }
}

function exportFilteredToCSV() {
  if (!filteredGraduates.length) {
    alert("Нет данных для выгрузки.");
    return;
  }
  const header = [
    "Муниципалитет","Школа","ФИО","Дата рождения","СНИЛС","Адрес","Группа ОВЗ",
    "Год выпуска","Статус","Организация обучения","Специальность",
    "Организация работы","Профессия","Соцработник","Примечание"
  ];
  const rows = filteredGraduates.map(g => [
    g.municipality,
    g.school,
    g.fio,
    g.birthDate,
    g.snils,
    g.address,
    g.ovzGroup,
    g.gradYear,
    g.status,
    g.studyOrg,
    g.studySpec,
    g.workOrg,
    g.workPos,
    g.curator,
    g.notes
  ]);

  let csv = header.join(";") + "\n";
  rows.forEach(r => {
    csv += r.map(v => (v == null ? "" : String(v).replace(/;/g, ",").replace(/\n/g, " "))).join(";") + "\n";
  });

  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "ais_pv_v3_filtered.csv";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

updateRoleDescription();
refreshUI();
