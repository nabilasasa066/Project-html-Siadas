// ===============================
// ===== PERAMALAN (SES) =====
// ===============================

let ramalRawData = [];
let chartInstance = null;

const ramalInput = document.getElementById("fileInputRamal");
if (ramalInput) {
  ramalInput.addEventListener("change", handleFileRamal);
}

function handleFileRamal(e) {
  const file = e.target.files[0];
  const reader = new FileReader();

  reader.onload = function(event) {
    const data = new Uint8Array(event.target.result);
    const workbook = XLSX.read(data, { type: 'array' });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    ramalRawData = XLSX.utils.sheet_to_json(sheet);

    const siswaSet = new Set(ramalRawData.map(r => r["Nama"]));

    const headers = XLSX.utils.sheet_to_json(sheet, { header: 1 })[0];

    const exclude = ["ID", "Nama", "Bulan", "Rata_rata", "Kehadiran_pct", "Prestasi", "Minat_Utama"];

    const mapelSet = new Set(headers.filter(h => !exclude.includes(h)));

    fillDropdown("namaSiswa", siswaSet);
    fillDropdown("mataPelajaran", mapelSet);
  };

  reader.readAsArrayBuffer(file);
}

function fillDropdown(id, values) {
  const select = document.getElementById(id);

  const placeholder = select.querySelector('option[disabled]');

  select.innerHTML = '';
  if (placeholder) select.appendChild(placeholder);

  values.forEach(v => {
    const opt = document.createElement("option");
    opt.value = v;
    opt.textContent = v;
    select.appendChild(opt);
  });

  if (values.size > 0) select.selectedIndex = 1;
}

function prosesPeramalan() {
  const siswa = document.getElementById("namaSiswa").value;
  const mapel = document.getElementById("mataPelajaran").value;
  const alpha = parseFloat(document.getElementById("alpha").value);

  if (isNaN(alpha) || alpha < 0 || alpha > 1) {
    alert("Masukkan nilai α (0 < α < 1)");
    return;
  }

  const dataFiltered = ramalRawData
    .filter(row => row["Nama"] === siswa)
    .map(row => ({
      Bulan: row["Bulan"],
      Nilai: row[mapel]
    }));

  if (dataFiltered.length === 0) {
    alert('Tidak ada data untuk siswa dan mata pelajaran yang dipilih.');
    return;
  }

  dataFiltered.sort((a, b) => a["Bulan"] > b["Bulan"] ? 1 : -1);

  let hasil = [];
  let Ft = dataFiltered[0]["Nilai"];

  dataFiltered.forEach(row => {
    let Xt = row["Nilai"];

    hasil.push({
      bulan: row["Bulan"],
      aktual: Xt,
      ramal: Ft
    });

    Ft = alpha * Xt + (1 - alpha) * Ft;
  });

  // Store results globally for export
  window.peramalanResults = hasil;

  // Display results in table
  displayPeramalanResults(hasil);

  // Calculate and display accuracy
  const mape = calculateMAPE(hasil);
  const mse = calculateMSE(hasil);

  document.getElementById('akurasi').innerHTML = `
    <strong>Akurasi Peramalan:</strong><br>
    MAPE: ${mape.toFixed(2)}%<br>
    MSE: ${mse.toFixed(4)}
  `;
}

// Function to display peramalan results in table
function displayPeramalanResults(data) {
  const tableBody = document.querySelector('#resultTable tbody');
  if (!tableBody) return;

  tableBody.innerHTML = '';

  data.forEach(item => {
    const row = document.createElement('tr');
    row.innerHTML = `
      <td>${item.bulan}</td>
      <td>${item.aktual}</td>
      <td>${item.ramal.toFixed(2)}</td>
    `;
    tableBody.appendChild(row);
  });

  // Show result table
  document.getElementById('resultTable').closest('.ramal-card').style.display = 'block';

  // Create chart
  createChart(data);
}

// Function to create Chart.js chart
function createChart(data) {
  const ctx = document.getElementById('chartCanvas');
  if (!ctx) return;

  // Destroy existing chart if it exists
  if (chartInstance) {
    chartInstance.destroy();
  }

  const labels = data.map(item => item.bulan);
  const actualData = data.map(item => item.aktual);
  const forecastData = data.map(item => parseFloat(item.ramal.toFixed(2)));

  chartInstance = new Chart(ctx, {
    type: 'line',
    data: {
      labels: labels,
      datasets: [
        {
          label: 'Nilai Aktual',
          data: actualData,
          borderColor: '#3498db',
          backgroundColor: 'rgba(52, 152, 219, 0.1)',
          borderWidth: 2,
          fill: false,
          tension: 0.1
        },
        {
          label: 'Hasil Peramalan',
          data: forecastData,
          borderColor: '#e74c3c',
          backgroundColor: 'rgba(231, 76, 60, 0.1)',
          borderWidth: 2,
          fill: false,
          tension: 0.1
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        title: {
          display: true,
          text: 'Grafik Peramalan vs Aktual',
          font: {
            size: 16
          }
        },
        legend: {
          display: true,
          position: 'top'
        }
      },
      scales: {
        y: {
          beginAtZero: false,
          title: {
            display: true,
            text: 'Nilai'
          }
        },
        x: {
          title: {
            display: true,
            text: 'Bulan'
          }
        }
      }
    }
  });
}

// Function to export peramalan results to Excel
function exportExcel() {
  if (!window.peramalanResults || window.peramalanResults.length === 0) {
    alert('Tidak ada data untuk diekspor. Lakukan peramalan terlebih dahulu.');
    return;
  }

  const hasil = window.peramalanResults;
  const exportData = hasil.map(item => ({
    'Bulan': item.bulan,
    'Nilai Aktual': item.aktual,
    'Hasil Peramalan': item.ramal.toFixed(2)
  }));

  // Calculate accuracy metrics
  const mape = calculateMAPE(hasil);
  const mse = calculateMSE(hasil);

  // Add accuracy info
  exportData.push({});
  exportData.push({ 'Bulan': 'METRIK AKURASI', 'Nilai Aktual': '', 'Hasil Peramalan': '' });
  exportData.push({ 'Bulan': 'MAPE (%)', 'Nilai Aktual': mape.toFixed(2), 'Hasil Peramalan': '' });
  exportData.push({ 'Bulan': 'MSE', 'Nilai Aktual': mse.toFixed(4), 'Hasil Peramalan': '' });

  // Create workbook and worksheet
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(exportData);

  // Auto-size columns
  const colWidths = [
    { wch: 10 }, // Bulan
    { wch: 15 }, // Nilai Aktual
    { wch: 15 }  // Hasil Peramalan
  ];
  ws['!cols'] = colWidths;

  // Add worksheet to workbook
  XLSX.utils.book_append_sheet(wb, ws, 'Hasil Peramalan');

  // Generate filename with timestamp
  const timestamp = new Date().toISOString().slice(0, 19).replace(/:/g, '-');
  const filename = `hasil_peramalan_${timestamp}.xlsx`;

  // Save file
  XLSX.writeFile(wb, filename);
  alert(`File berhasil diekspor sebagai: ${filename}`);
}

// Helper function to calculate MAPE (Mean Absolute Percentage Error)
function calculateMAPE(data) {
  let sum = 0;
  let count = 0;

  data.forEach(item => {
    if (item.aktual !== 0) { // Avoid division by zero
      sum += Math.abs((item.aktual - item.ramal) / item.aktual);
      count++;
    }
  });

  return count > 0 ? (sum / count) * 100 : 0;
}

// Helper function to calculate MSE (Mean Squared Error)
function calculateMSE(data) {
  let sum = 0;
  let count = 0;

  data.forEach(item => {
    const error = item.aktual - item.ramal;
    sum += error * error;
    count++;
  });

  return count > 0 ? sum / count : 0;
}

// ===============================
// ===== RANKING SAW =====
// ===============================

let rankRekapData = [];

const rankInput = document.getElementById("fileInputRank");
if(rankInput){
  rankInput.addEventListener("change", handleFileRank);
}

function handleFileRank(e){
  const file = e.target.files[0];
  const reader = new FileReader();

  reader.onload = function(event){
    const data = new Uint8Array(event.target.result);
    const workbook = XLSX.read(data,{type:'array'});
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rawData = XLSX.utils.sheet_to_json(sheet);

    const siswaMap={};

    rawData.forEach(row=>{
      const nama=row["Nama"];

      if(!siswaMap[nama]){
        siswaMap[nama]={
          matematika:[],
          ipa:[],
          ips:[],
          bahasa:[],
          kehadiran:[],
          prestasi:new Set()
        };
      }

      if(row["Matematika"]) siswaMap[nama].matematika.push(parseFloat(row["Matematika"]));
      if(row["IPA"]) siswaMap[nama].ipa.push(parseFloat(row["IPA"]));
      if(row["IPS"]) siswaMap[nama].ips.push(parseFloat(row["IPS"]));
      if(row["Bahasa"]) siswaMap[nama].bahasa.push(parseFloat(row["Bahasa"]));
      if(row["Kehadiran_pct"]) siswaMap[nama].kehadiran.push(parseFloat(row["Kehadiran_pct"]));
      if(row["Prestasi"]) siswaMap[nama].prestasi.add(row["Prestasi"]);
    });

    // Process the data to get averages and create rankRekapData
    rankRekapData = Object.keys(siswaMap).map(nama => ({
      nama: nama,
      matematika: siswaMap[nama].matematika.reduce((a, b) => a + b, 0) / siswaMap[nama].matematika.length || 0,
      ipa: siswaMap[nama].ipa.reduce((a, b) => a + b, 0) / siswaMap[nama].ipa.length || 0,
      ips: siswaMap[nama].ips.reduce((a, b) => a + b, 0) / siswaMap[nama].ips.length || 0,
      bahasa: siswaMap[nama].bahasa.reduce((a, b) => a + b, 0) / siswaMap[nama].bahasa.length || 0,
      kehadiran: siswaMap[nama].kehadiran.reduce((a, b) => a + b, 0) / siswaMap[nama].kehadiran.length || 0,
      prestasi: siswaMap[nama].prestasi.size // Count unique achievements
    }));

    // Display rekap data in table
    displayRekapData(rankRekapData);

    console.log('Data ranking berhasil diproses:', rankRekapData);
  };

  reader.readAsArrayBuffer(file);
}

// Function to display rekap data in table
function displayRekapData(data) {
  const rekapTable = document.getElementById('rekapTable');
  if (!rekapTable) return;

  const tbody = rekapTable.querySelector('tbody');
  tbody.innerHTML = '';

  data.forEach((siswa, index) => {
    const row = document.createElement('tr');
    row.innerHTML = `
      <td>${index + 1}</td>
      <td>${siswa.nama}</td>
      <td>${siswa.matematika.toFixed(2)}</td>
      <td>${siswa.ipa.toFixed(2)}</td>
      <td>${siswa.ips.toFixed(2)}</td>
      <td>${siswa.bahasa.toFixed(2)}</td>
      <td>${siswa.kehadiran.toFixed(2)}%</td>
      <td>${siswa.prestasi}</td>
    `;
    tbody.appendChild(row);
  });

  // Show rekap card
  document.getElementById('hasilCard').style.display = 'block';
}

// Function to calculate and update total bobot in real-time
function updateTotalBobot() {
  const bobot = {
    matematika: parseFloat(document.getElementById('bobotMatematika')?.value) || 0,
    ipa: parseFloat(document.getElementById('bobotIpa')?.value) || 0,
    ips: parseFloat(document.getElementById('bobotIps')?.value) || 0,
    bahasa: parseFloat(document.getElementById('bobotBahasa')?.value) || 0,
    kehadiran: parseFloat(document.getElementById('bobotKehadiran')?.value) || 0,
    prestasi: parseFloat(document.getElementById('bobotPrestasi')?.value) || 0
  };

  // Calculate total bobot
  const totalBobot = Object.values(bobot).reduce((sum, val) => sum + val, 0);
  const totalBobotElement = document.getElementById('totalBobot');
  const statusIndicator = document.getElementById('statusIndicator');

  if (totalBobotElement) {
    totalBobotElement.textContent = totalBobot + '%';

    // Add/remove 'over' class for styling
    if (totalBobot > 100) {
      totalBobotElement.classList.add('over');
      totalBobotElement.classList.remove('perfect');
    } else if (totalBobot === 100) {
      totalBobotElement.classList.remove('over');
      totalBobotElement.classList.add('perfect');
    } else {
      totalBobotElement.classList.remove('over', 'perfect');
    }
  }

  // Update status indicator
  if (statusIndicator) {
    if (totalBobot === 0) {
      statusIndicator.textContent = '⚪ Sistem siap';
      statusIndicator.style.color = '#95a5a6';
    } else if (totalBobot < 100) {
      statusIndicator.textContent = '🟡 Belum lengkap';
      statusIndicator.style.color = '#f39c12';
    } else if (totalBobot === 100) {
      statusIndicator.textContent = '🟢 Sempurna!';
      statusIndicator.style.color = '#27ae60';
    } else {
      statusIndicator.textContent = '🔴 Kelebihan';
      statusIndicator.style.color = '#e74c3c';
    }
  }
}

// Function to initialize bobot input listeners
function initializeBobotListeners() {
  console.log('Initializing bobot listeners...');

  // Wait a bit to ensure DOM is fully ready
  setTimeout(() => {
    const bobotInputs = [
      'bobotMatematika',
      'bobotIpa',
      'bobotIps',
      'bobotBahasa',
      'bobotKehadiran',
      'bobotPrestasi'
    ];

    let attachedCount = 0;
    bobotInputs.forEach(inputId => {
      const input = document.getElementById(inputId);
      if (input) {
        input.addEventListener('input', updateTotalBobot);
        input.addEventListener('change', updateTotalBobot);
        console.log(`Attached listeners to ${inputId}`);
        attachedCount++;
      } else {
        console.error(`Input ${inputId} not found!`);
      }
    });

    console.log(`Attached listeners to ${attachedCount} inputs`);

    // Initial calculation
    updateTotalBobot();

    // Update status indicator
    const statusIndicator = document.getElementById('statusIndicator');
    if (statusIndicator) {
      statusIndicator.textContent = attachedCount === 6 ? '🟢 Sistem aktif' : '🔴 Error: ' + attachedCount + '/6 inputs';
      statusIndicator.style.color = attachedCount === 6 ? '#27ae60' : '#e74c3c';
    }
  }, 100);
}

// Function to calculate ranking using SAW method
function hitungRanking() {
  // Get bobot values
  const bobot = {
    matematika: parseFloat(document.getElementById('bobotMatematika').value) || 0,
    ipa: parseFloat(document.getElementById('bobotIpa').value) || 0,
    ips: parseFloat(document.getElementById('bobotIps').value) || 0,
    bahasa: parseFloat(document.getElementById('bobotBahasa').value) || 0,
    kehadiran: parseFloat(document.getElementById('bobotKehadiran').value) || 0,
    prestasi: parseFloat(document.getElementById('bobotPrestasi').value) || 0
  };

  // Calculate total bobot for validation
  const totalBobot = Object.values(bobot).reduce((sum, val) => sum + val, 0);

  // Validate total bobot
  if (totalBobot !== 100) {
    alert('Total bobot harus 100%');
    return;
  }

  // Normalize bobot (convert to decimal)
  Object.keys(bobot).forEach(key => {
    bobot[key] = bobot[key] / 100;
  });

  // Calculate SAW scores
  const rankingData = [];

  if (rankRekapData.length === 0) {
    alert('Tidak ada data ranking. Upload file Excel terlebih dahulu.');
    return;
  }

  rankRekapData.forEach(siswa => {
    const score = (
      siswa.matematika * bobot.matematika +
      siswa.ipa * bobot.ipa +
      siswa.ips * bobot.ips +
      siswa.bahasa * bobot.bahasa +
      siswa.kehadiran * bobot.kehadiran +
      siswa.prestasi * bobot.prestasi
    );

    rankingData.push({
      nama: siswa.nama,
      score: score.toFixed(2)
    });
  });

  // Sort by score descending
  rankingData.sort((a, b) => parseFloat(b.score) - parseFloat(a.score));

  // Display ranking results
  displayRankingResults(rankingData);
}

// Function to display ranking results
function displayRankingResults(data) {
  const rankingTable = document.getElementById('rankingTable');
  if (!rankingTable) return;

  const tbody = rankingTable.querySelector('tbody');
  tbody.innerHTML = '';

  data.forEach((siswa, index) => {
    const row = document.createElement('tr');
    row.innerHTML = `
      <td>${index + 1}</td>
      <td>${siswa.nama}</td>
      <td>${siswa.score}</td>
    `;
    tbody.appendChild(row);
  });

  // Show ranking card
  document.getElementById('rankingCard').style.display = 'block';
}

// Function to export ranking results to Excel
function exportToExcel() {
  if (!rankRekapData || rankRekapData.length === 0) {
    alert('Tidak ada data ranking untuk diekspor. Lakukan perhitungan ranking terlebih dahulu.');
    return;
  }

  // Prepare data for export
  const exportData = rankRekapData.map((siswa, index) => ({
    'Peringkat': index + 1,
    'Nama': siswa.nama,
    'Matematika': siswa.matematika.toFixed(2),
    'IPA': siswa.ipa.toFixed(2),
    'IPS': siswa.ips.toFixed(2),
    'Bahasa': siswa.bahasa.toFixed(2),
    'Kehadiran': siswa.kehadiran.toFixed(2),
    'Prestasi': siswa.prestasi
  }));

  // Create workbook and worksheet
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(exportData);

  // Auto-size columns
  const colWidths = [
    { wch: 10 }, // Peringkat
    { wch: 20 }, // Nama
    { wch: 12 }, // Matematika
    { wch: 12 }, // IPA
    { wch: 12 }, // IPS
    { wch: 12 }, // Bahasa
    { wch: 12 }, // Kehadiran
    { wch: 12 }  // Prestasi
  ];
  ws['!cols'] = colWidths;

  // Add worksheet to workbook
  XLSX.utils.book_append_sheet(wb, ws, 'Hasil Ranking');

  // Generate filename with timestamp
  const timestamp = new Date().toISOString().slice(0, 19).replace(/:/g, '-');
  const filename = `hasil_ranking_${timestamp}.xlsx`;

  // Save file
  XLSX.writeFile(wb, filename);
  alert(`File berhasil diekspor sebagai: ${filename}`);
}

// ===== SISTEM PAKAR - LOVE LANGUAGE QUIZ =====
// ==============================================

// =====================
// DATA 8 PAKET SOAL
// =====================
const questionGroups = [
    [
        { text: "Pasanganku membantuku menyelesaikan masalahku", category: "Acts of Service" },
        { text: "Menghabiskan waktu berdua saja", category: "Quality Time" },
        { text: "Seseorang yang kucinta mengirimkan pesan tanpa sebab khusus", category: "Words of Affirmation" },
        { text: "Pasangan memberikan hadiah kecil", category: "Receiving Gifts" },
        { text: "Aku duduk berdekatan dengan pasangan", category: "Physical Touch" },
    ],
    [
        { text: "Pasangan melakukan sesuatu tiba-tiba untuk membantuku", category: "Acts of Service" },
        { text: "Aku dapat menghabiskan waktu dengan pasangan tanpa diganggu apapun", category: "Quality Time" },
        { text: "Aku mendengar dari orang lain bahwa pasangan mencintaiku", category: "Words of Affirmation" },
        { text: "Pasangan memberikan hadiah kejutan", category: "Receiving Gifts" },
        { text: "Aku memeluk orang yang kucintai", category: "Physical Touch" },
    ],
    [
        { text: "Pasangan membantuku mengerjakan tugas", category: "Acts of Service" },
        { text: "Aku berada dekat pasangan, tidak melakukan apapun", category: "Quality Time" },
        { text: "Aku dipuji secara tiba-tiba oleh pasangan", category: "Words of Affirmation" },
        { text: "Aku menerima hadiah dari pasangan", category: "Receiving Gifts" },
        { text: "Aku bisa menyentuh pasanganku dengan nyaman", category: "Physical Touch" },
    ],
    [
        { text: "Pasangan benar-benar membantuku sesuai dengan janjinya", category: "Acts of Service" },
        { text: "Dapat kesempatan untuk jalan-jalan dengan pasangan", category: "Quality Time" },
        { text: "Pasangan mengatakan dia bangga padaku", category: "Words of Affirmation" },
        { text: "Secara tiba-tiba mendapatkan hadiah kecil", category: "Receiving Gifts" },
        { text: "Pasangan merangkulku di public", category: "Physical Touch" },
    ],
    [
        { text: "Punggungku dipijat oleh pasangan", category: "Acts of Service" },
        { text: "Bisa berada di sekitar pasangan", category: "Quality Time" },
        { text: "Aku mendapatkan pujian dari pasangan", category: "Words of Affirmation" },
        { text: "Pasangan memberikan sesuatu yang menunjukkan kerinduan", category: "Receiving Gifts" },
        { text: "Aku bisa dengan nyaman berpegangan tangan, atau merangkul pasangan", category: "Physical Touch" },
    ],
    [
        { text: "Pasangan menggantikanku melakukan hal yang tidak kusukai", category: "Acts of Service" },
        { text: "Pasanganku memiliki ketertarikan yang sama denganku", category: "Quality Time" },
        { text: "Pasangan bereaksi positif ke pencapaianku", category: "Words of Affirmation" },
        { text: "Pasangan memberikan hadiah yang bagus dan menarik", category: "Receiving Gifts" },
        { text: "Aku merasa terhubung dengan pasangan lewat pelukan", category: "Physical Touch" },
    ],
    [
        { text: "Pasangan mengerjakan pekerjaan rumahku untukku", category: "Acts of Service" },
        { text: "Pasanganku berlibur bersama ke tempat yang aku ingin kunjungi", category: "Quality Time" },
        { text: "Penampilanku dipuji oleh pasangan", category: "Words of Affirmation" },
        { text: "Aku mendapatkan hadiah barang yang sulit ditemukan", category: "Receiving Gifts" },
        { text: "Aku bisa dengan nyaman bersentuhan dengan pasangan di public", category: "Physical Touch" },
    ],
    [
        { text: "Pasangan berusaha keras untuk melakukan pekerjaan yang merepotkanku", category: "Acts of Service" },
        { text: "Pasangan meluangkan waktu untuk mendengarkan perasaanku", category: "Quality Time" },
        { text: "Pasanganku memuji pakaianku hari ini", category: "Words of Affirmation" },
        { text: "Pasangan memberikan bunga dan coklat saat hari kasih sayang", category: "Receiving Gifts" },
        { text: "Aku dekat secara fisik ke pasangan", category: "Physical Touch" },
    ],
];

// =====================
// NAIVE BAYES
// =====================
const priors = {
    "Acts of Service": 0.2,
    "Quality Time": 0.2,
    "Words of Affirmation": 0.2,
    "Receiving Gifts": 0.2,
    "Physical Touch": 0.2,
};

function naiveBayesPredict(selected) {
    let results = {};

    Object.keys(priors).forEach(cat => {
        let prob = Math.log(priors[cat]);
        selected.forEach(sel => {
            if (sel === cat) prob += Math.log(0.8);
            else prob += Math.log(0.05);
        });
        results[cat] = prob;
    });

    let max = Math.max(...Object.values(results));
    let sum = 0;

    Object.keys(results).forEach(k => {
        results[k] = Math.exp(results[k] - max);
        sum += results[k];
    });

    Object.keys(results).forEach(k => {
        results[k] = (results[k] / sum).toFixed(4);
    });

    return results;
}

// =====================
// RENDER PERTANYAAN
// =====================
let index = 0;
let picked = [];

function showQuestionSet(i) {
    let block = document.createElement("div");
    block.className = "question-block";

    block.innerHTML = `<p class="question-text">Pertanyaan ${i + 1}</p>`;

    let choicesDiv = document.createElement("div");
    choicesDiv.className = "choices";

    questionGroups[i].forEach(choice => {
        let item = document.createElement("div");
        item.className = "choice";

        item.innerHTML = `
            <input type="radio" name="q${i}" value="${choice.category}">
            <label>${choice.text}</label>
        `;

        item.addEventListener("click", () => {
            picked[i] = choice.category;

            if (index < questionGroups.length - 1) {
                index++;
                showQuestionSet(index);
            } else {
                showSubmitButton();
            }
        });

        choicesDiv.appendChild(item);
    });

    block.appendChild(choicesDiv);
    document.getElementById("questionArea").appendChild(block);
}

// =====================
// TOMBOL SUBMIT (HANYA 1X)
// =====================
function showSubmitButton() {
    if (document.getElementById("submitButton")) return;

    let btn = document.createElement("button");
    btn.id = "submitButton";
    btn.className = "submit-btn";
    btn.innerText = "Lihat Hasil Love Language";

    btn.onclick = () => {
        let result = naiveBayesPredict(picked);
        showResult(result);
    };

    document.getElementById("questionArea").appendChild(btn);
}

// =====================
// HASIL TABEL
// =====================
function showResult(result) {
    let div = document.createElement("div");
    div.className = "result-card";

    let best = Object.keys(result).reduce((a,b)=> result[a] > result[b] ? a : b);

    div.innerHTML = `
        <h2>Hasil Love Language Kamu</h2>

        <div class="dominant-result">
            <b>Love Language Dominan:</b> ${best}
        </div>

        <table class="result-table">
            <tr>
                <th>Love Language</th>
                <th>Probabilitas</th>
            </tr>

            ${Object.keys(result).map(cat => `
                <tr>
                    <td>${cat}</td>
                    <td>${(result[cat] * 100).toFixed(2)}%</td>
                </tr>
            `).join("")}
        </table>
    `;

    document.body.appendChild(div);
    div.scrollIntoView({ behavior: "smooth" });
}

// Initialize the love language quiz when DOM is loaded
function initializeLoveLanguageQuiz() {
    // Clear any existing content
    const questionArea = document.getElementById("questionArea");
    if (questionArea) {
        questionArea.innerHTML = "";
        // Start the quiz
        showQuestionSet(0);
    }
}

// Reset the quiz to take it again
function retakeQuiz() {
    index = 0;
    picked = [];

    // Clear question area and results
    const questionArea = document.getElementById("questionArea");
    if (questionArea) {
        questionArea.innerHTML = "";
    }

    // Remove result card if exists
    const resultCard = document.querySelector(".result-card");
    if (resultCard) {
        resultCard.remove();
    }

    // Restart quiz
    showQuestionSet(0);
}

// ===== NAVIGATION SYSTEM =====
function showSection(sectionName) {
  // Validate section name
  const validSections = ['peramalan', 'perangkingan', 'pakar'];
  if (!validSections.includes(sectionName)) {
    console.error('Invalid section name:', sectionName);
    return;
  }

  // Hide all sections
  validSections.forEach(section => {
    const element = document.getElementById(section + '-section');
    if (element) {
      element.style.display = 'none';
    }
  });

  // Remove active class from all menu items
  const menuItems = document.querySelectorAll('.menu li');
  menuItems.forEach(item => item.classList.remove('active'));

  // Show selected section
  const targetSection = document.getElementById(sectionName + '-section');
  if (targetSection) {
    targetSection.style.display = 'flex';
  }

  // Add active class to clicked menu item
  if (event && event.target) {
    event.target.classList.add('active');
  }
}

// ===== INITIALIZATION =====
document.addEventListener('DOMContentLoaded', function() {
  console.log('DOM Content Loaded, initializing...'); // Debug log

  // Initialize navigation - show peramalan by default
  showSection('peramalan');

  // Initialize love language quiz
  initializeLoveLanguageQuiz();

  // Initialize bobot input listeners for real-time calculation
  initializeBobotListeners();

  console.log('Sistem Analisis Cerdas initialized successfully');
});