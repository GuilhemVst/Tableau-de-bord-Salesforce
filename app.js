// Global State for Uploads
let resWorkbook = null;
let pipeWorkbook = null;

const dropZoneRes = document.getElementById('drop-zone-res');
const fileInputRes = document.getElementById('file-res');
const dropZonePipe = document.getElementById('drop-zone-pipe');
const fileInputPipe = document.getElementById('file-pipe');

const uploadStatus = document.getElementById('upload-status');
const uploadScreen = document.getElementById('upload-screen');
const dashboardScreen = document.getElementById('dashboard-screen');
const btnGenerateDash = document.getElementById('btn-generate-dash');

function setupDropZone(dropZone, fileInput, type) {
    if (!dropZone || !fileInput) return;
    ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
      dropZone.addEventListener(eventName, preventDefaults, false);
      document.body.addEventListener(eventName, preventDefaults, false);
    });

    ['dragenter', 'dragover'].forEach(eventName => {
      dropZone.addEventListener(eventName, () => dropZone.classList.add('dragover'), false);
    });

    ['dragleave', 'drop'].forEach(eventName => {
      dropZone.addEventListener(eventName, () => dropZone.classList.remove('dragover'), false);
    });

    dropZone.addEventListener('drop', (e) => {
      if (e.dataTransfer.files.length > 0) handleFile(e.dataTransfer.files[0], type);
    });

    fileInput.addEventListener('change', (e) => {
      if (e.target.files.length > 0) handleFile(e.target.files[0], type);
    });
}
function preventDefaults(e) { e.preventDefault(); e.stopPropagation(); }

setupDropZone(dropZoneRes, fileInputRes, 'res');
setupDropZone(dropZonePipe, fileInputPipe, 'pipe');

function handleFile(file, type) {
  uploadStatus.style.display = 'block';
  uploadStatus.textContent = 'Lecture du fichier \"' + file.name + '\"...';
  
  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, {type: 'array'});
      
      if (type === 'res') {
          resWorkbook = workbook;
          document.getElementById('icon-res').className = 'bx bx-check-circle';
          document.getElementById('icon-res').style.color = 'var(--success)';
          document.getElementById('drop-zone-res').style.borderColor = 'var(--success)';
          btnGenerateDash.disabled = false;
      } else if (type === 'pipe') {
          pipeWorkbook = workbook;
          document.getElementById('icon-pipe').className = 'bx bx-check-circle';
          document.getElementById('icon-pipe').style.color = 'var(--success)';
          document.getElementById('drop-zone-pipe').style.borderColor = 'var(--success)';
      }
      
      uploadStatus.textContent = 'Fichier chargé avec succès !';
    } catch (err) {
      console.error(err);
      uploadStatus.textContent = 'Erreur lors de la lecture : ' + err.message;
      uploadStatus.style.color = 'var(--danger)';
    }
  };
  reader.readAsArrayBuffer(file);
}

btnGenerateDash.addEventListener('click', () => {
    if (!resWorkbook) return;
    
    uploadStatus.style.display = 'block';
    uploadStatus.textContent = 'Génération du tableau de bord...';

    setTimeout(() => {
        processData(resWorkbook, 'resources');
        if (pipeWorkbook) {
            processData(pipeWorkbook, 'pipe');
            renderCrossKpi();
        }
        
        uploadScreen.style.display = 'none';
        dashboardScreen.style.display = 'flex';
    }, 100);
});

let chartInstance = null;

window.pipeData = [];
window.pipeHeaders = [];

function processData(workbook, dataType) {
  const valoRevName = workbook.SheetNames.find(s => s.toLowerCase().includes('valo rev'));
  const fallbackName = workbook.SheetNames.find(s => s.toLowerCase().includes('prev_money')) || workbook.SheetNames[0];
  const sheetNameToUse = valoRevName || fallbackName;

  // We read as 2D array to find the exact header row
  const rawData = XLSX.utils.sheet_to_json(workbook.Sheets[sheetNameToUse], { header: 1, defval: '' });
  
  if (!rawData || rawData.length === 0) {
    alert("Impossible de trouver des données dans l'onglet.");
    return;
  }
  
  // Find the row containing "NOM" (since top rows are often titles/totals)
  let headerIndex = 0;
  for (let i = 0; i < Math.min(20, rawData.length); i++) {
     const rowStr = rawData[i].join('|').toUpperCase();
     if (rowStr.includes('NOM')) {
        headerIndex = i;
        break;
     }
  }
  
  // Extract Month Name (usually located one row above the headers, around column 4-5)
  let monthsList = [];
  let monthName = "";
  if (headerIndex > 0 && rawData[headerIndex - 1]) {
     const monthRow = rawData[headerIndex - 1];
     for (let j = 0; j < monthRow.length; j++) {
        const val = monthRow[j] ? monthRow[j].toString().trim() : '';
        if (val.length >= 3 && /^[A-Za-z]+$/.test(val.normalize("NFD").replace(/[\u0300-\u036f]/g, ""))) {
           const lowerVal = val.toLowerCase();
           const blacklist = ["total", "seuil", "pour", "visibilite", "bench", "liens", "acceder", "sur", "lien"];
           if (!blacklist.includes(lowerVal)) {
              let mName = val.charAt(0).toUpperCase() + val.slice(1).toLowerCase();
              if (!monthsList.includes(mName)) monthsList.push(mName);
              if (!monthName) monthName = mName;
           }
        }
     }
  }
  document.getElementById('dash-month').textContent = monthName ? `- ${monthName}` : '';
  
  const rawHeaders = rawData[headerIndex];
  const uniqueHeaders = [];
  
  // Also expose share function
  window.shareApp = function() {
      const msg = `Voici le tableau de bord des disponibilités !\nPour l'ouvrir, collez ce chemin dans Edge ou Chrome :\n${window.location.href}`;
      navigator.clipboard.writeText(window.location.href).then(() => {
          alert('Le lien du tableau de bord a été copié dans le presse-papier ! Vous pouvez le coller dans Teams ou un email.');
      }).catch(() => {
          alert("Lien du tableau de bord : " + window.location.href);
      });
  };
  const headers = rawHeaders.map((h, idx) => {
     let val = h ? h.toString().trim() : '';
     if (!val) return '';
     if (uniqueHeaders.includes(val)) { val = val + '_' + idx; }
     uniqueHeaders.push(val);
     return val;
  });
  console.log("Sheet Used:", sheetNameToUse, "| Header Row Index:", headerIndex);
  console.log("Detected Columns:", headers);
  
  // Map rows to objects
  const data = [];
  for (let i = headerIndex + 1; i < rawData.length; i++) {
     let obj = {};
     headers.forEach((h, idx) => { if(h) obj[h] = rawData[i][idx]; });
     
     if (dataType === 'pipe') {
         // Pipe rows likely use Account Name or Opportunity Name
         if (obj['Opportunity Name'] || obj['Account Name'] || obj[headers[0]]) {
             data.push(obj);
         }
     } else {
         if (obj['NOM'] || obj['Nom'] || obj['name'] || obj['NOM_0']) data.push(obj);
     }
  }

  if (dataType === 'pipe') {
      window.pipeData = data;
      window.pipeHeaders = headers;
      return; // Skip drawing KPIs for the pipe on the default dashboard logic
  }

  // Expose variables globally so ai-chat.js can use them
  window.dashboardData = data;
  window.dashboardHeaders = headers;
  window.dashboardMonthsList = monthsList;
  
  // Find critical columns dynamically
  window.nameCol = headers.find(h => h.match(/^NOM$/i)) || headers[0];
  window.prenomCol = headers.find(h => h.match(/^PRENOM$/i) || h.match(/^PR.NOM$/i));
  window.roleCol = headers.find(h => h.match(/domaine|grade|r.le|gcm/i)) || '';
  
  // Exact mapping for AR and UR
  window.arCol = headers.find(h => h.match(/^AR$/i) || h.match(/^AR\s/i) || h.match(/activity.*rev/i) || h.match(/^AR|AR Global/i));
  window.urCol = headers.find(h => h.match(/^UR$/i) || h.match(/^UR\s/i) || h.match(/^PROD/i) || h.match(/^UR|UR Global/i));
  
  window.applyRoleFilter('');
}

window.renderCrossKpi = function() {
    if (!window.pipeData || window.pipeData.length === 0) return;
    
    // Example: Create a new KPI card dynamically if Pipe data is available
    let totalPipe = window.pipeData.length;
    
    // Very naive calculation of total pipe sum
    let pipeSum = 0;
    const revCol = window.pipeHeaders.find(h => h.match(/Order entry|Revenue/i));
    if (revCol) {
       window.pipeData.forEach(r => {
           let v = parseFloat(r[revCol]);
           if (!isNaN(v)) pipeSum += v;
       });
    }

    const kpiGrid = document.getElementById('kpi-grid');
    if (kpiGrid && !document.getElementById('kpi-pipe')) {
        const kpiBlock = document.createElement('div');
        kpiBlock.className = 'glass kpi-card';
        kpiBlock.style.borderColor = 'var(--accent-primary)';
        kpiBlock.innerHTML = `
            <span class="kpi-title">Opportunités Actives (Pipe)</span>
            <span class="kpi-value" id="kpi-pipe">${totalPipe}</span>
            <span class="kpi-trend trend-up"><i class='bx bx-line-chart'></i> ${pipeSum > 0 ? (pipeSum / 1000).toFixed(0) + 'k€' : 'Analyse croisée prête'}</span>
        `;
        kpiGrid.appendChild(kpiBlock);
    }
}

window.applyRoleFilter = function(roleFilterSubstring) {
  if (!window.dashboardData || window.dashboardData.length === 0) return;

  let inactiveUsers = [];
  let statusCounts = { 'Activité / En mission': 0, 'Disponible / Inactif': 0 };
  let roleStats = {}; 
  let totalOccupation = 0;
  let occupationCount = 0;
  let totalUsers = 0;

  const JoursDansLeMois = 22; 

  window.dashboardData.forEach((row, idx) => {
    let roleOrStatus = window.roleCol && row[window.roleCol] ? row[window.roleCol].toString() : 'Inconnu';
    
    // AI FILTER LOGIC
    if (roleFilterSubstring && roleFilterSubstring.trim() !== '') {
       if (!roleOrStatus.toLowerCase().includes(roleFilterSubstring.toLowerCase())) {
          return; // Skip if it doesn't match
       }
    }

    let name = row[window.nameCol];
    if (!name || name.toString().trim() === '') return;
    
    if (window.prenomCol && row[window.prenomCol]) {
       name += ' ' + row[window.prenomCol];
    }
    
    totalUsers++;
    
    if (!roleStats[roleOrStatus]) {
       roleStats[roleOrStatus] = { active: 0, inactive: 0 };
    }
    
    let arPct = 0;
    if (window.arCol && row[window.arCol] !== undefined && row[window.arCol] !== '') {
       let strVal = row[window.arCol].toString();
       let v = parseFloat(strVal.replace(',', '.'));
       if (!isNaN(v)) {
          if (strVal.includes('%') || v > 1) {
             arPct = v / 100;
          } else {
             arPct = v;
          }
       }
    }
    
    let urDays = 0;
    if (window.urCol && row[window.urCol] !== undefined && row[window.urCol] !== '') {
       let v = parseFloat(row[window.urCol].toString().replace(',', '.'));
       if (!isNaN(v)) urDays = v;
    }
    
    let totalActivity = urDays;
    let inactivityDays = JoursDansLeMois - totalActivity;
    let inactivityPct = inactivityDays / JoursDansLeMois;
    
    let isAvailable = (arPct < 0.50) || (inactivityPct > 0.30);
    
    let occupationDisplay = 100 - (inactivityPct * 100);
    if (occupationDisplay < 0) occupationDisplay = 0;
    if (occupationDisplay > 100) occupationDisplay = 100;
    
    if (isAvailable) {
      inactiveUsers.push({
        name: name,
        role: roleOrStatus,
        inactivity: Math.round(inactivityPct * 100),
        ar: Math.round(arPct * 100),
        ur: Math.round(urDays), 
        reason: (inactivityPct > 0.30) ? `Inactif: ${Math.round(inactivityPct*100)}%` : `AR faible: ${Math.round(arPct*100)}%`
      });
      statusCounts['Disponible / Inactif']++;
      roleStats[roleOrStatus].inactive++;
    } else {
      statusCounts['Activité / En mission']++;
      roleStats[roleOrStatus].active++;
    }
    
    totalOccupation += occupationDisplay;
    occupationCount++;
  });

  const avgOccupation = occupationCount > 0 ? (totalOccupation / occupationCount).toFixed(1) : 0;
  
  inactiveUsers.sort((a, b) => b.inactivity - a.inactivity);

  document.getElementById('kpi-total').textContent = totalUsers;
  document.getElementById('kpi-inactive').textContent = inactiveUsers.length;
  document.getElementById('kpi-avg-occupation').textContent = avgOccupation + '%';
  
  const tbody = document.getElementById('inactive-table-body');
  tbody.innerHTML = '';
  
  if (inactiveUsers.length === 0) {
    if (totalUsers === 0) {
       tbody.innerHTML = `<tr><td colspan="3" style="text-align: center; color: var(--text-muted)">Aucune ressource trouvée avec ce filtre.</td></tr>`;
    } else {
       tbody.innerHTML = `<tr><td colspan="3" style="text-align: center; color: var(--text-muted)">Aucune ressource inactive détectée.</td></tr>`;
    }
  } else {
    inactiveUsers.slice(0, 100).forEach(user => {
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td style="font-weight: 500">${user.name}</td>
        <td>${user.role}</td>
        <td>
           <span class="badge inactive">${user.reason}</span>
        </td>
      `;
      tbody.appendChild(tr);
    });
  }

  // --- FORECAST LOGIC ---
  const allProdCols = window.dashboardHeaders.filter(h => h.match(/^PROD/i) || h.match(/^UR$/i) || h.match(/^UR_/i));
  const allArCols = window.dashboardHeaders.filter(h => h.match(/^AR$/i) || h.match(/^AR_/i) || h.match(/^AR\s/i));

  const numMonths = Math.min(allProdCols.length, allArCols.length);
  let forecastData = { months: [], active: [], inactive: [] };

  for (let m = 0; m < numMonths; m++) {
      let mActive = 0;
      let mInactive = 0;
      let mName = window.dashboardMonthsList[m] || `Mois ${m+1}`;
      forecastData.months.push(mName);
      
      window.dashboardData.forEach(row => {
          let roleOrStatus = window.roleCol && row[window.roleCol] ? row[window.roleCol].toString() : 'Inconnu';
          if (roleFilterSubstring && roleFilterSubstring.trim() !== '') {
             if (!roleOrStatus.toLowerCase().includes(roleFilterSubstring.toLowerCase())) return;
          }

          let arPct = 0;
          let arCell = row[allArCols[m]];
          if (arCell !== undefined && arCell !== '') {
             let strVal = arCell.toString();
             let v = parseFloat(strVal.replace(',', '.'));
             if (!isNaN(v)) arPct = (strVal.includes('%') || v > 1) ? (v / 100) : v;
          }
          
          let urDays = 0;
          let urCell = row[allProdCols[m]];
          if (urCell !== undefined && urCell !== '') {
             let v = parseFloat(urCell.toString().replace(',', '.'));
             if (!isNaN(v)) urDays = v;
          }
          
          let inactPct = (JoursDansLeMois - urDays) / JoursDansLeMois;
          
          if (arPct < 0.50 || inactPct > 0.30) {
             mInactive++;
          } else {
             mActive++;
          }
      });
      forecastData.active.push(mActive);
      forecastData.inactive.push(mInactive);
  }

  renderChart(statusCounts);
  renderRoleChart(roleStats);
  if (numMonths > 0) renderForecastChart(forecastData);
}

let forecastChartInstance = null;

function renderForecastChart(data) {
  const ctx = document.getElementById('forecastChart').getContext('2d');
  if (forecastChartInstance) { forecastChartInstance.destroy(); }
  
  forecastChartInstance = new Chart(ctx, {
    type: 'line',
    data: {
      labels: data.months,
      datasets: [
        {
          label: 'Activité / En mission',
          data: data.active,
          borderColor: 'rgba(59, 130, 246, 1)',
          backgroundColor: 'rgba(59, 130, 246, 0.2)',
          borderWidth: 2,
          fill: true,
          tension: 0.3
        },
        {
          label: 'Disponible / Inactif',
          data: data.inactive,
          borderColor: 'rgba(239, 68, 68, 1)',
          backgroundColor: 'rgba(239, 68, 68, 0.2)',
          borderWidth: 2,
          fill: true,
          tension: 0.3
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        x: { ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.05)' } },
        y: { ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.05)' }, beginAtZero: true }
      },
      plugins: {
        legend: { position: 'top', labels: { usePointStyle: true, color: '#f8fafc' } }
      }
    }
  });
}

let roleChartInstance = null;

function renderRoleChart(roleStats) {
  const ctx = document.getElementById('roleChart').getContext('2d');
  if (roleChartInstance) { roleChartInstance.destroy(); }
  
  // Sort roles by total count
  const roles = Object.keys(roleStats).sort((a,b) => (roleStats[b].active+roleStats[b].inactive) - (roleStats[a].active+roleStats[a].inactive));
  
  const activeData = roles.map(r => roleStats[r].active);
  const inactiveData = roles.map(r => roleStats[r].inactive);
  
  roleChartInstance = new Chart(ctx, {
    type: 'bar',
    data: {
      labels: roles,
      datasets: [
        {
          label: 'Activité / En mission',
          data: activeData,
          backgroundColor: 'rgba(59, 130, 246, 0.8)',
          borderColor: 'rgba(59, 130, 246, 1)',
          borderWidth: 1
        },
        {
          label: 'Disponible / Inactif',
          data: inactiveData,
          backgroundColor: 'rgba(239, 68, 68, 0.8)',
          borderColor: 'rgba(239, 68, 68, 1)',
          borderWidth: 1
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        x: { stacked: true, ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.05)' } },
        y: { stacked: true, ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.05)' } }
      },
      plugins: {
        legend: { position: 'top', labels: { usePointStyle: true, color: '#f8fafc' } }
      }
    }
  });
}

function renderChart(statusCounts) {
  const ctx = document.getElementById('availabilityChart').getContext('2d');
  
  if (chartInstance) { chartInstance.destroy(); }
  
  Chart.defaults.color = '#94a3b8';
  Chart.defaults.font.family = "'Inter', sans-serif";

  chartInstance = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels: Object.keys(statusCounts),
      datasets: [{
        data: Object.values(statusCounts),
        backgroundColor: [
          'rgba(59, 130, 246, 0.8)', // Mission
          'rgba(239, 68, 68, 0.8)'   // Dispo
        ],
        borderColor: [
          'rgba(59, 130, 246, 1)',
          'rgba(239, 68, 68, 1)'
        ],
        borderWidth: 1,
        hoverOffset: 4
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: 'bottom', labels: { padding: 20, usePointStyle: true, color: '#f8fafc' }}
      },
      cutout: '70%'
    }
  });
}

// ==========================================
// AI TOOL CALLING API (GLOBAL FUNCTIONS)
// ==========================================

window.toggleWidgetVisibility = function(widgetId, isVisible) {
   let el = document.getElementById(widgetId);
   if (el) {
       el.style.display = isVisible ? '' : 'none';
   }
}

window.addDynamicChart = function(title, chartType, dataSource, groupByColumnSubstring, valueColumnSubstring, aggregationMethod) {
    let sourceData = window.dashboardData;
    let sourceHeaders = window.dashboardHeaders;
    
    if (dataSource === 'pipe') {
        if (!window.pipeData || window.pipeData.length === 0) return "Fichier Pipe non chargé.";
        sourceData = window.pipeData;
        sourceHeaders = window.pipeHeaders;
    } else {
        if (!sourceData || sourceData.length === 0) return "Fichier Ressources non chargé.";
    }
    
    // 1. Find exact column matching the substring requested by AI
    const groupCol = sourceHeaders.find(h => h.toLowerCase().includes(groupByColumnSubstring.toLowerCase())) || sourceHeaders[0];
    let valCol = null;
    if (valueColumnSubstring) {
       valCol = sourceHeaders.find(h => h.toLowerCase().includes(valueColumnSubstring.toLowerCase()));
    }

    // 2. Perform Grouping and Aggregation calculation
    let groups = {}; 
    sourceData.forEach(row => {
        let rawKey = row[groupCol];
        if (rawKey === undefined || rawKey === '') return;
        let key = rawKey.toString().trim();
        
        let val = 0;
        if (valCol && row[valCol] !== undefined) {
             let vStr = row[valCol].toString().replace(',', '.');
             let parsed = parseFloat(vStr);
             if (!isNaN(parsed)) val = parsed;
        }

        if (!groups[key]) groups[key] = { count: 0, sum: 0 };
        groups[key].count += 1;
        groups[key].sum += val;
    });

    // 3. Flatten data for Chart.js
    let labels = Object.keys(groups);
    let chartData = [];
    labels.forEach(k => {
        if (aggregationMethod === "count") {
             chartData.push(groups[k].count);
        } else if (aggregationMethod === "sum") {
             chartData.push(groups[k].sum);
        } else if (aggregationMethod === "average" || aggregationMethod === "avg") {
             chartData.push(groups[k].count > 0 ? (groups[k].sum / groups[k].count) : 0);
        } else {
             chartData.push(groups[k].count); 
        }
    });

    // 4. Sort descending for better visuals
    let combined = labels.map((l, i) => ({ label: l, value: chartData[i] }));
    combined.sort((a, b) => b.value - a.value);
    
    // If there are too many segments (e.g. grouped by Name), keep top 15 and group rest into "Autres"
    if (combined.length > 20) {
        let topData = combined.slice(0, 15);
        let othersSum = combined.slice(15).reduce((acc, curr) => acc + curr.value, 0);
        if (othersSum > 0) topData.push({ label: 'Autres', value: othersSum });
        combined = topData;
    }
    
    labels = combined.map(c => c.label);
    chartData = combined.map(c => c.value);

    // 5. Generate UI Element dynamically
    const containerId = 'dynamic-chart-' + Date.now();
    const canvasId = 'canvas-' + containerId;
    
    const chartWrapper = document.createElement('div');
    chartWrapper.className = 'glass chart-container';
    chartWrapper.id = containerId;
    chartWrapper.style.flex = '1 1 calc(50% - 1.5rem)';
    chartWrapper.style.minWidth = '400px';
    chartWrapper.style.minHeight = '350px';
    chartWrapper.style.position = 'relative';
    chartWrapper.style.animation = 'fadeIn 0.5s ease-out';

    chartWrapper.innerHTML = `
        <div style="display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 1rem;">
             <h3 class="chart-title" style="margin-bottom:0;">${title}</h3>
             <div style="display: flex; gap: 0.5rem;">
                 <button onclick="downloadChart('${canvasId}', 'graphique_personnalise')" class="ai-close-btn" style="font-size: 1.2rem; cursor: pointer;" title="Télécharger"><i class='bx bx-camera'></i></button>
                 <button onclick="document.getElementById('${containerId}').remove()" class="ai-close-btn" style="font-size: 1.2rem; cursor: pointer;" title="Supprimer le graphique"><i class='bx bx-trash'></i></button>
             </div>
        </div>
        <div style="flex: 1; position: relative;">
            <canvas id="${canvasId}"></canvas>
        </div>
    `;

    document.getElementById('dynamic-charts-area').prepend(chartWrapper);

    const ctx = document.getElementById(canvasId).getContext('2d');
    
    const bgColors = [
         'rgba(59, 130, 246, 0.8)', 'rgba(239, 68, 68, 0.8)', 'rgba(16, 185, 129, 0.8)', 
         'rgba(245, 158, 11, 0.8)', 'rgba(139, 92, 246, 0.8)', 'rgba(236, 72, 153, 0.8)',
         'rgba(6, 182, 212, 0.8)', 'rgba(249, 115, 22, 0.8)'
    ];

    // Ensure we have enough colors by cycling
    let finalColors = labels.map((_, i) => bgColors[i % bgColors.length]);

    new Chart(ctx, {
        type: chartType, 
        data: {
            labels: labels,
            datasets: [{
                label: aggregationMethod === 'count' ? 'Quantité' : 'Valeur',
                data: chartData,
                backgroundColor: chartType === 'line' ? 'rgba(59, 130, 246, 0.2)' : finalColors,
                borderColor: chartType === 'line' ? 'rgba(59, 130, 246, 1)' : finalColors.map(c => c.replace('0.8', '1')),
                borderWidth: 1,
                fill: chartType === 'line'
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
               legend: { 
                   display: (chartType === 'pie' || chartType === 'doughnut'),
                   position: 'right', 
                   labels: { color: '#f8fafc', usePointStyle: true }
               }
            },
            scales: (chartType === 'pie' || chartType === 'doughnut') ? {} : {
               x: { ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.05)' } },
               y: { ticks: { color: '#94a3b8' }, grid: { color: 'rgba(255,255,255,0.05)' }, beginAtZero: true }
            }
        }
    });

    return "Le graphique a été créé avec succès et inséré dans le tableau de bord.";
}

window.downloadChart = function(canvasId, fileName) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;
    
    const tempCanvas = document.createElement('canvas');
    tempCanvas.width = canvas.width;
    tempCanvas.height = canvas.height;
    const tempCtx = tempCanvas.getContext('2d');
    
    tempCtx.fillStyle = '#0b0f19'; 
    tempCtx.fillRect(0, 0, tempCanvas.width, tempCanvas.height);
    
    tempCtx.drawImage(canvas, 0, 0);
    
    const link = document.createElement('a');
    link.download = fileName + '.png';
    link.href = tempCanvas.toDataURL('image/png');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}

window.findEmptyColumnRecords = function(dataSource, emptyColumnSubstring, displayColumnSubstring) {
    let sourceData = window.dashboardData;
    let sourceHeaders = window.dashboardHeaders;
    
    if (dataSource === 'pipe') {
        if (!window.pipeData || window.pipeData.length === 0) return "Fichier Pipe non chargé.";
        sourceData = window.pipeData;
        sourceHeaders = window.pipeHeaders;
    } else {
        if (!sourceData || sourceData.length === 0) return "Fichier Ressources non chargé.";
    }
    
    const emptyCol = sourceHeaders.find(h => h.toLowerCase().includes(emptyColumnSubstring.toLowerCase()));
    if (!emptyCol) return `La colonne contenant '${emptyColumnSubstring}' n'a pas été trouvée dans le fichier ${dataSource}.`;
    
    let dispCol = sourceHeaders[0];
    if (displayColumnSubstring) {
       dispCol = sourceHeaders.find(h => h.toLowerCase().includes(displayColumnSubstring.toLowerCase())) || sourceHeaders[0];
    }

    let missingList = [];
    sourceData.forEach(row => {
        let val = row[emptyCol];
        if (val === undefined || val === null || val.toString().trim() === '') {
            missingList.push(row[dispCol] ? row[dispCol].toString() : "Ligne sans nom");
        }
    });

    if (missingList.length === 0) {
        return `✅ Tous les enregistrements ont une valeur renseignée pour la colonne '${emptyCol}'.`;
    }

    if (missingList.length > 50) {
        return `⚠️ Il y a ${missingList.length} éléments sans '${emptyCol}'. Voici les 50 premiers :\n- ` + missingList.slice(0, 50).join('\n- ');
    }
    
    return `⚠️ Voici les ${missingList.length} élément(s) sans '${emptyCol}' :\n- ` + missingList.join('\n- ');
}

