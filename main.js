import Chart from 'chart.js/auto';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';

// State management
let appState = {
  data: [],
  charts: {},
  theme: 'dark',
  period: '7d'
};

// Initial Mock Data
const generateMockData = () => {
    const dates = Array.from({length: 30}, (_, i) => {
        const d = new Date();
        d.setDate(d.getDate() - (29 - i));
        return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
    });

    return dates.map((date, i) => ({
        id: `TRX-${1000 + i}`,
        date,
        customer: ['Alice Smith', 'Bob Jones', 'Charlie Brown', 'Diana Prince', 'Ethan Hunt'][i % 5],
        product: ['Laptop Pro', 'Wireless Buds', 'Smart Watch', '4K Monitor', 'Mechanical Keyboard'][i % 5],
        amount: Math.floor(Math.random() * 500) + 100,
        status: i % 4 === 0 ? 'Pending' : 'Completed',
        region: ['North', 'South', 'East', 'West', 'Central'][i % 5],
        category: ['Electronics', 'Accessories', 'Wearables', 'Computing', 'Peripherals'][i % 5]
    }));
};

// Initialize Dashboard
const init = () => {
  appState.data = generateMockData();
  setupEventListeners();
  renderDashboard();
};

const setupEventListeners = () => {
  // Theme Toggle
  document.getElementById('theme-toggle').addEventListener('click', toggleTheme);

  // File Upload
  document.getElementById('csv-upload').addEventListener('change', handleFileUpload);

  // Period Filters
  document.querySelectorAll('.filter-btn').forEach(btn => {
    btn.addEventListener('click', (e) => {
      document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
      e.target.classList.add('active');
      appState.period = e.target.dataset.period;
      updateCharts();
    });
  });

  // Search
  document.getElementById('transaction-search').addEventListener('input', (e) => {
    const term = e.target.value.toLowerCase();
    const filtered = appState.data.filter(t => 
      t.customer.toLowerCase().includes(term) || 
      t.product.toLowerCase().includes(term) ||
      t.id.toLowerCase().includes(term)
    );
    renderTable(filtered);
  });
};

const toggleTheme = () => {
  const body = document.body;
  const sunIcon = document.getElementById('sun-icon');
  const moonIcon = document.getElementById('moon-icon');
  
  if (body.classList.contains('light-mode')) {
    body.classList.remove('light-mode');
    sunIcon.classList.add('hidden');
    moonIcon.classList.remove('hidden');
    appState.theme = 'dark';
  } else {
    body.classList.add('light-mode');
    sunIcon.classList.remove('hidden');
    moonIcon.classList.add('hidden');
    appState.theme = 'light';
  }
  updateCharts(); // Redraw charts for theme colors
};

const handleFileUpload = (e) => {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  const extension = file.name.split('.').pop().toLowerCase();

  if (extension === 'csv') {
    Papa.parse(file, {
      header: true,
      dynamicTyping: true,
      complete: (results) => {
        appState.data = results.data;
        renderDashboard();
      }
    });
  } else if (['xlsx', 'xls'].includes(extension)) {
    reader.onload = (evt) => {
      const data = evt.target.result;
      const workbook = XLSX.read(data, { type: 'binary' });
      const sheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[sheetName];
      appState.data = XLSX.utils.sheet_to_json(sheet);
      renderDashboard();
    };
    reader.readAsBinaryString(file);
  }
};

const calculateKPIs = () => {
  const totalRevenue = appState.data.reduce((sum, item) => sum + (Number(item.amount) || 0), 0);
  const totalSales = appState.data.length;
  const avgOrder = totalSales > 0 ? totalRevenue / totalSales : 0;
  
  document.getElementById('total-revenue').textContent = `$${totalRevenue.toLocaleString(undefined, {minimumFractionDigits: 2})}`;
  document.getElementById('total-sales').textContent = totalSales.toLocaleString();
  document.getElementById('avg-order-value').textContent = `$${avgOrder.toLocaleString(undefined, {minimumFractionDigits: 2})}`;
  document.getElementById('conversion-rate').textContent = '3.2%'; // Example static KPI
};

const renderDashboard = () => {
  calculateKPIs();
  initCharts();
  renderTable(appState.data);
};

const initCharts = () => {
  // Destroy existing charts if they exist
  Object.values(appState.charts).forEach(chart => chart.destroy());

  const chartColor = appState.theme === 'dark' ? '#f8fafc' : '#1e293b';
  const gridColor = appState.theme === 'dark' ? 'rgba(255, 255, 255, 0.05)' : 'rgba(0, 0, 0, 0.05)';

  // Revenue Trend Chart
  const ctxRevenue = document.getElementById('revenue-chart').getContext('2d');
  appState.charts.revenue = new Chart(ctxRevenue, {
    type: 'line',
    data: {
      labels: appState.data.map(d => d.date).slice(-10),
      datasets: [{
        label: 'Revenue',
        data: appState.data.map(d => d.amount).slice(-10),
        borderColor: '#6366f1',
        backgroundColor: 'rgba(99, 102, 241, 0.1)',
        fill: true,
        tension: 0.4,
        borderWidth: 3,
        pointRadius: 4,
        pointBackgroundColor: '#6366f1'
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        y: { 
            grid: { color: gridColor },
            ticks: { color: chartColor }
        },
        x: { 
            grid: { display: false },
            ticks: { color: chartColor }
        }
      }
    }
  });

  // Top Products Chart
  const productData = {};
  appState.data.forEach(d => {
    productData[d.product] = (productData[d.product] || 0) + (Number(d.amount) || 0);
  });
  const topProducts = Object.entries(productData).sort((a,b) => b[1] - a[1]).slice(0, 5);

  const ctxProducts = document.getElementById('products-chart').getContext('2d');
  appState.charts.products = new Chart(ctxProducts, {
    type: 'bar',
    data: {
      labels: topProducts.map(p => p[0]),
      datasets: [{
        label: 'Sales ($)',
        data: topProducts.map(p => p[1]),
        backgroundColor: ['#6366f1', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'],
        borderRadius: 8
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { grid: { color: gridColor }, ticks: { color: chartColor } },
        y: { grid: { display: false }, ticks: { color: chartColor } }
      }
    }
  });

  // Region Chart
  const regionData = {};
  appState.data.forEach(d => {
    regionData[d.region] = (regionData[d.region] || 0) + 1;
  });

  const ctxRegion = document.getElementById('region-chart').getContext('2d');
  appState.charts.region = new Chart(ctxRegion, {
    type: 'doughnut',
    data: {
      labels: Object.keys(regionData),
      datasets: [{
        data: Object.values(regionData),
        backgroundColor: ['#6366f1', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6'],
        borderWidth: 0,
        hoverOffset: 20
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: 'right',
          labels: { color: chartColor, font: { family: 'Outfit' } }
        }
      },
      cutout: '70%'
    }
  });
};

const updateCharts = () => {
    initCharts();
}

const renderTable = (items) => {
  const tbody = document.getElementById('transactions-body');
  tbody.innerHTML = items.map(item => `
    <tr>
      <td style="font-weight: 500;">${item.id}</td>
      <td>${item.date}</td>
      <td>
        <div style="display: flex; align-items: center; gap: 0.5rem;">
          <div style="width: 24px; height: 24px; border-radius: 50%; background: var(--primary); display: flex; align-items: center; justify-content: center; font-size: 0.7rem; color: white;">${item.customer[0]}</div>
          ${item.customer}
        </div>
      </td>
      <td>${item.product}</td>
      <td style="font-weight: 700;">$${(Number(item.amount) || 0).toFixed(2)}</td>
      <td><span class="status-pill status-${item.status.toLowerCase()}">${item.status}</span></td>
    </tr>
  `).join('');
};

// Start the app
init();
