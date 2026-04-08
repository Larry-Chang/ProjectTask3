/* --- 請填入你的資訊 --- */
const CLIENT_ID = '355179473559-m83vpsjsucrv25n31quqrgddt91m13m9.apps.googleusercontent.com';
const SPREADSHEET_ID = '1As1O2vuCqSAsgQ4EEHg0l-wr9Bc-AcbmfQCt0Uewin4';
/* ------------------------- */

const SCOPES = 'https://www.googleapis.com/auth/spreadsheets';
let tokenClient;
let gapiInited = false;
let gisInited = false;

// 1. 初始化 GAPI (不帶 API Key)
function gapiLoaded() {
    gapi.load('client', async () => {
        // 這裡只初始化探索文件，不填 apiKey
        await gapi.client.init({
            discoveryDocs: ['https://sheets.googleapis.com/$discovery/rest?version=v4'],
        });
        gapiInited = true;
        maybeEnableButtons();
    });
}

// 2. 初始化 GIS (身份驗證)
function gisLoaded() {
    tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: CLIENT_ID,
        scope: SCOPES,
        callback: '', // 在 handleAuthClick 中動態定義
    });
    gisInited = true;
    maybeEnableButtons();
}

function maybeEnableButtons() {
    if (gapiInited && gisInited) {
        document.getElementById('authorize_button').classList.remove('hidden');
    }
}

// 3. 處理登入：登入後才去抓資料
function handleAuthClick() {
    tokenClient.callback = async (resp) => {
        if (resp.error !== undefined) throw (resp);
        
        // 成功取得 Token，切換 UI
        document.getElementById('authorize_button').classList.add('hidden');
        document.getElementById('signout_button').classList.remove('hidden');
        document.getElementById('main_content').classList.remove('hidden');
        
        // 只有在登入成功後，才能進行以下動作
        await initializeAppData();
    };

    if (gapi.client.getToken() === null) {
        tokenClient.requestAccessToken({ prompt: 'consent' });
    } else {
        tokenClient.requestAccessToken({ prompt: '' });
    }
}

// 4. 初始化資料 (這部分與之前相同，但現在它確保有 Token 才執行)
async function initializeAppData() {
    try {
// 設定今日日期
        const now = new Date();
        document.getElementById('date').valueAsDate = now;
        
        // 設定查詢月份預設為「本月」 (格式: YYYY-MM)
        const currentMonthStr = now.toISOString().substring(0, 7);
        document.getElementById('view_month').value = currentMonthStr;

        await loadOptionsFromSheet(); 
        await fetchAndAnalyzeData();
    } catch (err) {
        console.error("讀取資料失敗，請檢查權限或試算表 ID", err);
    }
}

// --- 以下功能維持不變 ---

async function loadOptionsFromSheet() {
    const response = await gapi.client.sheets.spreadsheets.values.get({
        spreadsheetId: SPREADSHEET_ID,
        range: '欄位表!A2:C20',
    });
    const values = response.result.values || [];
    const types = ["支出", "收入"];
    const categories = values.map(row => row[1]).filter(Boolean);
    const payments = values.map(row => row[2]).filter(Boolean);

    fillSelect('type', types);
    fillSelect('category', categories);
    fillSelect('payment', payments);
}

function fillSelect(id, arr) {
    const select = document.getElementById(id);
    select.innerHTML = '';
    arr.forEach(item => {
        const opt = document.createElement('option');
        opt.value = item;
        opt.innerText = item;
        select.appendChild(opt);
    });
}

document.getElementById('recordForm').onsubmit = async (e) => {
    e.preventDefault();
    const btn = e.target.querySelector('button');
    btn.disabled = true;

    const newRecord = [
        Date.now(),
        document.getElementById('date').value,
        document.getElementById('type').value,
        document.getElementById('category').value,
        document.getElementById('amount').value,
        document.getElementById('description').value,
        document.getElementById('payment').value
    ];

    await gapi.client.sheets.spreadsheets.values.append({
        spreadsheetId: SPREADSHEET_ID,
        range: '記帳紀錄!A:G',
        valueInputOption: 'RAW',
        resource: { values: [newRecord] },
    });
    
    alert('儲存成功！');
    e.target.reset();
    document.getElementById('date').valueAsDate = new Date();
    await fetchAndAnalyzeData();
    btn.disabled = false;
};

let chartInstance = null;
// 核心分析與顯示函數
async function fetchAndAnalyzeData() {
    const response = await gapi.client.sheets.spreadsheets.values.get({
        spreadsheetId: SPREADSHEET_ID,
        range: '記帳紀錄!A2:G',
    });
    
    const rows = response.result.values || [];
    const selectedMonth = document.getElementById('view_month').value; // 取得使用者選的 "YYYY-MM"

    let income = 0, expense = 0;
    const catMap = {};
    const detailsBody = document.getElementById('details_body');
    detailsBody.innerHTML = ''; // 清空表格

    // 過濾出選定月份的資料，並按照日期降序排序 (最新在上面)
    const filteredRows = rows.filter(row => {
        const rowDateStr = row[1]; // 假設是 YYYY-MM-DD
        return rowDateStr.startsWith(selectedMonth);
    }).sort((a, b) => new Date(b[1]) - new Date(a[1]));

    // 處理每一筆符合條件的資料
    filteredRows.forEach(row => {
        const amt = parseFloat(row[4]);
        const type = row[2]; // 收入或支出
        const category = row[3];
        const desc = row[5];
        const pay = row[6];
        const date = row[1];

        // 計算總額與圖表數據
        if (type === '收入') {
            income += amt;
        } else {
            expense += amt;
            catMap[category] = (catMap[category] || 0) + amt;
        }

        // 動態新增表格行
        const tr = document.createElement('tr');
        tr.className = "hover:bg-slate-50 transition";
        tr.innerHTML = `
            <td class="px-4 py-3 border-b font-mono">${date}</td>
            <td class="px-4 py-3 border-b"><span class="px-2 py-1 rounded text-xs ${type === '收入' ? 'bg-green-100 text-green-700' : 'bg-red-100 text-red-700'}">${category}</span></td>
            <td class="px-4 py-3 border-b text-slate-500">${desc}</td>
            <td class="px-4 py-3 border-b font-bold ${type === '收入' ? 'text-green-600' : 'text-red-600'}">$${amt.toLocaleString()}</td>
            <td class="px-4 py-3 border-b text-xs text-slate-400">${pay}</td>
        `;
        detailsBody.appendChild(tr);
    });

    // 如果沒資料，顯示提示
    if (filteredRows.length === 0) {
        detailsBody.innerHTML = '<tr><td colspan="5" class="px-4 py-8 text-center text-slate-400">本月尚無帳務資料</td></tr>';
    }

    // 更新介面上的統計數字
    document.getElementById('total_income').innerText = `$${income.toLocaleString()}`;
    document.getElementById('total_expense').innerText = `$${expense.toLocaleString()}`;
    document.getElementById('total_balance').innerText = `$${(income - expense).toLocaleString()}`;

    // 更新圖表 (這部分與之前相同)
    const ctx = document.getElementById('categoryChart').getContext('2d');
    if (chartInstance) chartInstance.destroy();
    chartInstance = new Chart(ctx, {
        type: 'doughnut',
        data: {
            labels: Object.keys(catMap),
            datasets: [{
                data: Object.values(catMap),
                backgroundColor: ['#6366f1', '#f43f5e', '#eab308', '#22c55e', '#a855f7', '#f97316']
            }]
        },
        options: { 
            responsive: true,
            maintainAspectRatio: false,
            plugins: { legend: { position: 'bottom' } } 
        }
    });
}

function handleSignoutClick() {
    const token = gapi.client.getToken();
    if (token !== null) {
        google.accounts.oauth2.revoke(token.access_token);
        gapi.client.setToken('');
        location.reload();
    }
}