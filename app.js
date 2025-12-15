// ================= STORAGE =================
function getData() {
  return JSON.parse(localStorage.getItem('inventory') || '[]');
}
function setData(data) {
  localStorage.setItem('inventory', JSON.stringify(data));
  renderList();
}

function getMasterItems() {
  return JSON.parse(localStorage.getItem('masterItems') || '[]');
}
function setMasterItems(data) {
  localStorage.setItem('masterItems', JSON.stringify(data));
}

// ================= QR SCANNER =================
let qrScanner = null;
let scanning = false;

function startScanner() {
  if (scanning) return;

  qrScanner = new Html5Qrcode("reader");
  scanning = true;

  qrScanner.start(
    { facingMode: "environment" },
    { fps: 10, qrbox: 250 },
    text => {
      handleScan(text);
      vibrate();
      playBeep();
      stopScanner();
    }
  ).catch(err => {
    console.log(err);
    scanning = false;
  });
}

function stopScanner() {
  if (!qrScanner) return;
  qrScanner.stop().then(() => {
    qrScanner.clear();
    scanning = false;
  }).catch(() => scanning = false);
}

function handleScan(text) {
  const parts = text.split('|');
  const code = normalize(parts[0]);

  const master = getMasterItems().find(x =>
    normalize(x.code) === code
  );

  itemCode.value = parts[0];
  itemName.value = parts[1] || (master?.name || '');
  itemGroup.value = parts[2] || (master?.group || '');
}

// ================= UX =================
function vibrate() {
  if (navigator.vibrate) navigator.vibrate(150);
}
function playBeep() {
  const sound = document.getElementById('beep');
  sound.currentTime = 0;
  sound.play();
}

// ================= SAVE =================
function saveItem() {
  if (!itemCode.value || !itemQty.value) {
    alert('اطلاعات کامل نیست');
    return;
  }

  const data = getData();
  const code = normalize(itemCode.value);

  const existing = data.find(x => normalize(x.code) === code);

  if (existing) {
    existing.qty += Number(itemQty.value);
  } else {
    data.push({
      code: itemCode.value,
      name: itemName.value,
      group: itemGroup.value,
      qty: Number(itemQty.value)
    });
  }

  setData(data);

  itemCode.value = '';
  itemName.value = '';
  itemGroup.value = '';
  itemQty.value = '';

  alert('ذخیره شد، آماده اسکن بعدی');
}

// ================= LIST + EDIT =================
function renderList() {
  const list = document.getElementById('list');
  const data = getData();
  list.innerHTML = '';

  data.forEach((item, index) => {
    list.innerHTML += `
      <div style="border-bottom:1px solid #eee;padding:6px 0">
        <div><b>${item.name}</b> (${item.code})</div>
        <input type="number" value="${item.qty}"
          onchange="updateQty(${index}, this.value)"
          style="width:80px;margin-top:4px">
        <button onclick="removeItem(${index})" style="background:#c62828">🗑️</button>
      </div>
    `;
  });
}

function updateQty(index, value) {
  const data = getData();
  data[index].qty = Number(value);
  setData(data);
}

function removeItem(index) {
  if (!confirm('حذف شود؟')) return;
  const data = getData();
  data.splice(index, 1);
  setData(data);
}

// ================= SEARCH (FIXED FOR TABLET) =================
function normalize(v) {
  return String(v || '').trim().toLowerCase();
}

function searchButtonClick() {
  const q = normalize(document.getElementById('searchInput').value);
  if (!q) {
    alert('کد یا نام کالا را وارد کنید');
    return;
  }

  const items = getMasterItems();

  if (!items.length) {
    alert('فایل کالاها هنوز آپلود نشده');
    return;
  }

  const item = items.find(x =>
    normalize(x.code) === q || normalize(x.name).includes(q)
  );

  if (item) {
    itemCode.value = item.code;
    itemName.value = item.name;
    itemGroup.value = item.group;
  } else {
    alert('کالا پیدا نشد');
  }
}

// ================= LOAD EXCEL (ROBUST) =================
function loadItemsExcel(e) {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();

  reader.onload = evt => {
    const wb = XLSX.read(evt.target.result, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(ws);

    const items = json.map(r => ({
      code: normalize(r.ItemCode),
      name: String(r.ItemName || '').trim(),
      group: String(r.ItemGroup || '').trim()
    })).filter(x => x.code);

    setMasterItems(items);
    alert(`لیست ${items.length} کالا با موفقیت ذخیره شد`);
  };

  reader.readAsArrayBuffer(file);
}

// ================= EXPORT =================
function exportExcel() {
  const data = getData();
  if (!data.length) {
    alert('داده‌ای برای خروجی وجود ندارد');
    return;
  }

  const now = new Date();
  const date = now.toLocaleDateString('fa-IR');
  const time = now.toLocaleTimeString('fa-IR');

  const exportData = data.map(item => ({
    ItemCode: item.code,
    ItemName: item.name,
    ItemGroup: item.group,
    Quantity: item.qty,
    Date: date,
    Time: time
  }));

  const ws = XLSX.utils.json_to_sheet(exportData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Inventory');

  XLSX.writeFile(
    wb,
    `inventory_${date.replaceAll('/','-')}_${time.replaceAll(':','-')}.xlsx`
  );
}

// ================= CLEAR =================
function clearData() {
  if (confirm('پاک شود؟')) {
    localStorage.clear();
    renderList();
  }
}

// ================= INIT =================
document.addEventListener('DOMContentLoaded', () => {
  renderList();
});
