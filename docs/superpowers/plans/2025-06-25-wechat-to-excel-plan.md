# 微信工作汇报 → Excel 自动填写 — 实现计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 构建单个 HTML 页面，手机端粘贴微信外拓汇报消息 → 自动解析关键字段 → 确认后存入 localStorage → 下班导出为与模板格式完全对齐的 Excel 文件。

**Architecture:** 单文件 HTML + vanilla JS + SheetJS CDN。解析引擎用正则提取 9 个字段；路由逻辑根据消息类型分配 Sheet；Excel 导出以空模板为基底填入数据，支持网点行动态扩容和合计行自动重算。部署到 GitHub Pages。

**Tech Stack:** HTML5, CSS3, vanilla JavaScript (ES6+), SheetJS (xlsx) via CDN, localStorage

## Global Constraints

- 单文件 `index.html`，零构建工具、零外部依赖（除 SheetJS CDN）
- 手机浏览器优先（Safari iOS / Chrome Android），响应式布局
- 所有数据存储在浏览器 localStorage，不上传任何服务器
- Excel 导出格式与模板 `铺面走访情况通报工作日.xls` 完全对齐
- 网点名称列表：横山, 大众, 湖镇, 塔石, 小南海, 詹家, 兴龙南路, 太平路, 模环

---

## File Structure

```
project-3/
├── index.html              ← 唯一产出文件（所有 HTML/CSS/JS 内嵌）
├── References/
│   ├── 铺面走访情况通报工作日.xls   ← 空模板（导出时以此为基底）
│   └── 铺面走访情况通报0520.xls    ← 已填写样例（参考格式）
├── docs/superpowers/
│   ├── specs/2025-06-25-wechat-to-excel-design.md
│   └── plans/2025-06-25-wechat-to-excel-plan.md    ← 本文件
└── CLAUDE.md
```

---

### Task 1: HTML 骨架 + 粘贴输入区

**Files:**
- Create: `project-3/index.html`

**Interfaces:**
- Produces: `<textarea id="inputBox">` 供 Task 3 解析引擎读取
- Produces: `<button id="parseBtn">` 供 Task 3 绑定事件

- [ ] **Step 1: 创建 HTML 骨架**

写入 `project-3/index.html`：

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0, user-scalable=no">
  <title>外拓宣传汇总</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: #f5f5f5;
      color: #333;
      padding: 16px;
      max-width: 600px;
      margin: 0 auto;
    }
    h1 { font-size: 20px; text-align: center; margin-bottom: 16px; color: #1a3a4a; }
    label { font-size: 14px; font-weight: 600; display: block; margin-bottom: 6px; }
    textarea {
      width: 100%; height: 160px; font-size: 15px; padding: 12px;
      border: 2px solid #ddd; border-radius: 10px; resize: vertical;
      font-family: inherit;
    }
    textarea:focus { border-color: #028090; outline: none; }
    button {
      width: 100%; padding: 14px; font-size: 16px; font-weight: 600;
      border: none; border-radius: 10px; cursor: pointer; margin-top: 12px;
      color: white; background: #028090;
    }
    button:active { opacity: 0.8; }
    button.secondary { background: #5a6b7a; }
    button.danger { background: #e05050; }
    .preview-box {
      margin-top: 16px; padding: 14px; background: white;
      border-radius: 10px; border: 1px solid #e0e0e0; font-size: 14px;
      line-height: 1.8;
    }
    .record-list { margin-top: 16px; }
    .record-item {
      background: white; padding: 12px; border-radius: 10px;
      margin-bottom: 8px; border-left: 4px solid #028090;
      font-size: 13px; line-height: 1.6;
      display: flex; justify-content: space-between; align-items: center;
    }
    .record-item .delete-btn {
      background: none; border: none; color: #e05050; font-size: 20px;
      cursor: pointer; padding: 4px 8px; width: auto; margin: 0;
    }
    .summary-bar {
      margin-top: 16px; padding: 12px; background: #1a3a4a;
      color: white; border-radius: 10px; font-size: 14px;
      text-align: center;
    }
    .error { color: #e05050; font-size: 13px; margin-top: 6px; display: none; }
    .error.show { display: block; }
    select {
      width: 100%; padding: 10px; font-size: 15px; border: 2px solid #ddd;
      border-radius: 10px; margin-top: 6px; background: white;
    }
  </style>
</head>
<body>
  <h1>外拓宣传汇总</h1>

  <label for="inputBox">粘贴微信消息</label>
  <textarea id="inputBox" placeholder="在此粘贴微信工作汇报..."></textarea>
  <button id="parseBtn">识别并预览</button>

  <div id="preview" class="preview-box" style="display:none;"></div>
  <div id="error" class="error"></div>

  <div id="recordSection" style="display:none;">
    <h3 style="margin-top:20px;margin-bottom:10px;">今日记录</h3>
    <div id="recordList" class="record-list"></div>
    <div id="summary" class="summary-bar"></div>
    <button id="exportBtn" style="margin-top:12px;">导出 Excel</button>
    <button id="clearBtn" class="secondary" style="margin-top:8px;">清空今日记录</button>
  </div>

  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <script>
    // Task 2-6 在此填充
  </script>
</body>
</html>
```

- [ ] **Step 2: 验证页面可打开**

```bash
open project-3/index.html
```

预期：浏览器显示标题"外拓宣传汇总"，包含一个文本框和"识别并预览"按钮。

- [ ] **Step 3: Commit**

```bash
git add project-3/index.html
git commit -m "feat: add HTML skeleton with input area"
```

---

### Task 2: 解析引擎 — 正则提取 9 字段

**Files:**
- Modify: `project-3/index.html` — 在 `<script>` 标签内插入解析函数

**Interfaces:**
- Consumes: `<textarea id="inputBox">` 的值（纯文本字符串）
- Produces: `parseMessage(text)` → 返回 `{ outlet, sheet, method, time, location, flyers, households, amount, raw }` 或 `null`
- Produces: `matchOutlet(text)` → 返回网点名字符串或 `null`

- [ ] **Step 1: 写入解析函数**

在 `<script>` 标签内、文件末尾之前插入：

```javascript
const OUTLETS = ['兴龙南路','小南海','太平路','横山','大众','湖镇','塔石','詹家','模环'];

function matchOutlet(text) {
  for (const o of OUTLETS) {
    if (text.includes(o)) return o;
  }
  return null;
}

function parseMessage(text) {
  const result = {};

  // 网点
  result.outlet = matchOutlet(text);

  // 方式 + sheet 路由
  if (/精走|精访/.test(text)) {
    result.method = '精访';
    result.sheet = '龙游-精走';
  } else if (/普访|走访/.test(text)) {
    result.method = '走访';
    result.sheet = '龙游（普+定）';
  } else {
    result.method = null;
    result.sheet = null;
  }

  // 时间: HH:MM-HH:MM 或 HH:MM~HH:MM
  const timeMatch = text.match(/(\d{1,2}:\d{2})\s*[-~]\s*(\d{1,2}:\d{2})/);
  result.time = timeMatch ? `${timeMatch[1]}-${timeMatch[2]}` : '';

  // 地点
  const locMatch = text.match(/地点[：:]\s*(.+)/);
  result.location = locMatch ? locMatch[1].trim() : '';

  // 单页发放
  const flyerMatch = text.match(/发放[：:]\s*(\d+)/);
  result.flyers = flyerMatch ? parseInt(flyerMatch[1]) : 0;

  // 成效 — 余额
  const yueMatch = text.match(/余额\s*(\d+)\s*户[,，]\s*资金\s*(\d+)\s*万/);
  const yueHH = yueMatch ? parseInt(yueMatch[1]) : 0;
  const yueAmount = yueMatch ? parseInt(yueMatch[2]) : 0;

  // 成效 — 理财
  const licaiMatch = text.match(/理财\s*(\d+)\s*户[,，]\s*资金\s*(\d+)\s*万/);
  const licaiHH = licaiMatch ? parseInt(licaiMatch[1]) : 0;
  const licaiAmount = licaiMatch ? parseInt(licaiMatch[2]) : 0;

  // 成效 — 保险
  const baoxianMatch = text.match(/保险\s*(\d+)\s*户[,，]\s*资金\s*(\d+)\s*万/);
  const baoxianHH = baoxianMatch ? parseInt(baoxianMatch[1]) : 0;
  const baoxianAmount = baoxianMatch ? parseInt(baoxianMatch[2]) : 0;

  result.households = yueHH + licaiHH + baoxianHH;
  result.amount = yueAmount + licaiAmount + baoxianAmount;

  result.raw = text;
  result.timestamp = Date.now();

  // 验证：至少要有网点才能算有效解析
  if (!result.outlet) return null;

  return result;
}
```

- [ ] **Step 2: 验证解析函数**

在 Safari DevTools console 或页面加载后执行：

```javascript
const testMsg = `[太阳]5月2日龙游大众网点铺面普访宣传[太阳] 
普访时间：8:02-9:03
普访地点：桥下菜市场
普访人员 : 苏元新 廖利
普访户数：36户
单页发放：32张
普访成效:
余额 1户，资金 4万；
理财0户，资金0万；
保险0户，资金0万；`;

const r = parseMessage(testMsg);
console.log(r);
// 预期: { outlet:"大众", sheet:"龙游（普+定）", method:"走访",
//          time:"8:02-9:03", location:"桥下菜市场", flyers:32,
//          households:1, amount:4 }
```

预期输出：`outlet` = "大众", `households` = 1, `amount` = 4, `flyers` = 32, `sheet` = "龙游（普+定）"。

- [ ] **Step 3: Commit**

```bash
git add project-3/index.html
git commit -m "feat: add WeChat message parsing engine"
```

---

### Task 3: 预览确认区 + 手动修正

**Files:**
- Modify: `project-3/index.html` — 在 `<script>` 内添加 UI 交互逻辑

**Interfaces:**
- Consumes: `parseMessage()` from Task 2
- Produces: 预览区显示解析结果；确认按钮将结果存入 `currentRecord` 变量
- Produces: 若网点或 sheet 匹配失败，显示下拉选择器让用户手动指定

- [ ] **Step 1: 写入 UI 交互逻辑**

在 `<script>` 标签内 Task 2 代码之后插入：

```javascript
let currentRecord = null;
let allRecords = [];

// 加载今日已有记录
const today = new Date().toISOString().slice(0, 10);
const saved = localStorage.getItem('records_' + today);
if (saved) {
  allRecords = JSON.parse(saved);
  renderRecordList();
}

document.getElementById('parseBtn').addEventListener('click', () => {
  const text = document.getElementById('inputBox').value.trim();
  const errorEl = document.getElementById('error');
  const previewEl = document.getElementById('preview');

  errorEl.classList.remove('show');
  previewEl.style.display = 'none';

  if (!text) {
    errorEl.textContent = '请先粘贴微信消息';
    errorEl.classList.add('show');
    return;
  }

  const r = parseMessage(text);
  if (!r) {
    errorEl.textContent = '未能识别网点，请检查消息内容';
    errorEl.classList.add('show');
    return;
  }

  // 手动修正 — 网点
  let outletHTML = r.outlet;
  if (!OUTLETS.includes(r.outlet)) {
    const options = OUTLETS.map(o => `<option value="${o}" ${o===r.outlet?'selected':''}>${o}</option>`).join('');
    outletHTML = `<select id="manualOutlet">${options}</select>`;
  }

  // 手动修正 — sheet
  let sheetHTML = r.sheet || '无法识别';
  if (!r.sheet) {
    sheetHTML = `<select id="manualSheet">
      <option value="龙游（普+定）">龙游（普+定）</option>
      <option value="龙游-精走">龙游-精走</option>
    </select>`;
  }

  currentRecord = r;

  previewEl.innerHTML = `
    <strong>网点：</strong>${outletHTML}<br>
    <strong>Sheet：</strong>${sheetHTML}<br>
    <strong>外拓时间：</strong>${r.time || '未识别'}<br>
    <strong>外拓地点：</strong>${r.location || '未识别'}<br>
    <strong>方式：</strong>${r.method || '未识别'}<br>
    <strong>单页发放：</strong>${r.flyers} 张<br>
    <strong>意向客户数：</strong>${r.households} 户<br>
    <strong>意向金额：</strong>${r.amount} 万<br>
    <button id="confirmBtn" style="margin-top:10px;">确认添加</button>
    <button id="cancelBtn" class="secondary" style="margin-top:8px;">取消</button>
  `;
  previewEl.style.display = 'block';

  document.getElementById('confirmBtn').addEventListener('click', confirmRecord);
  document.getElementById('cancelBtn').addEventListener('click', () => {
    previewEl.style.display = 'none';
    currentRecord = null;
  });
});

function confirmRecord() {
  if (!currentRecord) return;

  // 读取手动修正值
  const manualOutlet = document.getElementById('manualOutlet');
  const manualSheet = document.getElementById('manualSheet');

  if (manualOutlet) currentRecord.outlet = manualOutlet.value;
  if (manualSheet) currentRecord.sheet = manualSheet.value;

  // 重新根据 sheet 确定 method 列写入值
  if (currentRecord.sheet === '龙游-精走') {
    currentRecord.method = '精访';
  } else {
    currentRecord.method = currentRecord.method || '走访';
  }

  allRecords.push(currentRecord);
  saveRecords();
  renderRecordList();

  document.getElementById('preview').style.display = 'none';
  document.getElementById('inputBox').value = '';
  currentRecord = null;
}
```

- [ ] **Step 2: 验证预览确认流程**

在浏览器中粘贴测试消息 → 点击"识别并预览" → 确认预览数据正确 → 点击"确认添加" → 记录出现在下方列表中。

- [ ] **Step 3: Commit**

```bash
git add project-3/index.html
git commit -m "feat: add preview confirmation UI with manual correction"
```

---

### Task 4: 记录列表 + localStorage 持久化

**Files:**
- Modify: `project-3/index.html` — 在 `<script>` 内添加存储和列表渲染

**Interfaces:**
- Consumes: `allRecords` 数组 from Task 3
- Produces: `saveRecords()`, `renderRecordList()`, `deleteRecord(index)`, `clearAll()`
- Produces: 摘要栏显示当日总场次/总单页/总户数/总金额

- [ ] **Step 1: 写入存储和列表函数**

在 Task 3 代码之后插入：

```javascript
function saveRecords() {
  localStorage.setItem('records_' + today, JSON.stringify(allRecords));
}

function deleteRecord(index) {
  allRecords.splice(index, 1);
  saveRecords();
  renderRecordList();
}

function renderRecordList() {
  const listEl = document.getElementById('recordList');
  const summaryEl = document.getElementById('summary');
  const sectionEl = document.getElementById('recordSection');

  if (allRecords.length === 0) {
    sectionEl.style.display = 'none';
    return;
  }

  sectionEl.style.display = 'block';

  listEl.innerHTML = allRecords.map((r, i) => `
    <div class="record-item">
      <div>
        <strong>${r.outlet}</strong> | ${r.method} | ${r.sheet}<br>
        ${r.time} | ${r.location}<br>
        单页 ${r.flyers} 张 | ${r.households} 户 | ${r.amount} 万
      </div>
      <button class="delete-btn" onclick="deleteRecord(${i})">&times;</button>
    </div>
  `).join('');

  const totalFlyers = allRecords.reduce((s, r) => s + r.flyers, 0);
  const totalHH = allRecords.reduce((s, r) => s + r.households, 0);
  const totalAmount = allRecords.reduce((s, r) => s + r.amount, 0);

  summaryEl.innerHTML = `
    共 <strong>${allRecords.length}</strong> 场 |
    单页 <strong>${totalFlyers}</strong> 张 |
    意向客户 <strong>${totalHH}</strong> 户 |
    意向金额 <strong>${totalAmount}</strong> 万
  `;
}

document.getElementById('clearBtn').addEventListener('click', () => {
  if (confirm('确认清空今日全部记录？此操作不可恢复。')) {
    allRecords = [];
    saveRecords();
    renderRecordList();
  }
});
```

- [ ] **Step 2: 验证持久化**

添加几条测试记录 → 刷新浏览器 → 记录仍存在。

- [ ] **Step 3: Commit**

```bash
git add project-3/index.html
git commit -m "feat: add record list with localStorage persistence"
```

---

### Task 5: Excel 导出 — 模板填充 + 动态扩容 + 合计行

**Files:**
- Modify: `project-3/index.html` — 在 `<script>` 内添加导出逻辑
- Reference: `project-3/References/铺面走访情况通报工作日.xls`（读取结构作为基底）

**Interfaces:**
- Consumes: `allRecords` from Task 4
- Consumes: SheetJS (`XLSX`) from CDN
- Produces: `exportToExcel()` → 触发 .xlsx 文件下载

- [ ] **Step 1: 写入导出函数**

在 Task 4 代码之后插入：

```javascript
// 网点 → 在模板中的起始行号（0-indexed）
// 龙游（普+定）sheet 网点位置：
const PU_DING_OUTLET_ROWS = {
  '横山': 3, '大众': 6, '湖镇': 9, '塔石': 12,
  '小南海': 15, '詹家': 18, '兴龙南路': 21, '太平路': 24, '模环': 27
};
const PU_DING_HEJI_ROW = 30;
const PU_DING_ROWS_PER_OUTLET = 3;

// 龙游-精走 sheet 网点位置：
const JINGZOU_OUTLET_ROWS = {
  '横山': 3, '大众': 4, '湖镇': 5, '塔石': 6,
  '小南海': 7, '詹家': 8, '兴龙南路': 9, '太平路': 10, '模环': 11
};
const JINGZOU_HEJI_ROW = 12;

document.getElementById('exportBtn').addEventListener('click', exportToExcel);

async function exportToExcel() {
  if (allRecords.length === 0) {
    alert('今日没有记录，请先添加');
    return;
  }

  // 加载空模板
  const resp = await fetch('铺面走访情况通报工作日.xls');
  const buffer = await resp.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array' });

  // 按 sheet 分组记录
  const sheetGroups = {};
  for (const r of allRecords) {
    const key = r.sheet;
    if (!sheetGroups[key]) sheetGroups[key] = [];
    sheetGroups[key].push(r);
  }

  for (const [sheetName, records] of Object.entries(sheetGroups)) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;

    const isJingZou = sheetName.includes('精走');
    const outletRows = isJingZou ? JINGZOU_OUTLET_ROWS : PU_DING_OUTLET_ROWS;
    const hejiRow = isJingZou ? JINGZOU_HEJI_ROW : PU_DING_HEJI_ROW;

    // 按网点分组
    const outletGroups = {};
    for (const r of records) {
      if (!outletGroups[r.outlet]) outletGroups[r.outlet] = [];
      outletGroups[r.outlet].push(r);
    }

    // 跟踪每个网点用了多少行（用于动态扩容）
    const extraRowsByOutlet = {};

    for (const [outlet, outletRecords] of Object.entries(outletGroups)) {
      const baseRow = outletRows[outlet];
      if (baseRow === undefined) continue;

      // 对每条记录，填入槽位
      for (let idx = 0; idx < outletRecords.length; idx++) {
        const rec = outletRecords[idx];
        let targetRow;

        if (idx < PU_DING_ROWS_PER_OUTLET) {
          // 使用预分配槽位
          targetRow = baseRow + idx;
          setCell(ws, targetRow, 0, outlet);  // A: 网点
          setCell(ws, targetRow, 4, rec.method || '走访'); // E: 方式
        } else {
          // 动态扩容：插入新行
          const insertAfter = baseRow + PU_DING_ROWS_PER_OUTLET - 1
                              + (extraRowsByOutlet[outlet] || 0);
          targetRow = insertAfter + 1;

          // 在 sheet 中插入一行
          insertSheetRow(ws, targetRow);

          // 继承上一行的方式列默认值
          setCell(ws, targetRow, 0, outlet);
          setCell(ws, targetRow, 4, rec.method || '走访');

          if (!extraRowsByOutlet[outlet]) extraRowsByOutlet[outlet] = 0;
          extraRowsByOutlet[outlet]++;

          // 合计行号下移
          // (hejiRow 是引用，但因为我们已经跟踪了 extra rows，
          //  合计行的实际位置 = original hejiRow + total extra rows)
        }

        // 填写数据列
        setCell(ws, targetRow, 1, 1);                    // B: 宣传场次
        setCell(ws, targetRow, 2, rec.time || '');        // C: 外拓时间
        setCell(ws, targetRow, 3, rec.location || '');    // D: 外拓地点
        setCell(ws, targetRow, 5, rec.flyers || 0);       // F: 单页发放
        setCell(ws, targetRow, 6, rec.households || 0);   // G: 意向客户数
        setCell(ws, targetRow, 7, rec.amount || 0);       // H: 意向金额
      }
    }

    // 重算合计行 — 找到实际的合计行（原始位置 + 总插入行数）
    const totalExtra = Object.values(extraRowsByOutlet).reduce((a, b) => a + b, 0);
    const actualHejiRow = hejiRow + totalExtra;

    // 计算合计
    let sumField = 0, sumFlyers = 0, sumHH = 0, sumAmount = 0;
    for (const records of Object.values(outletGroups)) {
      sumField += records.length;
      for (const r of records) {
        sumFlyers += (r.flyers || 0);
        sumHH += (r.households || 0);
        sumAmount += (r.amount || 0);
      }
    }

    setCell(ws, actualHejiRow, 1, sumField);
    setCell(ws, actualHejiRow, 5, sumFlyers);
    setCell(ws, actualHejiRow, 6, sumHH);
    setCell(ws, actualHejiRow, 7, sumAmount);

    // 更新标题日期
    const month = today.slice(5, 7).replace(/^0/, '');
    const day = today.slice(8, 10).replace(/^0/, '');
    const dateStr = `${month}月${day}日`;
    updateSheetTitle(ws, dateStr);
  }

  // 下载
  const outWB = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([outWB], { type: 'application/octet-stream' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `外拓宣传通报_${today}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// 设置单元格值
function setCell(ws, row, col, value) {
  const addr = XLSX.utils.encode_cell({ r: row, c: col });
  ws[addr] = { t: typeof value === 'number' ? 'n' : 's', v: value };
}

// 插入一行（将下方所有行下移）
function insertSheetRow(ws, rowNum) {
  const newWS = {};
  for (const [addr, cell] of Object.entries(ws)) {
    if (addr.startsWith('!')) {
      newWS[addr] = cell;
      continue;
    }
    const decoded = XLSX.utils.decode_cell(addr);
    if (decoded.r >= rowNum) {
      decoded.r += 1;
    }
    newWS[XLSX.utils.encode_cell(decoded)] = cell;
  }
  // 更新 sheet 引用
  Object.keys(ws).forEach(k => delete ws[k]);
  Object.assign(ws, newWS);

  // 更新合并单元格
  if (ws['!merges']) {
    ws['!merges'] = ws['!merges'].map(m => {
      if (m.s.r >= rowNum) return { ...m, s: { ...m.s, r: m.s.r + 1 }, e: { ...m.e, r: m.e.r + 1 } };
      if (m.e.r >= rowNum) return { ...m, e: { ...m.e, r: m.e.r + 1 } };
      return m;
    });
  }
}

// 更新标题中的日期
function updateSheetTitle(ws, dateStr) {
  const A1 = ws['A1'];
  if (A1 && A1.v) {
    A1.v = A1.v.replace(/（.*?）/, `（${dateStr}）`);
  }
}
```

- [ ] **Step 2: 验证导出功能**

添加 2-3 条测试记录 → 点击"导出 Excel" → 下载 .xlsx → 用 Excel/WPS 打开 → 确认：
- 数据填入正确的网点和列
- 合计行数字正确
- 标题日期已更新

- [ ] **Step 3: Commit**

```bash
git add project-3/index.html
git commit -m "feat: add Excel export with template filling and dynamic row insertion"
```

---

### Task 6: 最终集成测试 + 部署

**Files:**
- Verify: `project-3/index.html` — 完整功能测试

- [ ] **Step 1: 全流程集成测试**

在手机上（或使用 Safari 响应式设计模式模拟 iPhone）执行完整流程：

1. 打开 index.html
2. 粘贴测试消息：
```
[太阳]5月2日龙游大众网点铺面普访宣传[太阳] 
普访时间：8:02-9:03
普访地点：桥下菜市场
普访人员 : 苏元新 廖利
普访户数：36户
单页发放：32张
普访成效:
余额 1户，资金 4万；
理财0户，资金0万；
保险0户，资金0万；
```
3. 点击"识别并预览" → 确认字段正确
4. 点击"确认添加"
5. 粘贴第二条精走消息：
```
[太阳]5月2日龙游横山网点精走宣传[太阳] 
精访时间：10:00-11:30
精访地点：溪边村
精访人员 : 张三
精访户数：5户
单页发放：5张
精访成效:
余额 1户，资金 3万；
理财0户，资金0万；
保险0户，资金0万；
```
6. 确认添加
7. 点击"导出 Excel" → 下载文件
8. 打开 Excel → 验证龙游（普+定）sheet 大众行和龙游-精走 sheet 横山行均已正确填入

- [ ] **Step 2: 修复集成测试中发现的问题**

根据测试结果修复任何 bug。

- [ ] **Step 3: 部署到 GitHub Pages**

```bash
cd project-3
git add index.html
git commit -m "feat: complete WeChat-to-Excel tool v1.0"
git push origin main
```

GitHub Pages 设置：Settings → Pages → Source: `main` branch, root folder。

手机访问：`https://<username>.github.io/<repo>/project-3/`

- [ ] **Step 4: 手机端添加到桌面**

Safari → 打开链接 → 分享按钮 → "添加到主屏幕" → 命名"外拓汇总" → 添加。

---

### Task 7: 自检清单检查

- [ ] 加载页面 → 文本框和按钮正确显示
- [ ] 粘贴空文本 → 提示 "请先粘贴微信消息"
- [ ] 粘贴非微信文本 → 提示 "未能识别网点"
- [ ] 粘贴含有效网点但格式不完整 → 尽可能提取，缺失字段留空
- [ ] 粘贴普访消息 → 正确提取 9 字段，sheet 路由至 "龙游（普+定）"
- [ ] 粘贴精走消息 → 正确提取，sheet 路由至 "龙游-精走"
- [ ] 网点匹配失败 → 显示下拉列表供手动选择
- [ ] 确认添加 → 记录出现在列表，摘要更新
- [ ] 刷新页面 → 记录仍在
- [ ] 删除单条记录 → 列表和摘要更新
- [ ] 清空全部 → 确认弹窗后清除
- [ ] 无记录时点导出 → 提示 "今日没有记录"
- [ ] 导出 Excel → 文件下载，数据正确，合计行正确，标题日期更新
- [ ] 同网点多条记录 → 依次填入槽位
- [ ] Excel 模板文件与 index.html 放置在同一目录 → 导出功能可用

---

## 自检

**1. Spec 覆盖：**
- ✅ 微信消息粘贴 → Task 1 (textarea)
- ✅ 正则解析引擎 → Task 2
- ✅ 网点匹配 → Task 2 (matchOutlet)
- ✅ Sheet 路由 → Task 2 (routeSheet logic)
- ✅ 预览确认 → Task 3
- ✅ 手动修正（网点/Sheet） → Task 3 (dropdown fallback)
- ✅ localStorage 持久化 → Task 4
- ✅ 记录列表 + 删除 → Task 4
- ✅ Excel 导出模板填充 → Task 5
- ✅ 动态扩容 → Task 5 (insertSheetRow)
- ✅ 合计行重算 → Task 5 (sum + shift)
- ✅ 标题日期替换 → Task 5 (updateSheetTitle)
- ✅ 手机端 → Task 1 (viewport meta, responsive CSS)
- ✅ 部署 → Task 6

**2. 占位符扫描：** 无 TBD/TODO。所有函数均有完整实现代码。

**3. 类型一致性：** `parseMessage()` 返回 `{ outlet, sheet, method, time, location, flyers, households, amount }` → Task 3 `currentRecord` 和 Task 4 `allRecords` 使用相同字段名 → Task 5 `outletGroups` 按 `r.outlet` 和 `r.sheet` 分组 → 一致。
