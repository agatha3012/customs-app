/**
 * 导入「报关资料总表」中的产品报关属性
 *
 * 从总表（如 7-9月报关资料总表）解析出 SKU → 报关属性 的映射，
 * 写入 data/product_attributes.json，供生成报关资料时填充：
 *   - 规格型号 (spec)
 *   - 材质     (material)
 *   - 用途     (usage)
 *   - 境内货源 (domesticSource)
 *   - 商品编码 (hsCode) / 商品名称 (nameCN) 一并保存备用
 *
 * 用法：
 *   node import_product_attributes.js <总表.xlsx路径>
 *   缺省路径: D:/桌面/7-9月报关资料总表(1).xlsx
 */
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');

const DEFAULT_PATH = 'D:/桌面/7-9月报关资料总表(1).xlsx';
const OUT_FILE = path.join(__dirname, 'data', 'product_attributes.json');

// 表头关键词（用于自动定位列）
const COL_KEYS = {
  hsCode: ['商品编码', 'HS编码', '海关编码'],
  sku: ['SKU'],
  nameCN: ['商品名称', '中文品名', '品名'],
  spec: ['规格型号', '规格', '型号'],
  material: ['材质'],
  usage: ['用途'],
  domesticSource: ['境内货源地', '境内货源', '货源地'],
};

/** 清洗文本：去掉首尾空白，折叠内部连续空白/换行为单个空格 */
function cleanText(v) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
}

/** 规范化 SKU：去掉所有空白 */
function normSku(v) {
  return String(v == null ? '' : v).replace(/\s+/g, '').trim();
}

/** 在工作表中定位各列列号（按表头关键词，大小写不敏感） */
function locateColumns(header) {
  const col = {};
  for (let i = 0; i < header.length; i++) {
    const h = cleanText(header[i]);
    if (!h) continue;
    for (const [field, keys] of Object.entries(COL_KEYS)) {
      if (col[field] !== undefined) continue;
      if (keys.some(k => h === k || h.includes(k))) col[field] = i;
    }
  }
  return col;
}

/** 找到含产品属性表头的工作表 */
function findSheet(wb) {
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    for (let i = 0; i < Math.min(data.length, 10); i++) {
      const cols = locateColumns(data[i] || []);
      if (cols.sku !== undefined && cols.spec !== undefined &&
          cols.material !== undefined && cols.usage !== undefined) {
        return { name, headerRow: i, data, cols };
      }
    }
  }
  return null;
}

function main() {
  const inputPath = process.argv[2] || DEFAULT_PATH;
  if (!fs.existsSync(inputPath)) {
    console.error('文件不存在: ' + inputPath);
    process.exit(1);
  }

  const wb = XLSX.readFile(inputPath);
  const found = findSheet(wb);
  if (!found) {
    console.error('未找到含「SKU / 规格型号 / 材质 / 用途」表头的工作表');
    process.exit(1);
  }

  const { name, headerRow, data, cols } = found;
  const map = {};
  let blankSku = 0;

  for (let i = headerRow + 1; i < data.length; i++) {
    const row = data[i] || [];
    const sku = normSku(row[cols.sku]);
    if (!sku) { blankSku++; continue; }
    if (map[sku]) continue; // 同 SKU 只保留首条

    const get = (f) => (cols[f] !== undefined ? cleanText(row[cols[f]]) : '');
    const hsRaw = get('hsCode');

    map[sku] = {
      hsCode: hsRaw ? Number(String(hsRaw).replace(/[^\d]/g, '')) || 0 : 0,
      nameCN: get('nameCN'),
      spec: get('spec'),
      material: get('material'),
      usage: get('usage'),
      domesticSource: get('domesticSource'),
    };
  }

  const dir = path.dirname(OUT_FILE);
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  fs.writeFileSync(OUT_FILE, JSON.stringify(map, null, 2), 'utf-8');

  console.log('工作表: ' + name + ' (表头行 ' + headerRow + ')');
  console.log('导入 SKU 数: ' + Object.keys(map).length + ' (空 SKU 行 ' + blankSku + ')');
  console.log('已写入: ' + OUT_FILE);
}

main();
