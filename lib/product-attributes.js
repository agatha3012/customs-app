const fs = require('fs');
const path = require('path');

// 产品报关属性表：SKU → { hsCode, nameCN, spec, material, usage, domesticSource }
// 数据由 import_product_attributes.js 从「报关资料总表」生成
const ATTR_FILE = path.join(__dirname, '..', 'data', 'product_attributes.json');

let _attrs = null;       // Map: 规范化 SKU → 属性
let _bySuffix = null;    // Map: 去掉前缀的 SKU → 属性（模糊匹配用）

/** 规范化 SKU：去掉所有空白 */
function normSku(sku) {
  return String(sku == null ? '' : sku).replace(/\s+/g, '').trim();
}

/** 去掉 SKU 的前缀（首个 '-' 之前的部分），用于跨前缀模糊匹配，如 FUK-602-GY505 → 602-GY505 */
function suffixOf(sku) {
  return sku.replace(/^[A-Za-z0-9]+-/, '');
}

function load() {
  if (_attrs) return _attrs;

  _attrs = new Map();
  _bySuffix = new Map();

  try {
    if (fs.existsSync(ATTR_FILE)) {
      const raw = JSON.parse(fs.readFileSync(ATTR_FILE, 'utf-8'));
      Object.entries(raw).forEach(([sku, attr]) => {
        const n = normSku(sku);
        if (!n || !attr) return;
        _attrs.set(n, attr);
        const suf = suffixOf(n);
        // 多个 SKU 共享同一后缀时，优先保留第一个（确定性顺序）
        if (!_bySuffix.has(suf)) _bySuffix.set(suf, attr);
      });
    }
  } catch (e) {
    console.error('加载产品属性表失败:', e.message);
    _attrs = new Map();
    _bySuffix = new Map();
  }

  return _attrs;
}

/**
 * 按 SKU 查找产品报关属性。
 * 优先精确匹配；其次按「去掉前缀后的后缀」模糊匹配（处理 FD- / FUK- / SWK- 等前缀差异）。
 * @param {string} sku
 * @returns {{hsCode:number,nameCN:string,spec:string,material:string,usage:string,domesticSource:string}|null}
 */
function lookup(sku) {
  const m = load();
  if (m.size === 0) return null;

  const n = normSku(sku);
  if (!n) return null;

  if (_attrs.has(n)) return _attrs.get(n);

  const suf = suffixOf(n);
  if (suf && _bySuffix.has(suf)) return _bySuffix.get(suf);

  return null;
}

/** 当前已加载的 SKU 数 */
function size() {
  return load().size;
}

module.exports = { load, lookup, size };
