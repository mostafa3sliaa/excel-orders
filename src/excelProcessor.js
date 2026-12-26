import * as XLSX from 'xlsx';

// Utility to count words
function wordCount(str) {
  if (!str || typeof str !== 'string') return 0;
  return str.trim().split(/\s+/).filter(Boolean).length;
}

// Check if a string is mostly numeric (> 50% digits)
function isMostlyNumeric(str) {
  if (!str || typeof str !== 'string') return false;
  const cleaned = str.replace(/\s+/g, '');
  if (cleaned.length === 0) return false;
  const digits = cleaned.replace(/[^\d.]/g, '');
  return (digits.length / cleaned.length) > 0.5;
}

// Normalize Egyptian phone numbers cleanly
function formatPhone(rawPhone) {
  let phone = (rawPhone || '').toString().trim();
  const compact = phone.replace(/[\s\-()]/g, '');
  if (compact.startsWith('+20') && compact.length === 13) {
    return '0' + compact.slice(3);
  }
  if (compact.startsWith('20') && compact.length === 12) {
    return '0' + compact.slice(2);
  }
  if (compact.length === 10 && compact.startsWith('1')) {
    return '0' + compact;
  }
  return phone;
}

// Generate alias mappings (order matters for fallback substring matching)
const columnMapping = {
  name: [
    'fullname', 'full name', 'customer name', 'client name', 'name', 'customer', 'client',
    'الاسم', 'الاسم بالكامل', 'اسم العميل', 'اسم المستلم', 'العميل', 'المرسل اليه', 'المرسل إليه'
  ],
  phone2: [
    'phone2', 'phone 2', 'alt phone', 'alternative phone', 'secondary phone', 'mobile 2', 'mobile2',
    'رقم بديل', 'هاتف بديل', 'تليفون 2', 'رقم 2', 'هاتف 2', 'رقم اضافي', 'رقم إضافي',
    'رقم اخر', 'رقم آخر', 'رقم أخر', 'موبايل 2', 'هاتف اخر', 'فون اخر', 'فون آخر', 'فون 2'
  ],
  phone: [
    'phone', 'phone number', 'mobile', 'mobile number', 'tel', 'telephone', 'contact',
    'رقم الهاتف', 'التليفون', 'تليفون', 'الموبايل', 'رقم الموبايل', 'رقم التليفون',
    'رقم المستلم', 'هاتف', 'موبايل 1', 'موبايل1', 'جوال', 'فون', 'الرقم'
  ],
  address: [
    'address', 'full address', 'delivery address', 'shipping address', 'street',
    'العنوان', 'عنوان', 'العنوان بالتفصيل', 'العنوان بالكامل', 'عنوان المستلم'
  ],
  area: [
    'city', 'governorate', 'gov', 'state', 'province', 'region', 'area',
    'المنطقة', 'منطقة', 'المنطقه', 'المحافظة', 'المحافظه', 'المدينة', 'المدينه'
  ],
  products: [
    'variant', 'variants', 'products', 'product', 'order details', 'item', 'items', 'description',
    'المنتجات', 'المنتج', 'منتجات', 'محتوى الشحنه', 'محتوى الشحنة', 'المحتوى', 'محتوى',
    'الاصناف', 'الأصناف', 'الصنف', 'المقاس', 'الطلب', 'تفاصيل الطلب', 'ملاحظات',
    'التفاصيل', 'تفاصيل', 'البيان', 'الصنف / الموديل', 'الموديل', 'المطلوب', 'مطلوب'
  ],
  shipping: [
    'shipping cost', 'shipping_cost', 'shipping fee', 'delivery cost', 'delivery fee', 'shipping',
    'مصاريف الشحن', 'تكلفة الشحن', 'سعر الشحن', 'الشحن', 'شحن'
  ],
  price: [
    'total cost', 'total_cost', 'total price', 'total_price', 'total amount', 'grand total', 'net total',
    'price', 'total', 'cost', 'amount', 'cod',
    'الاجمالي شامل الشحن', 'الإجمالي شامل الشحن', 'إجمالي الحساب', 'اجمالي الحساب',
    'الإجمالي', 'الاجمالي', 'الاجمالى', 'الإجمالى', 'مبلغ التحصيل', 'قيمة الاوردر',
    'المبلغ الأصلي', 'المبلغ الاصلي', 'المبلغ', 'السعر', 'سعر', 'قيمة', 'المجموع', 'التكلفة'
  ],
};

function canMatchSubstring(standardCol, col, alias) {
  if (!col.includes(alias)) return false;

  // Prevent "order id" / "رقم الطلب" / "رقم البوليصة" from matching phone via "الرقم"
  if (standardCol === 'phone' && alias === 'الرقم') {
    if (col.includes('طلب') || col.includes('اوردر') || col.includes('بوليص') || col.includes('order')) {
      return false;
    }
  }

  // Prevent "Total Cost" or "الاجمالي شامل الشحن" from matching shipping
  if (standardCol === 'shipping') {
    if (col.includes('total') || col.includes('اجمالي') || col.includes('إجمالي') || col.includes('شامل')) {
      return false;
    }
  }

  // Prevent "Shipping Cost" or "تكلفة الشحن" from matching price
  if (standardCol === 'price') {
    const isTotalCol = col.includes('total') || col.includes('اجمالي') || col.includes('إجمالي') || col.includes('شامل');
    if ((col.includes('shipping') || col.includes('delivery') || col.includes('شحن')) && !isTotalCol) {
      return false;
    }
  }

  return true;
}

export function parseExcelBuffer(data) {
  // Enable cellStyles so SheetJS reads row/column visibility (Excel AutoFilter hidden rows)
  const workbook = XLSX.read(data, { type: 'array', cellStyles: true });

  const firstSheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[firstSheetName];

  // Count how many rows are hidden (e.g. by an active Excel filter)
  const rowsMeta = worksheet['!rows'] || [];
  let hiddenRowsCount = 0;
  for (let i = 0; i < rowsMeta.length; i++) {
    if (rowsMeta[i] && rowsMeta[i].hidden) {
      hiddenRowsCount++;
    }
  }

  // Convert to array of arrays, skipping rows hidden by Excel AutoFilter
  const rawData = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    raw: false,
    defval: '',
    skipHidden: true
  });

  if (rawData.length === 0) {
    throw new Error('الملف فارغ أو لا توجد صفوف ظاهرة.');
  }

  // Find the header row
  let headerIdx = 0;
  for (let i = 0; i < Math.min(10, rawData.length); i++) {
    const rowArr = rawData[i] || [];
    const rowStr = rowArr.filter(c => c !== undefined && c !== null).join(' ').toLowerCase();
    const hasPhone =
      rowStr.includes('phone') || rowStr.includes('mobile') || rowStr.includes('tel') ||
      rowStr.includes('رقم') || rowStr.includes('هاتف') || rowStr.includes('تليفون') ||
      rowStr.includes('موبايل') || rowStr.includes('فون');
    const hasName =
      rowStr.includes('name') || rowStr.includes('customer') || rowStr.includes('client') ||
      rowStr.includes('اسم') || rowStr.includes('عميل');
    const hasProduct =
      rowStr.includes('variant') || rowStr.includes('product') || rowStr.includes('item') ||
      rowStr.includes('مطلوب') || rowStr.includes('محتوى') || rowStr.includes('منتج') || rowStr.includes('صنف');
    const hasAddress =
      rowStr.includes('address') || rowStr.includes('city') ||
      rowStr.includes('عنوان') || rowStr.includes('محافظ') || rowStr.includes('منطق');

    if (hasPhone && (hasName || hasProduct || hasAddress)) {
      headerIdx = i;
      break;
    }
  }

  // Extract headers safely (handling sparse arrays from hidden columns)
  const rawHeaderRow = rawData[headerIdx] || [];
  const headers = [];
  for (let c = 0; c < rawHeaderRow.length; c++) {
    const val = rawHeaderRow[c];
    const text = val !== undefined && val !== null ? String(val).toLowerCase().trim() : '';
    headers.push(text !== '' ? text : `unnamed_${c}`);
  }

  const rows = rawData.slice(headerIdx + 1).filter(r => {
    if (!r || r.length === 0) return false;
    for (let c = 0; c < r.length; c++) {
      if (r[c] !== undefined && r[c] !== null && String(r[c]).trim() !== '') return true;
    }
    return false;
  });

  // Map to array of objects
  let dataObjects = rows.map(row => {
    const obj = {};
    for (let index = 0; index < headers.length; index++) {
      const header = headers[index];
      const cell = row[index];
      obj[header] = cell !== undefined && cell !== null ? String(cell).trim() : '';
    }
    return obj;
  });

  // Pass 1A: Exact Alias Mapping
  const renameDict = {};
  const assignedStandards = new Set();

  for (const [standardCol, aliases] of Object.entries(columnMapping)) {
    for (const col of headers) {
      if (renameDict[col] || col.startsWith('unnamed_')) continue;
      if (aliases.some(alias => col === alias.toLowerCase())) {
        renameDict[col] = standardCol;
        assignedStandards.add(standardCol);
        break;
      }
    }
  }

  // Pass 1B: Substring Alias Mapping (for columns not yet matched)
  for (const [standardCol, aliases] of Object.entries(columnMapping)) {
    if (assignedStandards.has(standardCol)) continue;
    for (const col of headers) {
      if (renameDict[col] || col.startsWith('unnamed_')) continue;
      if (aliases.some(alias => canMatchSubstring(standardCol, col, alias.toLowerCase()))) {
        renameDict[col] = standardCol;
        assignedStandards.add(standardCol);
        break;
      }
    }
  }

  let unmappedCols = headers.filter(c => !renameDict[c] && !c.startsWith('unnamed_'));

  // Pass 2: Smart Heuristics for any remaining missing standard fields
  // Price
  if (!assignedStandards.has('price') && dataObjects.length > 0) {
    let maxMean = -1;
    let bestPriceCol = null;
    for (const col of unmappedCols) {
      // Skip obvious order/waybill ID columns (header itself is purely numeric)
      if (/^\d+$/.test(col)) continue;
      let validNumsCount = 0;
      let sum = 0;
      dataObjects.forEach(row => {
        const val = row[col] ? row[col].replace(/[^\d.]/g, '') : '';
        if (val && !isNaN(val) && isMostlyNumeric(row[col])) {
          validNumsCount++;
          sum += parseFloat(val);
        }
      });
      const meanRatio = validNumsCount / dataObjects.length;
      if (meanRatio > 0.5) {
        const colMean = sum / validNumsCount;
        if (colMean > maxMean) {
          maxMean = colMean;
          bestPriceCol = col;
        }
      }
    }
    if (bestPriceCol) {
      renameDict[bestPriceCol] = 'price';
      assignedStandards.add('price');
      unmappedCols = unmappedCols.filter(c => c !== bestPriceCol);
    }
  }

  // Phone
  if (!assignedStandards.has('phone') && dataObjects.length > 0) {
    for (const col of unmappedCols) {
      let validPhonesCount = 0;
      dataObjects.forEach(row => {
        const digits = row[col] ? row[col].replace(/\D/g, '') : '';
        if (digits.length >= 10 && digits.length <= 12) {
          validPhonesCount++;
        }
      });
      if (validPhonesCount / dataObjects.length > 0.5) {
        renameDict[col] = 'phone';
        assignedStandards.add('phone');
        unmappedCols = unmappedCols.filter(c => c !== col);
        break;
      }
    }
  }

  // Name
  if (!assignedStandards.has('name') && dataObjects.length > 0) {
    let bestNameCol = null;
    for (const col of unmappedCols) {
      let totalWords = 0;
      let numCount = 0;
      dataObjects.forEach(row => {
        if (isMostlyNumeric(row[col])) numCount++;
        totalWords += wordCount(row[col]);
      });
      if (numCount / dataObjects.length < 0.3) {
        const avgW = totalWords / dataObjects.length;
        if (avgW >= 1.5 && avgW <= 4.0) {
          bestNameCol = col;
          break;
        }
      }
    }
    if (bestNameCol) {
      renameDict[bestNameCol] = 'name';
      assignedStandards.add('name');
      unmappedCols = unmappedCols.filter(c => c !== bestNameCol);
    }
  }

  // Address
  if (!assignedStandards.has('address') && dataObjects.length > 0) {
    let bestAddrCol = null;
    let maxAvgWords = 0;
    for (const col of unmappedCols) {
      let totalWords = 0;
      let numCount = 0;
      dataObjects.forEach(row => {
        if (isMostlyNumeric(row[col])) numCount++;
        totalWords += wordCount(row[col]);
      });
      if (numCount / dataObjects.length < 0.3) {
        const avgW = totalWords / dataObjects.length;
        if (avgW > 3.5 && avgW > maxAvgWords) {
          maxAvgWords = avgW;
          bestAddrCol = col;
        }
      }
    }
    if (bestAddrCol) {
      renameDict[bestAddrCol] = 'address';
      assignedStandards.add('address');
      unmappedCols = unmappedCols.filter(c => c !== bestAddrCol);
    }
  }

  // Products
  if (!assignedStandards.has('products') && dataObjects.length > 0) {
    let bestProdCol = null;
    let maxAvgWords = 0;
    for (const col of unmappedCols) {
      let totalWords = 0;
      let numCount = 0;
      dataObjects.forEach(row => {
        if (isMostlyNumeric(row[col])) numCount++;
        totalWords += wordCount(row[col]);
      });
      if (numCount / dataObjects.length < 0.3) {
        const avgW = totalWords / dataObjects.length;
        if (avgW >= 1.0 && avgW > maxAvgWords) {
          maxAvgWords = avgW;
          bestProdCol = col;
        }
      }
    }
    if (bestProdCol) {
      renameDict[bestProdCol] = 'products';
      assignedStandards.add('products');
      unmappedCols = unmappedCols.filter(c => c !== bestProdCol);
    }
  }

  // Rename keys in dataObjects
  dataObjects = dataObjects.map(row => {
    const newRow = {};
    for (const [key, val] of Object.entries(row)) {
      const newKey = renameDict[key] || key;
      newRow[newKey] = val;
    }
    return newRow;
  });

  // Filter out invalid rows (like totals, empty rows, or summaries)
  dataObjects = dataObjects.filter(row => {
    if (!row.phone || row.phone.trim() === '' || row.phone.trim().toLowerCase() === 'nan') return false;

    const nameStr = (row.name || '').toLowerCase();
    const phoneStr = (row.phone || '').toLowerCase();

    // 1. Check for summary row keywords
    const excludeWords = ['اجمالي', 'إجمالي', 'اجمالى', 'إجمالى', 'مجموع', 'total', 'متبقي', 'المتبقي', 'متبقى', 'المتبقى', 'مدفوع', 'المدفوع', 'حساب'];
    for (const w of excludeWords) {
      if (nameStr.includes(w) || phoneStr.includes(w)) return false;
    }

    // 2. Phone must have a reasonable number of digits (at least 8) to be a real phone
    const digits = phoneStr.replace(/\D/g, '');
    if (digits.length < 8) return false;

    return true;
  });

  // Generate Messages
  const messages = {};
  const finalMessageArr = [];
  const parsedOrders = [];
  let grandTotal = 0;

  dataObjects.forEach((row, i) => {
    const customerBlock = [];
    const name = row.name && row.name.toLowerCase() !== 'nan' ? row.name : '';
    const phone = formatPhone(row.phone);
    const area = row.area && row.area.toLowerCase() !== 'nan' ? row.area.trim() : '';
    let address = row.address && row.address.toLowerCase() !== 'nan' ? row.address : '';

    address = address.replace(/العنوان\s*:/g, '').trim();

    if (name) {
      customerBlock.push(`العميل: ${name}`);
    }
    customerBlock.push(`الهاتف: ${phone}`);

    if (row.phone2 && row.phone2.toLowerCase() !== 'nan' && row.phone2.trim() !== '') {
      const p2 = formatPhone(row.phone2);
      customerBlock.push(`رقم اخر: ${p2}`);
    }

    if (area) {
      customerBlock.push(`المحافظة: ${area}`);
    }

    if (address) {
      customerBlock.push(`العنوان: ${address}`);
    }

    if (row.products && row.products.toLowerCase() !== 'nan' && row.products.trim() !== '') {
      customerBlock.push(`المنتج: ${row.products}`);
    }

    let priceNum = 0;
    if (row.price && row.price.toLowerCase() !== 'nan' && row.price.trim() !== '') {
      const priceStr = row.price.replace(/\.0+$/, '');
      customerBlock.push(`السعر: ${priceStr}`);

      const parsedVal = parseFloat(priceStr.replace(/[^\d.]/g, ''));
      if (!isNaN(parsedVal)) {
        priceNum = parsedVal;
        grandTotal += priceNum;
      }
    }

    const singleMsg = customerBlock.join('\n');
    finalMessageArr.push(singleMsg);
    finalMessageArr.push('\n----------------------\n');

    let title = `طلب ${i + 1}`;
    if (name) title += ` - ${name}`;
    messages[title] = singleMsg;

    parsedOrders.push({
      title: title,
      text: singleMsg,
      phone: phone,
      price: priceNum
    });
  });

  const allMessages = {
    'جميع الطلبات': finalMessageArr.join('\n').trim(),
    ...messages
  };

  return {
    messages: allMessages,
    orders: parsedOrders,
    total: Math.round(grandTotal * 100) / 100,
    hiddenRowsCount: hiddenRowsCount,
    detectedColumns: renameDict
  };
}

export function processExcelFile(file, callback) {
  const reader = new FileReader();

  reader.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const result = parseExcelBuffer(data);
      callback(null, result);
    } catch (err) {
      console.error(err);
      callback(err.message, null);
    }
  };

  reader.onerror = function() {
    callback('فشل في قراءة الملف.', null);
  };

  reader.readAsArrayBuffer(file);
}
