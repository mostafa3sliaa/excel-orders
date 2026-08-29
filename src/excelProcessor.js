import * as XLSX from 'xlsx';

// Utility to count words
function wordCount(str) {
  if (!str || typeof str !== 'string') return 0;
  return str.trim().split(/\s+/).length;
}

// Check if a string is mostly numeric
function isMostlyNumeric(str) {
  if (!str) return false;
  const digits = str.replace(/[^\d.]/g, '');
  return digits.length > 0;
}

// Generate alias mappings
const columnMapping = {
  name: ['name', 'الاسم', 'اسم العميل', 'اسم المستلم', 'العميل', 'المرسل اليه', 'المرسل إليه'],
  phone: ['phone', 'رقم الهاتف', 'التليفون', 'تليفون', 'الموبايل', 'رقم الموبايل', 'رقم المستلم', 'هاتف', 'موبايل 1', 'موبايل1', 'جوال'],
  phone2: ['phone2', 'رقم بديل', 'هاتف بديل', 'تليفون 2', 'رقم 2', 'هاتف 2', 'رقم اضافي', 'رقم إضافي', 'رقم اخر', 'رقم آخر', 'رقم أخر', 'موبايل 2', 'هاتف اخر', 'فون اخر', 'فون آخر'],
  address: ['address', 'العنوان', 'عنوان', 'العنوان بالتفصيل', 'عنوان المستلم'],
  area: ['area', 'المنطقة', 'منطقة', 'المحافظة', 'المدينة'],
  products: ['products', 'المنتجات', 'المنتج', 'منتجات', 'محتوى الشحنه', 'محتوى الشحنة', 'المحتوى', 'الاصناف', 'الأصناف', 'الصنف', 'المقاس', 'الطلب', 'ملاحظات', 'التفاصيل', 'تفاصيل', 'البيان', 'الصنف / الموديل', 'الموديل', 'المطلوب', 'مطلوب', 'محتوى'],
  price: ['price', 'السعر', 'سعر', 'قيمة', 'المبلغ', 'قيمة الاوردر', 'المبلغ الأصلي', 'المبلغ الاصلي', 'total_price', 'الإجمالي', 'الاجمالي', 'المجموع', 'إجمالي الحساب', 'اجمالي الحساب', 'الاجمالى', 'الإجمالى', 'مبلغ التحصيل', 'التكلفة'],
};

export function processExcelFile(file, callback) {
  const reader = new FileReader();
  
  reader.onload = function(e) {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      
      // Convert to array of arrays (handling raw data)
      const rawData = XLSX.utils.sheet_to_json(worksheet, { header: 1, raw: false });
      
      if (rawData.length === 0) {
        throw new Error('الملف فارغ.');
      }
      
      // Find the header row
      let headerIdx = 0;
      for (let i = 0; i < Math.min(10, rawData.length); i++) {
        const rowStr = (rawData[i] || []).join(' ').toLowerCase();
        const hasPhone = rowStr.includes('phone') || rowStr.includes('رقم') || rowStr.includes('هاتف') || rowStr.includes('تليفون');
        const hasName = rowStr.includes('name') || rowStr.includes('اسم') || rowStr.includes('عميل');
        const hasProduct = rowStr.includes('مطلوب') || rowStr.includes('محتوى') || rowStr.includes('منتج');
        const hasAddress = rowStr.includes('عنوان') || rowStr.includes('محافظة');
        
        // If we find phone and at least one other identifying column type, we assume it's the header
        if (hasPhone && (hasName || hasProduct || hasAddress)) {
          headerIdx = i;
          break;
        }
      }
      
      const headers = rawData[headerIdx].map(h => (h || 'Unnamed').toString().toLowerCase().trim());
      const rows = rawData.slice(headerIdx + 1).filter(r => r && r.length > 0 && r.some(cell => cell !== undefined && cell !== ''));
      
      // Map to array of objects
      let dataObjects = rows.map(row => {
        let obj = {};
        headers.forEach((header, index) => {
          obj[header] = row[index] !== undefined ? row[index].toString().trim() : '';
        });
        return obj;
      });

      // Pass 1: Alias Mapping
      let renameDict = {};
      for (const [standardCol, aliases] of Object.entries(columnMapping)) {
        for (const col of headers) {
          if (renameDict[col]) continue;
          if (aliases.some(alias => col.includes(alias.toLowerCase()))) {
            renameDict[col] = standardCol;
            break;
          }
        }
      }

      const mappedValues = Object.values(renameDict);
      let unmappedCols = headers.filter(c => !renameDict[c] && !mappedValues.includes(c));

      // Pass 2: Smart Heuristics
      // Price
      if (!Object.values(renameDict).includes('price')) {
        let maxMean = -1;
        let bestPriceCol = null;
        for (const col of unmappedCols) {
          let validNumsCount = 0;
          let sum = 0;
          dataObjects.forEach(row => {
            let val = row[col] ? row[col].replace(/[^\d.]/g, '') : '';
            if (val && !isNaN(val)) {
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
          unmappedCols = unmappedCols.filter(c => c !== bestPriceCol);
        }
      }

      // Phone
      if (!Object.values(renameDict).includes('phone')) {
        for (const col of unmappedCols) {
          let validPhonesCount = 0;
          dataObjects.forEach(row => {
            let digits = row[col] ? row[col].replace(/\D/g, '') : '';
            if (digits.length >= 10 && digits.length <= 11) {
              validPhonesCount++;
            }
          });
          if (validPhonesCount / dataObjects.length > 0.5) {
            renameDict[col] = 'phone';
            unmappedCols = unmappedCols.filter(c => c !== col);
            break;
          }
        }
      }

      // Name
      if (!Object.values(renameDict).includes('name')) {
        let bestNameCol = null;
        for (const col of unmappedCols) {
          let validWordsCount = 0;
          let totalWords = 0;
          let numCount = 0;
          dataObjects.forEach(row => {
            if (isMostlyNumeric(row[col])) numCount++;
            let aw = wordCount(row[col]);
            if (aw >= 1.5 && aw <= 4.0) validWordsCount++;
            totalWords += aw;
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
          unmappedCols = unmappedCols.filter(c => c !== bestNameCol);
        }
      }

      // Address
      if (!Object.values(renameDict).includes('address')) {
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
          unmappedCols = unmappedCols.filter(c => c !== bestAddrCol);
        }
      }

      // Products (if not found by aliases)
      if (!Object.values(renameDict).includes('products')) {
        let bestProdCol = null;
        let maxAvgWords = 0;
        for (const col of unmappedCols) {
          // Skip if it's already mapped to something else just in case
          if (Object.values(renameDict).includes(col)) continue;
          
          let totalWords = 0;
          let numCount = 0;
          dataObjects.forEach(row => {
            if (isMostlyNumeric(row[col])) numCount++;
            totalWords += wordCount(row[col]);
          });
          if (numCount / dataObjects.length < 0.3) {
            const avgW = totalWords / dataObjects.length;
            // Products usually have a few words, if it's the next most wordy column after address
            if (avgW >= 1.0 && avgW > maxAvgWords) {
              maxAvgWords = avgW;
              bestProdCol = col;
            }
          }
        }
        if (bestProdCol) {
          renameDict[bestProdCol] = 'products';
          unmappedCols = unmappedCols.filter(c => c !== bestProdCol);
        }
      }

      // Rename keys in dataObjects
      dataObjects = dataObjects.map(row => {
        let newRow = {};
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
        for (let w of excludeWords) {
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
        let customerBlock = [];
        let name = row.name && row.name.toLowerCase() !== 'nan' ? row.name : '';
        let phone = row.phone.trim();
        if (phone.length === 10 && phone.startsWith('1')) phone = '0' + phone;
        let address = row.address && row.address.toLowerCase() !== 'nan' ? row.address : '';
        
        address = address.replace(/العنوان\s*:/g, '').trim();

        customerBlock.push(`العميل: ${name}`);
        customerBlock.push(`الهاتف: ${phone}`);

        if (row.phone2 && row.phone2.toLowerCase() !== 'nan' && row.phone2.trim() !== '') {
          let p2 = row.phone2.trim();
          if (p2.length === 10 && p2.startsWith('1')) p2 = '0' + p2;
          customerBlock.push(`رقم اخر: ${p2}`);
        }

        customerBlock.push(`العنوان: ${address}`);

        if (row.products && row.products.toLowerCase() !== 'nan' && row.products.trim() !== '') {
          customerBlock.push(`المنتج: ${row.products}`);
        }

        let priceNum = 0;
        if (row.price && row.price.toLowerCase() !== 'nan' && row.price.trim() !== '') {
          let priceStr = row.price.replace('.0', '');
          customerBlock.push(`السعر: ${priceStr}`);
          
          let parsedVal = parseFloat(priceStr.replace(/[^\d.]/g, ''));
          if (!isNaN(parsedVal)) {
            priceNum = parsedVal;
            grandTotal += priceNum;
          }
        }

        let singleMsg = customerBlock.join('\n');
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

      callback(null, {
        messages: allMessages,
        orders: parsedOrders,
        total: grandTotal
      });

    } catch (err) {
      console.error(err);
      callback(err.message, null);
    }
  };
  
  reader.onerror = function() {
    callback("فشل في قراءة الملف.", null);
  };

  reader.readAsArrayBuffer(file);
}
