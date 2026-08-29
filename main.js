import { processExcelFile } from './src/excelProcessor.js';

const fileInput = document.getElementById('fileInput');
const ordersContainer = document.getElementById('ordersContainer');
const statsBox = document.getElementById('statsBox');
const loading = document.getElementById('loading');

fileInput.addEventListener('change', (event) => {
  const file = event.target.files[0];
  if (!file) return;

  loading.style.display = 'block';
  ordersContainer.innerHTML = '';
  statsBox.style.display = 'none';

  processExcelFile(file, (error, data) => {
    loading.style.display = 'none';
    
    if (error) {
      alert("حدث خطأ: " + error);
      return;
    }

    if (!data || !data.orders || data.orders.length === 0) {
      alert("لم يتم العثور على بيانات صالحة.");
      return;
    }

    // عرض الإحصائيات (الإجمالي وعدد الطلبات)
    statsBox.style.display = 'block';
    statsBox.innerText = `عدد الطلبات: ${data.orders.length} | إجمالي المبالغ: ${data.total} جنيه`;

    // إنشاء الكروت
    data.orders.forEach(order => {
      const card = document.createElement('div');
      card.className = 'order-card';

      // عمل كود مميز للطلب بناءً على النص الخاص به لحفظ حالته
      let hash = 0;
      for (let i = 0; i < order.text.length; i++) {
        hash = Math.imul(31, hash) + order.text.charCodeAt(i) | 0;
      }
      const orderId = 'sent_order_' + hash;
      const isSent = localStorage.getItem(orderId) === 'true';

      // إذا كان الطلب منسوخاً/مرسلاً من قبل، نعطيه شكلاً باهتاً أو مميزاً
      if (isSent) {
        card.style.opacity = '0.6';
        card.style.borderColor = '#4caf50';
        card.style.backgroundColor = '#f1fdf1'; // لون أخضر فاتح جداً
      }

      const header = document.createElement('div');
      header.className = 'order-header';
      header.innerText = order.title;

      const details = document.createElement('div');
      details.className = 'order-details';
      details.innerText = order.text;

      const actions = document.createElement('div');
      actions.className = 'order-actions';

      const copyBtn = document.createElement('button');
      copyBtn.className = 'btn-copy';
      
      if (isSent) {
        copyBtn.innerHTML = '✅ تم النسخ مسبقاً';
        copyBtn.style.backgroundColor = '#4caf50';
      } else {
        copyBtn.innerHTML = '📋 نسخ الرسالة';
      }

      copyBtn.onclick = () => {
        navigator.clipboard.writeText(order.text).then(() => {
          // حفظ الحالة في المتصفح حتى لو قفل وفتح تاني
          localStorage.setItem(orderId, 'true');
          
          // تحديث شكل الكارت والزر
          copyBtn.innerHTML = '✅ تم النسخ!';
          copyBtn.style.backgroundColor = '#4caf50';
          card.style.opacity = '0.6';
          card.style.borderColor = '#4caf50';
          card.style.backgroundColor = '#f1fdf1';
        });
      };

      actions.appendChild(copyBtn);

      card.appendChild(header);
      card.appendChild(details);
      card.appendChild(actions);

      ordersContainer.appendChild(card);
    });
  });
});
