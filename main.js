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
      card.title = 'اضغط في أي مكان هنا لنسخ الرسالة';

      // عمل كود مميز للطلب لحفظ حالته
      let hash = 0;
      for (let i = 0; i < order.text.length; i++) {
        hash = Math.imul(31, hash) + order.text.charCodeAt(i) | 0;
      }
      const orderId = 'sent_order_' + hash;
      const isSent = localStorage.getItem(orderId) === 'true';

      const header = document.createElement('div');
      header.className = 'order-header';
      
      const statusBadge = document.createElement('span');
      statusBadge.className = 'status-badge';
      
      const titleText = document.createElement('span');
      titleText.innerText = order.title;

      if (isSent) {
        card.classList.add('sent');
        statusBadge.innerText = '✅ تم النسخ مسبقاً';
      } else {
        statusBadge.innerText = '🖱️ اضغط للنسخ';
      }

      header.appendChild(statusBadge);
      header.appendChild(titleText);

      const details = document.createElement('div');
      details.className = 'order-details';
      details.innerText = order.text;

      // وظيفة النسخ عند الضغط على الكارت بالكامل
      card.onclick = () => {
        navigator.clipboard.writeText(order.text).then(() => {
          // حفظ الحالة
          localStorage.setItem(orderId, 'true');
          
          // تحديث شكل الكارت
          card.classList.add('sent');
          statusBadge.innerText = '✅ تم النسخ!';
        });
      };

      card.appendChild(header);
      card.appendChild(details);

      ordersContainer.appendChild(card);
    });
  });
});
