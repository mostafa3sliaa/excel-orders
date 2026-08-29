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

      const header = document.createElement('div');
      header.className = 'order-header';
      header.innerText = order.title;

      const details = document.createElement('div');
      details.className = 'order-details';
      details.innerText = order.text;

      const actions = document.createElement('div');
      actions.className = 'order-actions';

      const waBtn = document.createElement('button');
      waBtn.className = 'btn-whatsapp';
      waBtn.innerHTML = 'إرسال واتساب';
      waBtn.onclick = () => {
        let phone = order.phone;
        if (phone.startsWith('01')) phone = '2' + phone; // التنسيق الدولي لمصر كمثال
        const url = `https://wa.me/${phone}?text=${encodeURIComponent(order.text)}`;
        window.open(url, '_blank');
      };

      const copyBtn = document.createElement('button');
      copyBtn.className = 'btn-copy';
      copyBtn.innerHTML = 'نسخ الرسالة';
      copyBtn.onclick = () => {
        navigator.clipboard.writeText(order.text).then(() => {
          const original = copyBtn.innerHTML;
          copyBtn.innerHTML = 'تم النسخ!';
          setTimeout(() => copyBtn.innerHTML = original, 2000);
        });
      };

      actions.appendChild(waBtn);
      actions.appendChild(copyBtn);

      card.appendChild(header);
      card.appendChild(details);
      card.appendChild(actions);

      ordersContainer.appendChild(card);
    });
  });
});
