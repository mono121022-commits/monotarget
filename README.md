# نُمو الصيدلية — Pharmacy Sales & Achievement Analytics

تطبيق ويب لتحليل مبيعات الصيدلية اليومية وإنجازاتها مع استيراد ملفات الإكسيل الكاملة (`63` عموداً)، سجل شهري تفاعلي (`History`)، إضافة أيام فائتة (نطاق موحد أو يوم بيوم)، مزامنة مع **Supabase**، وتصدير مخصص لملف `.xlsx` منسق.

## التشغيل المحلي
```bash
python -m http.server 8765
```
ثم افتح `http://localhost:8765` في المتصفح.

## إعداد قاعدة البيانات (Supabase)
1. افتح **SQL Editor** في مشروع Supabase الخاص بك.
2. نفّذ محتوى الملف [`supabase_schema.sql`](./supabase_schema.sql) لإنشاء جدول `pharmacy_daily_records` وسياسات الأمان.
