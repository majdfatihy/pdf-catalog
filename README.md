# كتالوجات الماكينات والمعدات

الموقع يقرأ ملف `catalogs.xlsx` مباشرة في المتصفح. لا يوجد بناء للبيانات ولا حاجة إلى CSV أو JSON مولّد.

## تحديث المنتجات
1. افتح `catalogs.xlsx` وعدّل المنتجات في ورقة البيانات الأولى.
2. لإضافة منتج أضف صفًا جديدًا، ولإخفائه اجعل `Status` = `OFF`.
3. في ورقة `Settings` ضع رقم واتساب الدولي في صف المفتاح `WhatsApp_Number` دون + أو مسافات.
4. ارفع ملف `catalogs.xlsx` إلى جذر المستودع واختر Replace. الموقع يقرأ النسخة الجديدة مباشرة بعد تحديث GitHub Pages.

## الأعمدة
`ID`, `Slug`, `Title`, `Description`, `Categories`, `Price`, `Currency`, `Old_Price`, `Cover_Image`, `Page1_URL` إلى `Page5_URL`, `Preview_Pages`, `Telegram_URL`, `SEO_Title`, `SEO_Description`, `Keywords`, `Sort_Order`, `Status`.

التصنيفات المتعددة تفصل بعلامة `|`. يعرض الموقع 12 كارتًا ثم يتيح عرض المزيد، والبحث يشمل كل الصفوف المحملة من Excel.

الموقع: https://majdfatihy.github.io/pdf-catalog/
