# وثيقة التصميم البرمجي — متجر النخبة الإلكتروني

## 1. المعمارية
- Frontend: HTML/CSS/JavaScript داخل Google Apps Script.
- Backend: Google Apps Script.
- Database: Google Sheets.
- Media: Google Drive.
- الدفع: غير مشمول؛ إتمام الاتفاق عبر واتساب.

## 2. مخطط البيانات
- Products: id, name, category, description, price, offer_price, is_offer, stock, images, active, created_at, updated_at.
- Customers: phone, name, password_hash, salt, address, favorites, created_at, updated_at.
- Orders: order_id, date, customer_phone, customer_name, address, items_json, items_summary, subtotal, total, currency, status, admin_note.
- Settings: key, value.

## 3. قواعد العمل
- السعر المرجعي بالدولار، والتحويل إلى الليرة في العرض باستخدام exchange_rate.
- الخادم يعيد حساب الأسعار ويتحقق من المخزون وقت إنشاء الطلب، ولا يثق بالسعر القادم من المتصفح.
- LockService يحيط بتسجيل الطلب وتحديث المخزون.
- عند إلغاء طلب غير ملغى تعاد كمياته للمخزون. لا يسمح بإعادة فتح الطلب الملغى تلقائياً.
- صور المنتجات تخزن في مجلد Store_Images_Assets وتُعرض عبر رابط مشاركة.
- جلسات العميل والمدير مؤقتة عبر CacheService.

## 4. المصادقة والأمان
- كلمات المرور مملحة ومكررة التجزئة باستخدام SHA-256 لتقليل قابلية التخمين مقارنة بتجزئة واحدة.
- هذه ليست خوارزمية كلمات مرور معيارية بطيئة مثل Argon2id أو bcrypt؛ لذلك يلزم backend متخصص ومراجعة أمنية قبل الاستخدام عالي الحساسية.
- لا تُرسل كلمة مرور المدير إلى واجهة المتجر.
- لا تُضمّن بيانات اعتماد أو مفاتيح سرية في ملفات HTML.

## 5. حدود المنتج
لا تتضمن النسخة بوابة دفع، أو تكامل شركة شحن، أو حساب ضريبة، أو فواتير ضريبية، أو رسائل SMS. تقارير PDF تُنشأ على الخادم وتُفتح في عارض PDF بالمتصفح، وقد يعتمد ظهور الصور على اتصال الإنترنت وسياسة مشاركة ملفات Drive. واجهة المتجر تعرض دفعة أولى من المنتجات وتحمل المزيد عند الطلب، وتحدّث بيانات الكتالوج دوريًا بفاصل أخف عند بقاء الصفحة مرئية.
