# مساعد الخبرة العقارية — Expertise Helper

تطبيق محلي (Python + خادم ويب 8766 + AutoCAD/Covadis COM) لتوليد تقرير Word ومخطط A3
للخبرات العقارية انطلاقاً من مجلد العقار (مخطط الرفع، صورة Google، وثيقة الهوية).

## المكونات

- `app.py` — خادم HTTP على المنفذ `8766` وواجهة التوليد والبحث.
- `cadplan.py` — رسم مخطط A3 في AutoCAD (بلوكات، مرجع Google، قصاصة المسح، جدول المجموعات).
- `report.py` — تعبئة قالب Word (التقرير، التعيين، الحدود، الوثائق).
- `core.py` — قراءة قاعدة المسح MDB وملفات KML والبحث العقاري.
- `locate.py` — تحديد موقع صورة Google ومطابقتها مع مخطط المسح.
- `oldplan.py` — قراءة الرقم القديم من المخططات القديمة المطابقة.
- `indexer.py` — فهرسة أرشيف الخبرات.
- `build_sheet.py` — إعادة بناء قالب المخطط من نموذج مرجعي.
- `ui.html` — واجهة المستخدم.
- `templates/sheet_base.dwg` — قالب ورقة A3.
- `data/plan_lessons.json` — قواعد التنسيق المستخلصة من نماذج المكتب.
- `data/communes.json` — قائمة البلديات.

## التشغيل (Windows)

1. يتطلب Python 3 مع المكتبات في `requirements.txt` (PyMuPDF, Pillow, pywin32, opencv-python, numpy, shapely, python-docx).
2. يتطلب AutoCAD و Covadis مثبتين لاستعمال COM في توليد المخطط.
3. من داخل المجلد: `start.bat` أو `.venv\Scripts\pythonw.exe app.py` ثم افتح `http://127.0.0.1:8766/`.

## إعدادات محلية

- `DEEPSEEK_API_KEY` يُقرأ من `~/AppData/Local/hermes/.env` (غير محفوظ في المستودع).
- مسارات قاعدة المسح و KML والأرشيف تُضبط في `core.py` (`ARCH`) و `locate.py` و `oldplan.py`.

## ملاحظة

هذا المستودع خاص (Private) لأنه يحتوي منطق عمل المكتب ومسارات محلية؛ ملفات البيانات
والمخازن المؤقتة ووثائق العملاء مستثناة عبر `.gitignore`.
