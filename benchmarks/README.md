# Benchmarks — مراجع مخططات الخبرة (قراءة فقط)

هذا المجلد يحفظ نماذج حقيقية مكتملة (DWG + Word) من أرشيف المكتب `D:\arch` ومن مجلدات منجزة على سطح المكتب، **منسوخة دون أي تعديل على الأصل**، ومستخرَج منها الخصائص الدقيقة والقواعد التي يستعملها `cadplan.py` و`report.py`.

## النماذج المختارة

| المعرّف | الحالة | النموذج | ملاحظات |
|---|---|---|---|
| `C1_koussa_single_no_red` | عقار مفرد بدون حدود مسح حمراء | 6765-KOUSSA SALEH | Preferred Koussa Saleh model; has blue old-number table/fraction 03 / 6009 |
| `C2_harrag_red_survey` | عقار بحدود مسح عام حمراء داخل الإطار | 6540-HARRAG MED TAYEB | red survey legend + red ConstantWidth 0.5/0.6; old number 05/1877 in Word |
| `C3_haddad_multi_group` | سكن على مجموعتين ملكيتين | 3203-HADDAD BOUBAKER | groups 01 + 12, section 97; multi-row table + legal from 2 groups; road national 28 |
| `C4_mellizi_old_numbered_rural` | قطعة أرض ريفية بترقيم قديم ومطابقة | 4032-MELLIZI ABDELKADER | 1.08 ha, scale 1/4000, old blue fractions 26/28 + old-plan legend, 4 old sheets |
| `C5_gomri_old_unnumbered` | ترقيم قديم بدون ترقيم (عرش) | 6009-GOMRI SAID | «يقع ضمن قطعة بدون ترقيم (عرش) على المخطط القديم لإقليم سكرين» |
| `C6_hechaichi_diagonal` | عقار مائل/قطري | 5580-HECHAICHI MOURAD | boundaries NE/NW/SE/SW, مسكن 225 m², group 29/section 20 |
| `C7_beyahia_wadi_angle` | مجاور لواد وطريق، مسكن في طور الإنجاز | 6710-BENYAHIA NOUREDDINE | واد + طريق + ANGLE hatch + red survey «حدود مسح الاراضي» |
| `C8_benadja_single_clean` | مفرد نظيف (مرجع إضافي) | 6734-BEN AIDJA OUALID | مسكن في طور الإنجاز (ANGLE), no old numbering, no red survey |

المصادر الأصلية مذكورة في `INDEX.json` (`source_dwg`, `source_docx`) وكل نسخة في `models/<id>/plan.dwg` + `report.docx`.

## الملفات

- `INDEX.json` — بيان النماذج + الخصائص (`traits`).
- `models/<id>/plan.dwg` و`report.docx` — نسخ قراءة فقط للمرجع (بدون تعديل).
- `exports/<id>.png` + `.pdf` — تصدير كامل للوحة A3 عبر `accoreconsole` (`_.-PLOT` → DWG To PDF A3، ثم PyMuPDF 150 dpi).
- `json/<id>_dwg.json` — استخراج COM الكامل (كل العناصر، النقاط، النصوص، التهشير، الطبقات…).
- `json/<id>_model.json` — بطاقة مرجعية مختصرة: الطبقات المستعملة وألوانها، توزيع `ConstantWidth` (بما فيها الحمراء 0.5/0.6 والحد الأخضر 0.7)، ارتفاعات/ألوان/زوايا/`AttachmentPoint` للنصوص، أنماط التهشير و`PatternScale`، مسافات الخرطوشة (التسمية ↔ القيمة)، حدود صور Raster، مفتاح الرسم، نصوص الجدول، وبنية Word.
- `json/<id>_word.json` — بنية فقرات `pv.docx` (runs، bold/underline، الأحجام، الجداول، الرؤوس/التذييل، الفقرات المكتشفة: التعيين، الحدود، الطبيعة القانونية، الترقيم القديم).
- `tools/scan_dwg.py` — استخراج COM للـ DWG (قراءة فقط).
- `tools/scan_docx.py` — استخراج بنية Word.
- `tools/export_benchmarks.py` / `plot_one.py` — تصدير PNG/PDF.
- `tools/enrich_models.py` — بناء بطاقات `json/*_model.json` + `INDEX.json`.
- `tools/build_lessons.py` — توليد `data/plan_lessons.json` متعدد الحالات.
- `tools/verify_benchmarks.py` — فحص وجود الملفات واكتمال الحقول.
- `tools/run_generation_tests.py` — توليد اختبارات التراجع (بلعايب فريد + كوسة صالح).
- `VISUAL_CHECK.md` — قائمة الفحص البصري للنماذج والمخرجات.

## اختيار النموذج الأقرب

`cadplan.select_closest_model(F)` يطابق حقول النموذج الجديد (عدد المجموعات، الترقيم القديم/بدون ترقيم/مطابقة، الحدود القطرية، واد/طريق، مسكن في طور الإنجاز، ريفي/مساحة، بسيط) مع `traits` كل حالة، يختار الأقرب ويستعمل أنماطه (مفتاح التسميات، `PatternScale` للتهشير…) ويسجل `F['_model_case']` ورسالة `cadplan closest model: <id> (score …)`.

## خطوط حمراء لا تُكسر

- `locate.py`: يبقى البحث الاحتياطي على كامل البلدية دائماً، والتوقف المبكر فقط عند `score >= 0.55`.
- `app.fmt_area` / `ui.fmtArea`: `floor(x + 0.5):.2f` (407.74 → 408.00).
- `ui.normalizeBoundaryMap`: القطري `NW/NE/SE/SW` فقط عند غياب الجهات الأصلية ووجود 3 قطرية فأكثر؛ وإلا توحيد إلى `N/S/E/W`.
- `templates/sheet_base.dwg` و`build_sheet.py`: لا يُعاد بناؤهما هنا (القالب الأصلي لم يُمسّ).
- ملفات النماذج الأصلية في `D:\arch` لم تُعدّل (المجلد `benchmarks` نسخ فقط).
