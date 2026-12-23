# تحديث لوحة المصابغ من الإكسل

`masabegh-sync.ps1` بيقرا أوراق Delta و LOTOS و aktsadia من ملف «تشكيلات مصابغ» (بدون ما يفتح الإكسل، قراءة بس)،
وبيبعتهن لكود جوجل تبع الجدول الخاص. كود جوجل بيختار الإذونات المفتوحة وبيكتبها بتبويب «لوحة_المصابغ» و«ملخص الإذونات».

- أول مرة: `powershell -ExecutionPolicy Bypass -File masabegh-sync.ps1 -Setup -Workbook "<مسار الملف>" -Url "<رابط /exec>"`
  بيطبع مفتاح، بينحط بسطر `SYNC_KEY` بكود جوجل، وبعدين نشر نسخة جديدة.
- كل مرة بعد تسجيل إذن: `powershell -ExecutionPolicy Bypass -File masabegh-sync.ps1`
- تجربة بدون إرسال: `-DryRun`
- كل تشغيل بينكتب بـ `masabegh-sync.log` جنب السكربت.

الإكسل هو الأصل: أي تعديل بيصير بالإكسل، والجدول بيتحدّث منه. التبويب الوحيد اللي بينعدّل بالإيد بجوجل هو «إذونات منتهية».

## تحديث لحالو
- `-IfChanged`: بيحدّث بس إذا الإكسل تغيّر من آخر تحديث ناجح، وبس إذا الملف مسكّر بالإكسل ومحفوظ من أكتر من 30 ثانية. إذا ما في شي جديد بيطلع بدون ما يكتب شي.
- `masabegh-sync-hidden.vbs` بيشغّل `-IfChanged` بدون نافذة، للمهمة المجدولة (كل 5 دقايق، بدون صلاحيات مدير):
  `schtasks /Create /SC MINUTE /MO 5 /TN "JOTEX masabegh sync" /TR "wscript.exe \"%USERPROFILE%\JOTEX-sync\masabegh-sync-hidden.vbs\"" /F`
