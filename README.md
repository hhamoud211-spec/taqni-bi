**[English guide](README.en.md)** | العربية

<div dir="rtl">

# Taqni BI
يحوّل ملف الإكسل إلى تقرير Power BI جاهز، ويتأكد من كل رقم فيه. ما تحتاج تعرف Power BI ولا تكتب كود.

![تقرير بناه الوكيل من ملف إكسل، ببيانات وهمية](docs/report.jpg)

*تقرير بناه الوكيل من ملف إكسل. البيانات وهمية.*

## وش يسوي؟
- **يفحص ملفك:** يلقى الصفوف المكررة والخانات الفاضية والتواريخ المخلوطة، ويسألك قبل ما يغيّر شي يأثر على الأرقام.
- **يبني التقرير:** الجداول والحسابات وصفحة رسوم، بالعربي أو الإنجليزي.
- **يتأكد من الأرقام:** يحسب كل رقم من ملفك مباشرة، ويقارنه برقم Power BI.
- **يشرح ويعدّل:** افتح أي تقرير عندك واسأله عنه، أو اطلب منه حساب جديد.

## وش تحتاج؟
- جهاز ويندوز.
- [Power BI Desktop](https://aka.ms/pbidesktopstore)، مجاني.
- [برنامج Claude للكمبيوتر](https://claude.com/download)، وتسجّل دخولك فيه.

## التركيب
1. [نزّل ملف Taqni-BI.mcpb](https://github.com/hhamoud211-spec/taqni-bi/raw/main/download/Taqni-BI.mcpb).
2. افتح برنامج Claude، وادخل **Settings** ثم **Extensions**. إذا ما لقيتها، ادخل **Desktop app** واضغط **Manage** جنب Extensions.
3. اضغط **Advanced settings** ثم **Install extension**، واختر الملف واضغط **Install**. يطلع لك تنبيه أحمر إن Anthropic ما تحققت من المطوّر، فركّب الملف بس إذا تثق بالمكان اللي نزّلته منه.
4. افتح محادثة جديدة واكتب: **أبي تقرير Power BI من ملف المبيعات اللي في التحميلات**.

أول مرة يفتح فيها Power BI، يطلب موافقتك على [شروط مايكروسوفت](https://github.com/microsoft/powerbi-modeling-mcp/blob/main/EULA.txt)، وبعدها ينزّل أداتها المجانية لحاله.

## بياناتك
- ملف الإكسل يبقى على جهازك، والوكيل ما يغيّر فيه شي.
- أسماء الأعمدة والملخصات والنتائج وأمثلة من القيم توصل لـ Claude عشان يفهم الملف.
- يحاول يكتشف الجوالات والإيميلات وأرقام الهوية وأسماء الأشخاص ويخفيها. هذا الاكتشاف مو مضمون 100%، فلا تستخدمه على بيانات سرية قبل ما تاخذ موافقة جهة عملك.
- أداة مايكروسوفت ممكن ترسل لها بيانات استخدام.

## حدود النسخة الأولى
- صفحة وحدة في كل تقرير، وإلى 5 رسوم.
- ملفات `.xlsx` و`.csv` فقط، إلى 200 ميجا.
- التاريخ الهجري غير مدعوم.
- إذا نقلت ملف الإكسل من مكانه، يحتاج التقرير مسار الملف الجديد.

</div>

---

**English:** [full guide](README.en.md), [download](https://github.com/hhamoud211-spec/taqni-bi/raw/main/download/Taqni-BI.mcpb). A Claude Desktop extension that turns an Excel or CSV file into a Power BI report and compares every number with the file. Built with Claude, and with Microsoft's [Power BI Authoring MCP server](https://github.com/microsoft/powerbi-modeling-mcp), which is downloaded from npm after you accept its terms. Independent project, not made or endorsed by Microsoft or Anthropic. MIT license.

Build: `npm install && npm run build`. Test: `npm test`.
