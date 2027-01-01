# How to build your OT asset register

A practical guide for your first register with this kit. [بالعربي في الأسفل ↓](#بالعربي)

## 1. Decide the scope

Start with one site and one workbook: `kit/OT_Asset_Inventory_EN.xlsx` or `kit/OT_Asset_Inventory_AR.xlsx`,
depending on the language you want for the Field Guide. Delete the example rows, then write the site name on the
**Summary** sheet. Leave the as-of date empty so the checks use today's date. The review period is 180 days; change it
there if your site uses another.

## 2. Zones

Look at the firewall interfaces and VLANs, or the network drawing, and write one row per segment on the **Zones** sheet.
You can do this before or after the first assets, but each asset needs a zone from this list:

| Field | Tip |
|---|---|
| Zone name | Short and stable, for example Control Systems or OT DMZ. Assets and conduits pick it from a list. CISA's Appendices B to D group zones by function (safety, control, monitoring, networking...), not by Purdue level. |
| Purdue level from / to | Most control zones cover L0 to L1. Supervisory zones are L2. The DMZ is L3.5. |
| SIS zone | Yes only for networks that hold safety instrumented systems. |
| Target security level | Optional. If you have done an IEC 62443-3-2 risk assessment, copy SL-T here. |

## 3. Assets: biggest risk first

Fill the **Asset Inventory** sheet in this order: controllers (PLC, RTU, DCS, SIS), engineering workstations, HMIs and SCADA
servers, firewalls and switches, historians and servers, then drives and instruments. A register with the 50 assets
that matter, complete and verified, is worth more than 500 half-empty rows.

**Asset ID:** never reuse an ID, even after an asset is retired. Mark retired assets as *Decommissioned* instead of
deleting them, and note in *Notes* when the data was wiped (OTCC 2-6-1-3).

**Role, manufacturer, model:** pick the role first; the Manufacturer list then shows only makers of that role, and
the Model list only that maker's models. You can still type a value that is not in the list.

**Completeness %** counts how many of CISA's 14 high-priority fields are filled and not "Unknown". Aim for 100% on
High criticality assets first.

**Security columns (purple):** Last Backup Date, Default Password Changed, Remote Access and Open Vulns feed checks
B2, P1, R1 and U1. They are not in CISA's table. Leave one empty until you track it: an empty cell raises no check,
except Last Backup Date when a backup is recorded.

**Owner:** the role that answers for the asset, usually in operations. Use roles, not names, if the file is shared.

## 4. Rating criticality

Ask: *if this asset stopped working or was misused, what is the worst that could happen?*

| Rating | Use it when |
|---|---|
| High | People or the environment could be harmed, or production or an essential service (water, power) would stop. All SIS controllers, engineering workstations and the firewalls between zones are usually High. |
| Medium | Production slows or operators lose visibility, but there is a workaround. |
| Low | Little effect on the process. |

Rate with the owner, then keep a record of the approval (OTCC 2-1-1-5 asks for an approved rating), for example in
*Notes* or your change management system.

## 5. Verify: walkdown and tools

- A **walkdown** with the list finds what network tools miss: serial devices, cellular modems, forgotten laptops,
  devices outside the monitored switches.
- **Passive monitoring** (or a [pcap2inventory](https://github.com/abbashuss95/pcap2inventory) capture) finds what the
  drawings miss: unknown devices, unexpected connections.
- Write the date in *Last Verified* for every row you checked, and how you found it in *Discovery Source*.

### Found a device nobody knows?

1. Don't unplug it alone: it may run part of the process.
2. Record what you can see: IP, MAC vendor, who it talks to. Add it with role *Other* and a note.
3. Ask operations and the network team. If nobody claims it, escalate to cybersecurity and keep the evidence.
4. Leave owner empty until someone takes it: check O1 keeps it visible.

## 6. Conduits

For each set of firewall rules between two zones, write one conduit: protocols and ports, **purpose**, and how it is
controlled (*Path*). A connection without a purpose is a connection nobody can defend (check K3). Write down remote
access paths honestly, including vendor modems: those are the ones attackers look for.

## 7. Use the results

- **Action list:** go through it with the owners. Fix, or record an approved exception with compensating controls.
- **Summary:** the key numbers and the count for each check, with its OTCC controls, are evidence for an audit.
  Keep the dated workbook with your evidence.
- **Viewer page:** open the workbook in `ot-asset-register.html` for the zone diagram, the OTCC evidence view and a
  PDF report.
- Verify every asset again within the review period (180 days unless you changed it on Summary), and after every
  project or major change.

## 8. Keep it safe

A complete register is a map of your site for an attacker too. Keep it in a location with restricted access and
backups (OTCC 2-1-1-3). Don't email it around or upload a real one to public places.

---

<div dir="rtl">

## بالعربي

### 1. حدد النطاق
ابدأ بموقع واحد وملف واحد: `kit/OT_Asset_Inventory_AR.xlsx` أو `kit/OT_Asset_Inventory_EN.xlsx` حسب اللغة اللي تبيها لورقة الشرح. امسح صفوف المثال، واكتب اسم الموقع في ورقة **Summary**، واترك التاريخ فاضي عشان يحسب على تاريخ اليوم. فترة المراجعة 180 يوم، وتقدر تغيّرها هناك.

### 2. المناطق
شوف منافذ جدار الحماية والـ VLANs أو مخطط الشبكة، واكتب صف لكل قطاع في ورقة **Zones** باسم ثابت مثل Control Systems أو OT DMZ، لأن كل جهاز وكل اتصال يختار منطقته من هالقائمة. أغلب مناطق التحكم تغطي L0 إلى L1، ومناطق الإشراف L2، ومنطقة DMZ هي L3.5. اكتب Yes في SIS zone بس لشبكات أنظمة السلامة.

### 3. الأصول: الأخطر أولاً
ابدأ بالمتحكمات (PLC و RTU و DCS و SIS)، ثم محطات الهندسة، ثم الشاشات وخوادم SCADA، ثم جدران الحماية والمبدّلات، ثم الخوادم، وأخيراً محولات التردد والأجهزة الميدانية. سجل فيه 50 أصلاً مهماً مكتملة ومُتحقق منها أفضل من 500 صف نصفها فارغ.

في ورقة **Asset Inventory** اختر النوع أول، وبعدها تطلع لك بس الشركات اللي تسوي هالنوع، وبعدها بس موديلاتها. ونسبة الاكتمال تحسب كم حقل من الـ 14 عالية الأولوية متعبي ومو Unknown، فخل الأجهزة عالية الأهمية توصل 100% أول.

الأعمدة البنفسجية (Last Backup Date و Default Password Changed و Remote Access و Open Vulns) مو من جدول CISA، وتغذي الفحوصات B2 و P1 و R1 و U1. خلها فاضية لين تبدأ تتابعها، لأن الخانة الفاضية ما تطلّع فحص إلا تاريخ آخر نسخة إذا فيه نسخة مسجلة.

لا تكرر رقم الأصل أبداً، حتى بعد إخراجه من الخدمة. غيّر حالته إلى Decommissioned بدل حذفه، واكتب في الملاحظات متى مُسحت بياناته (OTCC 2-6-1-3).

### 4. تحديد درجة الحساسية
اسأل: لو هذا الجهاز توقف أو أُسيء استخدامه، وش أسوأ شيء ممكن يصير؟

- **عالية:** ممكن يتضرر أشخاص أو البيئة، أو يوقف الإنتاج أو خدمة أساسية. متحكمات السلامة ومحطات الهندسة وجدران الحماية بين المناطق غالباً عالية.
- **متوسطة:** يبطئ الإنتاج أو يفقد المشغّل الرؤية، لكن فيه بديل مؤقت.
- **منخفضة:** تأثيره بسيط على العملية.

حددها مع المالك ووثّق الاعتماد (OTCC 2-1-1-5)، مثلاً في الملاحظات أو في نظام إدارة التغيير عندكم.

### 5. التحقق: الجولة الميدانية والأدوات
الجولة الميدانية تلقى اللي ما تشوفه أدوات الشبكة (أجهزة تسلسلية، مودمات خلوية، لابتوبات منسية)، والمراقبة السلبية أو pcap2inventory تلقى اللي ما تبينه المخططات. اكتب التاريخ في Last Verified وطريقة الاكتشاف في Discovery Source لكل صف.

**لقيت جهاز ما أحد يعرفه؟** لا تفصله لحالك لأنه ممكن يشغّل جزءاً من العملية. سجّل اللي تشوفه (IP والشركة المصنعة ومن يكلّم)، وأضفه بنوع Other مع ملاحظة، واسأل التشغيل والشبكة، وإذا ما أحد ادّعاه صعّده للأمن السيبراني واحتفظ بالأدلة.

### 6. الاتصالات
لكل مجموعة قواعد في جدار الحماية بين منطقتين اكتب اتصالاً واحداً مع البروتوكولات والغرض وطريقة التحكم. الاتصال بدون غرض ما أحد يقدر يدافع عنه (الفحص K3). واكتب مسارات الوصول عن بعد بصراحة، ومنها مودمات المورّدين.

### 7. استخدم النتائج
راجع **قائمة العمل** مع الملّاك، وصلّح أو وثّق استثناء معتمد مع ضوابط بديلة. أرقام ورقة **Summary** وعدد كل فحص مع ضوابط OTCC حقته أدلة للتدقيق. وافتح الملف في صفحة العرض للمخطط وأدلة OTCC وتقرير PDF. وارجع تحقق من كل جهاز خلال فترة المراجعة (180 يوم) وبعد كل مشروع أو تغيير كبير.

### 8. احمِ السجل
السجل المكتمل خريطة لموقعك للمهاجم أيضاً، فاحفظه في مكان صلاحياته محدودة وله نسخ احتياطية (OTCC 2-1-1-3)، ولا ترسله بالإيميل لكل أحد.

</div>
