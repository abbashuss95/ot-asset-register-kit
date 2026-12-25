# How to build your OT asset register

A practical guide for your first register with this kit. [بالعربي في الأسفل ↓](#بالعربي)

## 1. Decide the scope

Start with one site. Write its name on the **Start** sheet and the OTCC facility level if you know it (1 is the most
critical). Leave the as-of date empty so the checks use today's date.

## 2. Zones before assets

Look at the firewall interfaces and VLANs, or the network drawing, and write one row per segment on the **Zones** sheet:

| Field | Tip |
|---|---|
| Zone ID | Short and stable: Z1, Z2... Assets and conduits refer to it. |
| Purdue level from / to | Most control zones cover 0 to 1. Supervisory zones are 2. The DMZ is 3.5. |
| SIS zone | Yes only for networks that hold safety instrumented systems. |
| Target security level | Optional. If you have done an IEC 62443-3-2 risk assessment, copy SL-T here. |

## 3. Assets: biggest risk first

Fill the **Assets** sheet in this order: controllers (PLC, RTU, DCS, SIS), engineering workstations, HMIs and SCADA
servers, firewalls and switches, historians and servers, then drives and instruments. A register with the 50 assets
that matter, complete and verified, is worth more than 500 half-empty rows.

**Asset ID:** never reuse an ID, even after an asset is retired. Mark retired assets as *Decommissioned* instead of
deleting them, and note in *Notes* when the data was wiped (OTCC 2-6-1-3).

**Owner:** the role that answers for the asset, usually in operations. Use roles, not names, if the file is shared.

## 4. Rating criticality

Ask: *if this asset stopped working or was misused, what is the worst that could happen?*

| Rating | Use it when |
|---|---|
| High | People or the environment could be harmed, or production or an essential service (water, power) would stop. All SIS controllers, engineering workstations and the firewalls between zones are usually High. |
| Medium | Production slows or operators lose visibility, but there is a workaround. |
| Low | Little effect on the process. |

Rate with the owner, then record the approval in the **Change log** (OTCC 2-1-1-5 asks for an approved rating).

## 5. Verify: walkdown and tools

- A **walkdown** with the list finds what network tools miss: serial devices, cellular modems, forgotten laptops,
  devices outside the monitored switches.
- **Passive monitoring** (or a [pcap2inventory](https://github.com/abbashuss95/pcap2inventory) capture) finds what the
  drawings miss: unknown devices, unexpected connections.
- Write today's date in *Last verified* for every row you checked, and the source in *Data source*.

### Found a device nobody knows?

1. Don't unplug it alone: it may run part of the process.
2. Record what you can see: IP, MAC vendor, who it talks to. Add it with type *Other* and a note.
3. Ask operations and the network team. If nobody claims it, escalate to cybersecurity and keep the evidence.
4. Leave owner empty until someone takes it: check O1 keeps it visible.

## 6. Conduits

For each set of firewall rules between two zones, write one conduit: protocols and ports, **purpose**, and how it is
controlled (*Path*). A connection without a purpose is a connection nobody can defend (check K3). Write down remote
access paths honestly, including vendor modems: those are the ones attackers look for.

## 7. Use the results

- **Action list:** go through it with the owners. Fix, or record an approved exception with compensating controls.
- **OTCC sheet:** the indicators are evidence for an audit. Keep the dated workbook with your evidence.
- **Viewer page:** open the workbook in `ot-asset-register.html` for the zone diagram and a PDF report.
- Repeat the review at least every year (the review period on Start), and after every project or major change.

## 8. Keep it safe

A complete register is a map of your site for an attacker too. Keep it in a location with restricted access and
backups (OTCC 2-1-1-3). Don't email it around or upload a real one to public places.

---

<div dir="rtl">

## بالعربي

### 1. حدد النطاق
ابدأ بموقع واحد، واكتب اسمه في ورقة **Start** ومستوى المنشأة في OTCC إذا تعرفه (1 هو الأعلى حساسية). اترك التاريخ فارغاً ليستخدم تاريخ اليوم.

### 2. المناطق قبل الأصول
شوف منافذ جدار الحماية والـ VLANs أو مخطط الشبكة، واكتب صفاً لكل قطاع في ورقة **Zones**. أغلب مناطق التحكم تغطي المستويات 0 إلى 1، ومناطق الإشراف مستوى 2، ومنطقة DMZ مستوى 3.5. اكتب Yes في SIS zone فقط لشبكات أنظمة السلامة.

### 3. الأصول: الأخطر أولاً
ابدأ بالمتحكمات (PLC و RTU و DCS و SIS)، ثم محطات الهندسة، ثم الشاشات وخوادم SCADA، ثم جدران الحماية والمبدّلات، ثم الخوادم، وأخيراً محولات التردد والأجهزة الميدانية. سجل فيه 50 أصلاً مهماً مكتملة ومُتحقق منها أفضل من 500 صف نصفها فارغ.

لا تكرر رقم الأصل أبداً، حتى بعد إخراجه من الخدمة. غيّر حالته إلى Decommissioned بدل حذفه، واكتب في الملاحظات متى مُسحت بياناته (OTCC 2-6-1-3).

### 4. تحديد درجة الحساسية
اسأل: لو هذا الجهاز توقف أو أُسيء استخدامه، وش أسوأ شيء ممكن يصير؟

- **عالية:** ممكن يتضرر أشخاص أو البيئة، أو يوقف الإنتاج أو خدمة أساسية. متحكمات السلامة ومحطات الهندسة وجدران الحماية بين المناطق غالباً عالية.
- **متوسطة:** يبطئ الإنتاج أو يفقد المشغّل الرؤية، لكن فيه بديل مؤقت.
- **منخفضة:** تأثيره بسيط على العملية.

حددها مع المالك ووثّق الاعتماد في **سجل التغييرات** (OTCC 2-1-1-5).

### 5. التحقق: الجولة الميدانية والأدوات
الجولة الميدانية تلقى اللي ما تشوفه أدوات الشبكة (أجهزة تسلسلية، مودمات خلوية، لابتوبات منسية)، والمراقبة السلبية أو pcap2inventory تلقى اللي ما تبينه المخططات. اكتب تاريخ اليوم في تاريخ آخر تحقق ومصدر البيانات لكل صف.

**لقيت جهاز ما أحد يعرفه؟** لا تفصله لحالك لأنه ممكن يشغّل جزءاً من العملية. سجّل اللي تشوفه (IP والشركة المصنعة ومن يكلّم)، وأضفه بنوع Other مع ملاحظة، واسأل التشغيل والشبكة، وإذا ما أحد ادّعاه صعّده للأمن السيبراني واحتفظ بالأدلة.

### 6. الاتصالات
لكل مجموعة قواعد في جدار الحماية بين منطقتين اكتب اتصالاً واحداً مع البروتوكولات والغرض وطريقة التحكم. الاتصال بدون غرض ما أحد يقدر يدافع عنه (الفحص K3). واكتب مسارات الوصول عن بعد بصراحة، ومنها مودمات المورّدين.

### 7. استخدم النتائج
راجع **قائمة العمل** مع الملّاك، وصلّح أو وثّق استثناءً معتمداً مع ضوابط بديلة. مؤشرات ورقة **OTCC** أدلة للتدقيق. وافتح الملف في صفحة العرض للمخطط وتقرير PDF. كرر المراجعة كل سنة على الأقل وبعد كل مشروع أو تغيير كبير.

### 8. احمِ السجل
السجل المكتمل خريطة لموقعك للمهاجم أيضاً، فاحفظه في مكان صلاحياته محدودة وله نسخ احتياطية (OTCC 2-1-1-3)، ولا ترسله بالإيميل لكل أحد.

</div>
