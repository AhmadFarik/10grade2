// ===== إعدادات =====
const SHEET_NAME = 'responses';
const TEACHER_KEY = 'غيّر-هذه-الكلمة';

// يجب أن تطابق أسئلة exit-card.html تماماً (النص والخيارات والإجابة والتغذية الراجعة)
const QUESTIONS = [
  { text: 'cos θ يساوي ؟ (الوتر 13، المجاور 12)', choices: ['12/13', '5/13', '12/5', '13/12'], answer: 0,
    feedback: ['أحسنت، cos θ = المجاور ÷ الوتر = 12 ÷ 13.', 'هذا الكسر يمثل sin θ، لأن 5 هو المقابل. cos θ يعتمد على المجاور وهو 12.', 'قلبت الكسر وجعلت المجاور في البسط. الوتر دائماً في المقام.', 'كتبت مقلوب cos θ. الوتر يكون في المقام، والمجاور في البسط.'] },
  { text: 'إذا عرفت tan θ وأردت قياس الزاوية θ، فأي عملية تستخدم؟', choices: ['tan⁻¹ على الآلة الحاسبة', 'جمع الضلعين', 'قسمة الوتر على 2', 'الجذر التربيعي فقط'], answer: 0,
    feedback: ['أحسنت، نستخدم الدالة العكسية tan⁻¹ (shift ثم tan).', 'جمع الضلعين لا يعطي زاوية. الزاوية تُحسب بالدالة العكسية.', 'قسمة الوتر على 2 لا تعطي الزاوية. نحتاج الدالة العكسية tan⁻¹.', 'الجذر التربيعي لا يعيد الزاوية من قيمة الظل. استخدم tan⁻¹.'] },
  { text: 'sin θ يساوي ؟ (المقابل 5، الوتر 13)', choices: ['5/13', '12/13', '5/12', '13/5'], answer: 0,
    feedback: ['أحسنت، sin θ = المقابل ÷ الوتر = 5 ÷ 13.', 'هذا cos θ. sin θ يعتمد على المقابل وهو 5، وليس على المجاور.', 'هذا tan θ، لأن 12 هو المجاور، والمطلوب الجيب.', 'قلبت الكسر. الوتر يكون في المقام.'] },
  { text: 'إذا كان sin θ = 0.5 فإن θ تساوي:', choices: ['30°', '45°', '60°', '90°'], answer: 0,
    feedback: ['أحسنت، sin 30° = 0.5، لذلك θ = sin⁻¹(0.5) = 30°.', 'sin 45° ≈ 0.707، وليس 0.5.', 'sin 60° ≈ 0.866، وليس 0.5.', 'sin 90° = 1، وليس 0.5.'] },
  { text: 'منحدر طوله 12 م يرتفع عن الأرض 1.5 م. زاوية ميله مع الأرض تقريباً:', choices: ['7.2°', '12.9°', '30°', '45°'], answer: 0,
    feedback: ['أحسنت، sin θ = 1.5 ÷ 12 = 0.125، فتكون θ ≈ 7.2°.', 'هذه الزاوية جيبها نحو 0.22، وليس 0.125. تأكد من استخدام sin⁻¹ بعد القسمة.', '30° جيبها 0.5، وهو أكبر بكثير من 0.125 لمنحدر بهذا الشكل.', '45° جيبها نحو 0.707، وهذا ميل شديد جداً لا يناسب المنحدر.'] }
];

const RATE_LABELS = ['تعريف النسب', 'حساب النسب', 'الآلة الحاسبة'];

// ترتيب الأعمدة في ورقة responses:
// A: الوقت | B..F: q1..q5 | G..I: r1..r3
const HEADERS = ['الوقت', 'q1', 'q2', 'q3', 'q4', 'q5', 'r1', 'r2', 'r3'];

// ===== استقبال البطاقات =====
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const sh = getSheet_();
  sh.appendRow([new Date(), d.q1, d.q2, d.q3, d.q4, d.q5, d.r1, d.r2, d.r3]);
  return ContentService.createTextOutput('ok');
}

function getSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
  }
  return sh;
}

function readRows_() {
  const sh = getSheet_();
  const data = sh.getDataRange().getValues();
  return data.slice(1).filter(r => r.slice(1, 6).some(v => v !== ''));
}

// ===== لوحة المعلم: بطاقة واحدة في كل مرة، بلا أسماء =====
function doGet(e) {
  if (!e.parameter.key || e.parameter.key !== TEACHER_KEY) {
    return HtmlService.createHtmlOutput('<p dir="rtl">غير مصرح.</p>');
  }
  const rows = readRows_();
  return HtmlService.createHtmlOutput(buildDashboard_(rows)).setTitle('بطاقات الخروج');
}

function buildDashboard_(rows) {
  const cards = rows.map((r, idx) => {
    const time = r[0] instanceof Date
      ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
      : '';
    const items = QUESTIONS.map((q, qi) => {
      const v = Number(r[1 + qi]);
      const valid = !isNaN(v) && q.choices[v] !== undefined;
      const ok = valid && v === q.answer;
      return {
        q: q.text,
        chosen: valid ? q.choices[v] : '—',
        correct: q.choices[q.answer],
        ok: ok,
        feedback: ok ? 'إجابة صحيحة.' : (valid ? q.feedback[v] : 'لم تُختر إجابة.')
      };
    });
    const ratings = RATE_LABELS.map((label, i) => ({ label: label, value: Number(r[6 + i]) }));
    return {
      n: idx + 1,
      time: time,
      items: items,
      ratings: ratings,
      errors: items.filter(x => !x.ok).length
    };
  });

  // تحويل آمن للبيانات قبل وضعها في الصفحة
  const payload = JSON.stringify(cards)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026');

  return DASHBOARD_TEMPLATE.replace('__DATA__', payload);
}

const DASHBOARD_TEMPLATE = `<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>بطاقات الخروج</title>
<link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;700;800&display=swap" rel="stylesheet">
<style>
  :root { --navy:#6d1a2a; --blue:#1f56a3; --orange:#c0392b; --green:#1f56a3; --bad:#c0392b; --line:#d9d9d9; }
  * { box-sizing:border-box; }
  body { margin:0; background:#f5f5f5; font-family:"Cairo",Tahoma,sans-serif; color:#111111; font-size:16px; line-height:1.75; }
  .wrap { max-width:760px; margin:0 auto; padding:14px 12px 40px; }
  h1 { color:var(--navy); font-size:22px; margin:6px 0 4px; }
  .sub { color:#4a4a4a; margin:0 0 10px; font-size:14px; }
  .toolbar { position:sticky; top:0; z-index:3; display:flex; justify-content:space-between; align-items:center; gap:10px; flex-wrap:wrap; background:#fff; border:1px solid var(--line); border-radius:12px; padding:10px 12px; }
  .toolbar label { font-weight:700; color:var(--navy); font-size:14px; }
  .nav { display:flex; gap:8px; align-items:center; }
  .nav button { font:inherit; font-weight:800; min-width:96px; min-height:44px; padding:8px 14px; border-radius:10px; border:1.5px solid var(--navy); background:#fff; color:var(--navy); cursor:pointer; }
  .nav button:disabled { opacity:.35; cursor:default; }
  #counter { font-weight:800; color:var(--navy); min-width:64px; text-align:center; direction:ltr; }
  .card { background:#ffffff; border:1px solid #d6d6d6; border-radius:14px; overflow:hidden; margin-top:12px; box-shadow:0 6px 18px rgba(60,50,20,.1); }
  .top { display:flex; justify-content:space-between; align-items:center; gap:8px; flex-wrap:wrap; background:var(--blue); color:#fff; padding:10px 14px; font-weight:800; }
  .badge { padding:2px 12px; border-radius:999px; background:#fff; font-size:14px; }
  .badge.bad { color:var(--bad); }
  .badge.ok { color:var(--green); }
  .q { padding:12px 14px; border-bottom:1px dashed var(--line); }
  .qt { font-weight:800; color:var(--navy); margin-bottom:4px; }
  .row { font-size:15px; margin:2px 0; }
  .row.ok { color:var(--green); }
  .row.bad { color:var(--bad); }
  .fb { margin-top:8px; padding:9px 12px; border-radius:10px; font-weight:700; font-size:15px; }
  .fb.ok { background:#e6eef9; color:var(--green); }
  .fb.bad { background:#fbe9e7; color:var(--bad); }
  .rat { padding:12px 14px; }
  .empty { background:#fff; border-radius:12px; padding:20px; text-align:center; margin-top:12px; }
  .hint { color:#4a4a4a; font-size:13px; margin-top:6px; }
  @media (max-width:480px) {
    .nav button { min-width:84px; }
    h1 { font-size:20px; }
  }
</style>
</head>
<body>
<div class="wrap">
  <h1>بطاقات الخروج</h1>
  <p class="sub">عدد البطاقات: <span id="total"></span> · تظهر البطاقات بلا أسماء.</p>

  <div class="toolbar">
    <label><input type="checkbox" id="onlyErr"> البطاقات التي فيها أخطاء فقط</label>
    <div class="nav">
      <button id="next" type="button">التالية</button>
      <span id="counter"></span>
      <button id="prev" type="button">السابقة</button>
    </div>
  </div>
  <div class="hint">على الحاسوب يمكنك استخدام مفاتيح الأسهم للتنقل.</div>

  <div id="view"></div>
</div>

<script>
var CARDS = __DATA__;
var list = CARDS;
var idx = 0;

function esc(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}

function render() {
  var root = document.getElementById('view');
  var counter = document.getElementById('counter');
  document.getElementById('total').textContent = CARDS.length;
  if (!list.length) {
    root.innerHTML = '<div class="empty">لا توجد بطاقات لعرضها.</div>';
    counter.textContent = '0 / 0';
    document.getElementById('prev').disabled = true;
    document.getElementById('next').disabled = true;
    return;
  }
  if (idx > list.length - 1) idx = list.length - 1;
  var c = list[idx];
  var html = '<div class="card">';
  html += '<div class="top"><span>بطاقة رقم ' + c.n + '</span><span dir="ltr">' + esc(c.time) + '</span>' +
          '<span class="badge ' + (c.errors ? 'bad' : 'ok') + '">' + (c.errors ? c.errors + ' خطأ' : 'بلا أخطاء') + '</span></div>';

  c.items.forEach(function (it, qi) {
    html += '<div class="q"><div class="qt">' + (qi + 1) + '. ' + esc(it.q) + '</div>';
    html += '<div class="row ' + (it.ok ? 'ok' : 'bad') + '">إجابة الطالب: <b dir="ltr">' + esc(it.chosen) + '</b> ' + (it.ok ? '✓' : '✗') + '</div>';
    if (!it.ok) html += '<div class="row">الإجابة الصحيحة: <b dir="ltr">' + esc(it.correct) + '</b></div>';
    html += '<div class="fb ' + (it.ok ? 'ok' : 'bad') + '">' + esc(it.feedback) + '</div></div>';
  });

  html += '<div class="rat"><div class="qt">التقييم الذاتي</div>';
  c.ratings.forEach(function (r) {
    var txt = r.value === 3 ? 'نعم' : r.value === 2 ? 'قليلاً' : r.value === 1 ? 'لست متأكداً' : 'لم يقيّم';
    html += '<div class="row">' + esc(r.label) + ': ' + txt + '</div>';
  });
  html += '</div>';

  html += '</div>';

  root.innerHTML = html;
  counter.textContent = (idx + 1) + ' / ' + list.length;
  document.getElementById('prev').disabled = idx === 0;
  document.getElementById('next').disabled = idx === list.length - 1;
}

function go(step) {
  var n = idx + step;
  if (n < 0 || n > list.length - 1) return;
  idx = n;
  render();
  window.scrollTo(0, 0);
}

document.getElementById('prev').addEventListener('click', function () { go(1); });
document.getElementById('next').addEventListener('click', function () { go(-1); });
document.getElementById('onlyErr').addEventListener('change', function (e) {
  list = e.target.checked ? CARDS.filter(function (c) { return c.errors > 0; }) : CARDS;
  idx = 0;
  render();
});
document.addEventListener('keydown', function (e) {
  if (e.key === 'ArrowRight') go(1);
  if (e.key === 'ArrowLeft') go(-1);
});

render();
</script>
</body>
</html>`;
