// Renders transparent 3840x2160 PNG overlays with correctly shaped Arabic text.
const { chromium } = require('playwright');
const path = require('path');
const fs = require('fs');

const SRC = __dirname;
const OUT = path.join(__dirname, '..', 'overlays2');
const font = (f) => 'file://' + path.join(SRC, f);

const css = `
@font-face{font-family:Kufi;font-weight:400;src:url(${font('noto-kufi-arabic-arabic-400-normal.woff2')})}
@font-face{font-family:Kufi;font-weight:700;src:url(${font('noto-kufi-arabic-arabic-700-normal.woff2')})}
@font-face{font-family:Kufi;font-weight:800;src:url(${font('noto-kufi-arabic-arabic-800-normal.woff2')})}
@font-face{font-family:Taj;font-weight:500;src:url(${font('tajawal-arabic-500-normal.woff2')})}
@font-face{font-family:Taj;font-weight:700;src:url(${font('tajawal-arabic-700-normal.woff2')})}
*{margin:0;padding:0;box-sizing:border-box}
html,body{width:3840px;height:2160px;background:transparent;direction:rtl;overflow:hidden}
.shade-r{position:absolute;inset:0;background:linear-gradient(270deg,rgba(5,15,25,.62) 0%,rgba(5,15,25,.25) 32%,rgba(0,0,0,0) 55%)}
.shade-b{position:absolute;inset:0;background:linear-gradient(0deg,rgba(5,15,25,.70) 0%,rgba(5,15,25,.2) 30%,rgba(0,0,0,0) 50%)}
.lower{position:absolute;right:260px;bottom:300px;color:#fff;text-align:right}
.tag{display:inline-flex;align-items:center;gap:28px;font:700 64px Taj;color:#ffd9d4;letter-spacing:0}
.tag i{display:inline-block;width:110px;height:10px;border-radius:6px;background:#e63946}
.h{font:800 168px/1.35 Kufi;text-shadow:0 8px 40px rgba(0,0,0,.55);margin-top:18px}
.s{font:500 82px/1.5 Taj;color:#e9f1f5;text-shadow:0 4px 24px rgba(0,0,0,.6);margin-top:10px}
.cross{display:inline-block;position:relative;width:70px;height:70px;vertical-align:middle}
.cross:before,.cross:after{content:"";position:absolute;background:#e63946;border-radius:8px}
.cross:before{left:25px;top:0;width:20px;height:70px}.cross:after{top:25px;left:0;width:70px;height:20px}
.center{position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;color:#fff}
.big{font:800 300px/1.3 Kufi;text-shadow:0 10px 60px rgba(0,0,0,.6)}
.big b{color:#ff6b6b;font-weight:800}
.title-sub{font:700 110px/1.5 Taj;color:#f1f5f8;margin-top:10px;text-shadow:0 6px 30px rgba(0,0,0,.6)}
.line{width:520px;height:12px;border-radius:8px;background:linear-gradient(90deg,transparent,#e63946,transparent);margin:60px auto}
.dept{font:700 112px/1.5 Kufi;color:#fff}
.dept2{font:500 88px/1.5 Taj;color:#d7e3ea;margin-top:8px}
`;

const pages = {
  title: `<div class="shade-r"></div><div class="lower" style="bottom:420px">
     <div class="tag"><span class="cross"></span>لحظة لا نتوقعها</div>
     <div class="h" style="font-size:230px">ثوانٍ تصنع الفرق</div>
     <div class="s" style="font-size:100px">أهمية الإسعافات الأولية</div></div>`,
  s2: lower('ماذا لو لم نعرف؟', 'الارتباك يضيّع الثواني', 'والثواني في الطوارئ… ثمينة'),
  s3: lower('المعرفة تصنع الفرق', 'تدريبٌ عمليٌّ متكامل', 'إنعاش قلبي رئوي · اختناق · نزيف'),
  s4: lower('بالمعرفة ننقذ حياة', 'من المعرفة إلى المهارة', 'ومن المهارة إلى استجابةٍ واعية'),
  s5: lower('نقل الأثر', 'ثقافةٌ إسعافيةٌ تمتد', 'لبيئةٍ مدرسيةٍ أكثر وعيًا واستعدادًا'),
  end1: `<div class="center" style="justify-content:flex-start;padding-top:560px"><div class="big">بالمعرفة <b>ننقذ</b> حياة</div></div>`,
  end4: `<div class="center" style="justify-content:flex-start;padding-top:1000px"><div class="title-sub" style="font-size:104px">كن مستعدًا… فقد تكون أنت الأمل في لحظةٍ طارئة</div></div>`,
  end2: `<div class="center" style="justify-content:flex-end;padding-bottom:300px">
     <div class="line"></div>
     <div class="dept">قسم الإرشاد والتوعية الطلابية</div>
     <div class="dept2">تعليمية شمال الباطنة</div></div>`,
  end3: `<div class="center" style="justify-content:flex-end;padding-bottom:110px">
     <div style="font:500 50px/1.6 Taj;color:rgba(230,238,243,.82)">تصميم: الأستاذة أحلام بنت علي الحمداني – مديرة مدرسة أم مالك الأنصارية للبنات</div></div>`,
};

function lower(tag, h, s) {
  return `<div class="shade-b"></div><div class="lower">
    <div class="tag"><i></i>${tag}</div><div class="h">${h}</div><div class="s">${s}</div></div>`;
}

(async () => {
  fs.mkdirSync(OUT, { recursive: true });
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 3840, height: 2160 } });
  for (const [name, body] of Object.entries(pages)) {
    await page.setContent(`<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><style>${css}</style></head><body>${body}</body></html>`);
    await page.evaluate(() => document.fonts.ready);
    await page.waitForTimeout(150);
    await page.screenshot({ path: path.join(OUT, name + '.png'), omitBackground: true });
    console.log('wrote', name);
  }
  await browser.close();
})();
