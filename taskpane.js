// رموز رياضية — إضافة وورد (تجربة: الكسر)
// The fraction goes in as a real Word equation (OMML <m:f>), so it shows the same
// on Word for iPad, Windows, Mac and the web. Inside an equation Word writes
// left to right, so numbers are not reversed like they are in EQ fields.

const $ = (id) => document.getElementById(id);
const num = $("num"), den = $("den"), btn = $("insert"), msg = $("msg");
let inWord = false;

function say(text, kind) {
  msg.textContent = text || "";
  msg.className = "msg" + (kind ? " " + kind : "");
}

function preview() {
  for (const [inp, out] of [[num, $("pNum")], [den, $("pDen")]]) {
    const v = inp.value.trim();
    out.textContent = arDigits(v) || "؟";
    out.className = v ? "" : "empty";
  }
}

// Digit style is the user's choice (عربية ٣ / إنجليزية 3), remembered per device
const AR = "٠١٢٣٤٥٦٧٨٩";
let digitStyle = "ar";
try { digitStyle = localStorage.getItem("digits") === "en" ? "en" : "ar"; } catch (e) {}

function arDigits(s) {
  return digitStyle === "ar"
    ? s.replace(/[0-9]/g, (c) => AR[c])
    : s.replace(/[٠-٩]/g, (c) => String(AR.indexOf(c)));
}

function showDigitStyle() {
  for (const b of document.querySelectorAll(".digits button"))
    b.setAttribute("aria-pressed", b.dataset.d === digitStyle ? "true" : "false");
}

function xml(s) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// One math run; sizeHalfPts keeps the fraction the same size as the text around it
function mathRun(text, sizeHalfPts) {
  const sz = sizeHalfPts ? `<w:sz w:val="${sizeHalfPts}"/><w:szCs w:val="${sizeHalfPts}"/>` : "";
  return `<m:r><m:rPr><m:sty m:val="p"/></m:rPr>` +
         `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/>${sz}</w:rPr>` +
         `<m:t xml:space="preserve">${xml(arDigits(text))}</m:t></m:r>`;
}

function fractionOoxml(n, d, sizeHalfPts) {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const body =
    `<m:oMath><m:f><m:fPr><m:type m:val="bar"/></m:fPr>` +
    `<m:num>${mathRun(n, sizeHalfPts)}</m:num>` +
    `<m:den>${mathRun(d, sizeHalfPts)}</m:den></m:f></m:oMath>`;
  return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">` +
    `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships></pkg:xmlData></pkg:part>` +
    `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>` +
    `<w:document xmlns:w="${W}" xmlns:m="${M}"><w:body><w:p>${body}</w:p></w:body></w:document>` +
    `</pkg:xmlData></pkg:part></pkg:package>`;
}

async function insertFraction() {
  const n = num.value.trim(), d = den.value.trim();
  if (!n) { say("اكتب البسط", "err"); num.focus(); return; }
  if (!d) { say("اكتب المقام", "err"); den.focus(); return; }
  if (!inWord) { say("افتح الإضافة من داخل الوورد عشان تدرج الكسر", "err"); return; }

  btn.disabled = true; say("");
  try {
    if (Office.context.requirements.isSetSupported("WordApi", "1.1")) {
      await Word.run(async (ctx) => {
        const sel = ctx.document.getSelection();
        sel.load("font/size");
        await ctx.sync();
        const pt = Number(sel.font.size);
        // Word draws inline fractions smaller than the text; 1.4x makes the digits
        // the same height as the words around them (checked in a Word PDF render)
        const half = pt > 0 && pt < 400 ? Math.round(pt * 2 * 1.4) : 0;
        const r = sel.insertOoxml(fractionOoxml(n, d, half), "Replace");
        r.getRange("End").select();
        await ctx.sync();
      });
    } else {
      // Older Word: the common API also takes OOXML
      await new Promise((ok, fail) =>
        Office.context.document.setSelectedDataAsync(fractionOoxml(n, d, 0),
          { coercionType: Office.CoercionType.Ooxml },
          (res) => res.status === Office.AsyncResultStatus.Succeeded ? ok() : fail(res.error)));
    }
    say("تم ✅", "ok");
    num.value = ""; den.value = ""; preview(); num.focus();
  } catch (e) {
    console.error(e);
    say("ما قدرت أدرج الكسر: " + (e && e.message ? e.message : e), "err");
  } finally {
    btn.disabled = false;
  }
}

num.addEventListener("input", preview);
den.addEventListener("input", preview);
// Enter: from the numerator go to the denominator, from the denominator insert
num.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); den.focus(); } });
den.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); insertFraction(); } });
btn.addEventListener("click", insertFraction);
for (const b of document.querySelectorAll(".digits button"))
  b.addEventListener("click", () => {
    digitStyle = b.dataset.d;
    try { localStorage.setItem("digits", digitStyle); } catch (e) {}
    showDigitStyle(); preview();
  });
showDigitStyle();

if (window.Office) {
  Office.onReady((info) => { inWord = info.host === Office.HostType.Word; });
}
preview();
