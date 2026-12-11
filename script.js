// =====================================================
//  الإعدادات العامة
// =====================================================
const SKIP_SHEET = "Worksheet";      // الشيت الافتراضي الفارغ
const OUTPUT_PREFIX = "AZ";            // بادئة اسم الملف المُصدَّر ("" = نفس الاسم الأصلي تماماً)
const FIRST_GRADE_COL = 5;           // العمود E (ترقيم يبدأ من 1)
const HEADER_ROW = 8;                // سطر الترويسة (ترقيم يبدأ من 1)
const FIRST_STUDENT_ROW = 9;         // أول سطر للتلاميذ (ترقيم يبدأ من 1)


// =====================================================
//  زر الانتقال إلى الأعلى
// =====================================================
const scrlup = document.getElementById("scrl");

window.onscroll = function () {
    scrlup.style.display = window.scrollY > 400 ? "block" : "none";
};

scrlup.onclick = function () {
    window.scrollTo({ top: 0, behavior: "smooth" });
};


// =====================================================
//  إظهار / إخفاء الإرشادات
// =====================================================
const container_irchad = document.getElementById("container_irchad");
container_irchad.style.display = "none";

function hide_irchad() {
    const btn = document.getElementById("hide_irchad");

    if (container_irchad.style.display === "none") {
        container_irchad.style.display = "block";
        btn.innerHTML = "اخفاء الإرشادات";
    } else {
        container_irchad.style.display = "none";
        btn.innerHTML = "اظهار الإرشادات";
    }
}


// =====================================================
//  حفظ الإرشادات والتقديرات (localStorage)
// =====================================================
function get_storage_name() {
    return "datatable_" + document.getElementById("choose_langue").value;
}

const irchadat_inputs = document.querySelectorAll(".irchadat_input");
const takdirat_inputs = document.querySelectorAll(".takdirat_input");
const min_inputs = document.querySelectorAll(".moyenne_min");
const max_inputs = document.querySelectorAll(".moyenne_max");

function save_notes() {
    const datatable = [];

    for (let i = 0; i < irchadat_inputs.length; i++) {
        datatable.push({
            irchadat: irchadat_inputs[i].value,
            takdirat: takdirat_inputs[i].value,
            min: min_inputs[i].value,
            max: max_inputs[i].value
        });
    }

    localStorage.setItem(get_storage_name(), JSON.stringify(datatable));
}

function show_data() {
    const data = JSON.parse(localStorage.getItem(get_storage_name())) || [];

    // يُعاد ملء كل الحقول (وتُفرَّغ إذا لم توجد بيانات محفوظة للغة المختارة)
    for (let i = 0; i < irchadat_inputs.length; i++) {
        const d = data[i] || {};
        irchadat_inputs[i].value = d.irchadat ?? "";
        takdirat_inputs[i].value = d.takdirat ?? "";
        min_inputs[i].value = d.min ?? "";
        max_inputs[i].value = d.max ?? "";
    }
}

function select_langue() {
    show_data();
}

show_data();


// =====================================================
//  دوال مشتركة بين الاستيراد والتصدير
//  (نفس الحساب ونفس القراءة في الحالتين)
// =====================================================

// نص الخلية بأمان (يتعامل مع null و rich text والمعادلات)
function cell_text(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "object") {
        if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join("").trim();
        if ("result" in v) return cell_text(v.result);
        if (v instanceof Date) return v.toISOString();
        return "";
    }
    return String(v).trim();
}

// تحويل قيمة الخلية إلى رقم؛ أي شيء غير رقمي أو فارغ => NaN
function to_num(v) {
    if (v === null || v === undefined) return NaN;
    if (typeof v === "object") {
        if ("result" in v) return to_num(v.result);   // خلية معادلة في ExcelJS
        return NaN;
    }
    if (typeof v === "number") return v;
    const s = String(v).trim().replace(",", ".");
    if (s === "") return NaN;
    return Number(s);
}

// عدد الأعمدة = رقم آخر عمود غير فارغ في الترويسة
function count_header_cols_from_array(arr) {
    let count = 0;
    (arr || []).forEach((v, i) => {
        if (cell_text(v) !== "") count = i + 1;
    });
    return count;
}

// نوع الشيت: عدد نقاط الحساب (3 أو 4) / 0 = مطالعة ومشاريع / -1 = غير معروف
function sheet_kind(headerCount) {
    if (headerCount === 9) return 3;
    if (headerCount === 10) return 4;
    if (headerCount === 7) return 0;
    return -1;
}

// المعدل: مجموع النقاط مع مضاعفة آخر نقطة (الاختبار) ثم القسمة على (العدد + 1)
// يُقرَّب إلى رقمين بعد الفاصلة، ونفس القيمة المقرَّبة تُستعمل للبحث عن التقدير
function calc_moyenne(grades) {
    if (grades.some(g => isNaN(g))) return NaN;

    let sum = 0;
    grades.forEach((g, i) => {
        sum += (i === grades.length - 1) ? g * 2 : g;
    });

    return Number((sum / (grades.length + 1)).toFixed(2));
}

// البحث عن التقدير والإرشاد حسب المعدل
function get_takdir_irchad(moyenne) {
    moyenne = Number(moyenne);

    if (isNaN(moyenne)) {
        return { takdirat: "/", irchadat: "/" };
    }

    const data = JSON.parse(localStorage.getItem(get_storage_name())) || [];

    for (let i = 0; i < data.length; i++) {

        // تجاهل الأسطر التي لم يُدخل فيها مجال
        if (String(data[i].min).trim() === "" || String(data[i].max).trim() === "") continue;

        let min = Number(data[i].min);
        let max = Number(data[i].max);

        if (min > max) [min, max] = [max, min];

        if (moyenne >= min && moyenne <= max) {
            return {
                takdirat: data[i].takdirat,
                irchadat: data[i].irchadat
            };
        }
    }

    return { takdirat: "/", irchadat: "/" };
}

function esc(v) {
    return String(v ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;");
}


// =====================================================
//  استيراد ملف Excel (للعرض والمراجعة فقط)
// =====================================================
const excelFile = document.getElementById("excelFile");
const uploadIcon = document.getElementById("uploadIcon");
const all_sheets = document.getElementById("all_sheets");

uploadIcon.onclick = function () {
    excelFile.click();
};

const THEAD_3 = `
    <tr>
        <td>الارشادات</td>
        <td>التقديرات</td>
        <td>المعدل</td>
        <td>الاختبار /20</td>
        <td>معدل الفروض /20</td>
        <td>التقييم المستمر /20</td>
        <td>الاسم</td>
        <td>اللقب</td>
    </tr>`;

const THEAD_4 = `
    <tr>
        <td>الارشادات</td>
        <td>التقديرات</td>
        <td>المعدل</td>
        <td>الاختبار /20</td>
        <td>معدل الفروض /20</td>
        <td>أعمال تطبيقية او تعبير شفوي  /20</td>
        <td>التقييم المستمر /20</td>
        <td>الاسم</td>
        <td>اللقب</td>
    </tr>`;

const THEAD_7 = `
    <tr>
        <td>تثمين المطالعة او المشاريع</td>
        <td>الاسم</td>
        <td>اللقب</td>
    </tr>`;

excelFile.addEventListener("change", function (e) {

    const file = e.target.files[0];
    if (!file) return;

    document.getElementById("file_name").textContent = file.name;

    const reader = new FileReader();

    reader.onload = function (event) {

        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: "array" });

        all_sheets.innerHTML = "";

        // ---------- جدول الأخطاء ----------
        const errorDiv = document.createElement("div");
        errorDiv.id = "errorDiv";
        errorDiv.innerHTML = `
            <h2>جدول الأخطاء</h2>
            <table>
                <thead>
                    <tr>
                        <td>القيمة</td>
                        <td>نوع الخطأ</td>
                        <td>الفوج التربوي</td>
                        <td>التلميذ</td>
                    </tr>
                </thead>
                <tbody id="tbody_false"></tbody>
            </table>
        `;
        all_sheets.appendChild(errorDiv);

        const tbody_false = document.getElementById("tbody_false");
        let errorCount = 0;

        // ---------- المرور على جميع الشيتات ----------
        workbook.SheetNames.forEach(sheetName => {

            if (sheetName === SKIP_SHEET) return;

            const worksheet = workbook.Sheets[sheetName];
            const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, blankrows: true });

            const headers = rows[HEADER_ROW - 1] || [];
            const headerCount = count_header_cols_from_array(headers);
            const kind = sheet_kind(headerCount);

            const infoText = (rows[4] || []).join(" ");
            const el_fawj = (infoText.split("الفوج التربوي :")[1] || sheetName).trim();

            const sheetDiv = document.createElement("div");
            sheetDiv.id = "sheetdive";

            const title = document.createElement("h2");
            title.id = "title_sheet";
            title.textContent = el_fawj;
            sheetDiv.appendChild(title);

            // هيكل غير معروف
            if (kind === -1) {
                const p = document.createElement("p");
                p.textContent = "هيكل هذا الشيت غير معروف (عدد أعمدة الترويسة = " + headerCount + ")";
                sheetDiv.appendChild(p);
                all_sheets.appendChild(sheetDiv);
                return;
            }

            const table = document.createElement("table");
            table.id = "table_sheet_all";

            const thead = document.createElement("thead");
            const tbody = document.createElement("tbody");

            thead.innerHTML = kind === 3 ? THEAD_3 : kind === 4 ? THEAD_4 : THEAD_7;

            // أعمدة النقاط (ترقيم يبدأ من 0)
            const gradeCols = [];
            if (kind > 0) {
                for (let c = 0; c < kind; c++) gradeCols.push(FIRST_GRADE_COL - 1 + c);
            } else {
                gradeCols.push(FIRST_GRADE_COL - 1);   // المطالعة: عمود واحد
            }

            // ---------- التلاميذ ----------
            for (let r = FIRST_STUDENT_ROW - 1; r < rows.length; r++) {

                const k = rows[r] || [];

                // تجاهل الأسطر التي لا يوجد فيها تلميذ (فارغة أو تذييل)
                if (cell_text(k[1]) === "" && cell_text(k[2]) === "") continue;

                // ---- فحص الأخطاء ----
                gradeCols.forEach(col => {
                    const cellValue = k[col];

                    if (cellValue > 20 || typeof cellValue !== "number" || cellValue == "0" || cellValue == "معفى") {

                        const value = (cellValue === undefined || cellValue === null || cellValue === "")
                            ? "قيمة فارغة" : cellValue;

                        errorCount++;
                        tbody_false.innerHTML += `
                            <tr>
                                <td>${esc(value)}</td>
                                <td>${esc(headers[col])}</td>
                                <td>${esc(el_fawj)}</td>
                                <td>${esc(cell_text(k[1]) + " " + cell_text(k[2]))}</td>
                            </tr>
                        `;
                    }
                });

                // ---- الصف المعروض ----
                if (kind === 0) {
                    tbody.innerHTML += `
                        <tr>
                            <td>${esc(k[4] ?? "")}</td>
                            <td>${esc(k[2] ?? "")}</td>
                            <td>${esc(k[1] ?? "")}</td>
                        </tr>
                    `;
                    continue;
                }

                const grades = gradeCols.map(col => to_num(k[col]));
                const moyenne = calc_moyenne(grades);
                const result = get_takdir_irchad(moyenne);
                const moyenne_txt = isNaN(moyenne) ? "لا يمكن" : moyenne.toFixed(2);

                // الترتيب في العرض: الاختبار ثم الفروض ... ثم التقييم المستمر
                const shown = [...gradeCols].reverse().map(col => `<td>${esc(k[col] ?? "")}</td>`).join("");

                tbody.innerHTML += `
                    <tr>
                        <td>${esc(result.irchadat)}</td>
                        <td>${esc(result.takdirat)}</td>
                        <td>${moyenne_txt}</td>
                        ${shown}
                        <td>${esc(k[2] ?? "")}</td>
                        <td>${esc(k[1] ?? "")}</td>
                    </tr>
                `;
            }

            table.appendChild(thead);
            table.appendChild(tbody);
            sheetDiv.appendChild(table);
            all_sheets.appendChild(sheetDiv);
        });

        if (errorCount === 0) {
            tbody_false.innerHTML += `
                <tr>
                    <td>/</td><td>/</td><td>/</td><td>/</td>
                </tr>
            `;
        }
    };

    reader.readAsArrayBuffer(file);
});


// =====================================================
//  تصدير Excel — تعديل مباشر على XML داخل ملف xlsx الأصلي
//  لا يُعاد بناء الملف: تتغير فقط خلايا التقدير والإرشاد
//  (+ إضافة النصوص الجديدة إلى sharedStrings)، وكل ما عدا ذلك
//  (حماية الشيت، اتجاه RTL، الأنماط، العرض...) يبقى كما هو.
// =====================================================

const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function xml_escape(v) {
    return String(v)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;");
}

// رقم العمود (1 = A) إلى حرف
function col_letter(n) {
    let s = "";
    while (n > 0) {
        const m = (n - 1) % 26;
        s = String.fromCharCode(65 + m) + s;
        n = Math.floor((n - 1) / 26);
    }
    return s;
}

// خريطة: اسم الشيت => مسار ملف XML داخل الأرشيف
async function map_sheet_paths(zip) {
    const parser = new DOMParser();

    const wbXml = await zip.file("xl/workbook.xml").async("string");
    const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");

    const wbDoc = parser.parseFromString(wbXml, "application/xml");
    const relDoc = parser.parseFromString(relsXml, "application/xml");

    const targets = {};
    Array.from(relDoc.getElementsByTagName("Relationship")).forEach(r => {
        targets[r.getAttribute("Id")] = r.getAttribute("Target");
    });

    const map = {};
    Array.from(wbDoc.getElementsByTagName("sheet")).forEach(sh => {
        const name = sh.getAttribute("name");
        const rid = sh.getAttributeNS(REL_NS, "id") || sh.getAttribute("r:id");
        let t = targets[rid];
        if (!t) return;
        t = t.startsWith("/") ? t.slice(1) : "xl/" + t;
        map[name] = t;
    });

    return map;
}

// إدارة sharedStrings: إعادة استعمال النص إن وُجد، وإلا إضافته في النهاية
function make_shared_strings(xml) {
    const siList = xml.match(/<si>[\s\S]*?<\/si>|<si\/>/g) || [];
    const index = new Map();
    siList.forEach((si, i) => { if (!index.has(si)) index.set(si, i); });

    let added = "";
    let uses = 0;

    return {
        get(text) {
            const attr = text !== text.trim() ? ' xml:space="preserve"' : "";
            const si = `<si><t${attr}>${xml_escape(text)}</t></si>`;
            uses++;
            if (index.has(si)) return index.get(si);
            const i = index.size;
            index.set(si, i);
            added += si;
            return i;
        },
        build() {
            if (!added) return xml;
            let out = xml.replace("</sst>", added + "</sst>");
            out = out.replace(/uniqueCount="\d+"/, `uniqueCount="${index.size}"`);
            out = out.replace(/(\scount=")(\d+)(")/, (m, a, n, b) => a + (Number(n) + uses) + b);
            return out;
        }
    };
}

// وضع نص (فهرس sharedStrings) في خلية موجودة مع الحفاظ على نمطها
function set_string_cell(xml, ref, idx) {
    const make = attrs => {
        attrs = attrs.replace(/\st="[^"]*"/, "");
        return `<c r="${ref}"${attrs} t="s"><v>${idx}</v></c>`;
    };

    const selfClosing = new RegExp(`<c r="${ref}"([^>/]*)/>`);
    if (selfClosing.test(xml)) return xml.replace(selfClosing, (m, a) => make(a));

    const withBody = new RegExp(`<c r="${ref}"([^>]*)>[\\s\\S]*?</c>`);
    if (withBody.test(xml)) return xml.replace(withBody, (m, a) => make(a));

    return null;   // الخلية غير موجودة في الملف
}

async function export_excel() {

    const file = excelFile.files[0];

    if (!file) {
        alert("اختر ملف Excel");
        return;
    }

    // حفظ ما في الحقول حالياً حتى لا تُستعمل قيم قديمة
    save_notes();

    const buffer = await file.arrayBuffer();

    // قراءة القيم بنفس مكتبة الاستيراد (قراءة فقط)
    const readBook = XLSX.read(new Uint8Array(buffer), { type: "array" });

    // فتح الأرشيف الأصلي
    const zip = await JSZip.loadAsync(buffer);
    const sheetPaths = await map_sheet_paths(zip);

    const sst = make_shared_strings(await zip.file("xl/sharedStrings.xml").async("string"));

    let filled = 0;
    let missingCells = 0;

    for (const sheetName of readBook.SheetNames) {

        if (sheetName === SKIP_SHEET) continue;

        const path = sheetPaths[sheetName];
        if (!path || !zip.file(path)) continue;

        const rows = XLSX.utils.sheet_to_json(readBook.Sheets[sheetName], { header: 1, blankrows: true });

        // نوع الشيت بنفس طريقة الاستيراد
        const kind = sheet_kind(count_header_cols_from_array(rows[HEADER_ROW - 1]));
        if (!(kind > 0)) continue;

        // 3 نقاط: التقدير H والإرشاد I  |  4 نقاط: التقدير I والإرشاد J
        const takdirRef = col_letter(FIRST_GRADE_COL + kind);
        const irchadRef = col_letter(FIRST_GRADE_COL + kind + 1);

        let xml = await zip.file(path).async("string");
        let changed = false;

        for (let r = FIRST_STUDENT_ROW - 1; r < rows.length; r++) {

            const k = rows[r] || [];
            if (cell_text(k[1]) === "" && cell_text(k[2]) === "") continue;

            const grades = [];
            for (let c = 0; c < kind; c++) grades.push(to_num(k[FIRST_GRADE_COL - 1 + c]));

            const moyenne = calc_moyenne(grades);
            if (isNaN(moyenne)) continue;   // نقطة ناقصة أو "معفى" => لا تغيير

            const result = get_takdir_irchad(moyenne);
            const excelRow = r + 1;

            [[takdirRef, result.takdirat], [irchadRef, result.irchadat]].forEach(([ref, text]) => {
                text = String(text ?? "");
                if (text === "") return;

                const updated = set_string_cell(xml, ref + excelRow, sst.get(text));
                if (updated === null) { missingCells++; return; }
                xml = updated;
                changed = true;
            });

            filled++;
        }

        if (changed) zip.file(path, xml, { createFolders: false });
    }

    zip.file("xl/sharedStrings.xml", sst.build(), { createFolders: false });

    const blob = await zip.generateAsync({
        type: "blob",
        compression: "DEFLATE",
        mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });

    saveAs(blob, OUTPUT_PREFIX + file.name);

    alert("تمت تعبئة " + filled + " تلميذ" + (missingCells ? "\nتنبيه: " + missingCells + " خلية غير موجودة في الملف" : ""));
}
