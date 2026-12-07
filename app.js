/* =========================================================
   U-WIN Daily Report & Calling Tracker Generator (Client-Side)
   100% Static HTML/CSS/JS — GitHub Pages Compatible
   ========================================================= */

(function () {
    "use strict";

    // ------------------------- State -------------------------
    const state = {
        rawRows: null,
        meta: null,
        beneficiaries: [],
        summary: null,
        fileName: ""
    };

    // ------------------------- DOM Refs -------------------------
    const els = {
        dropZone: document.getElementById("drop-zone"),
        excelInput: document.getElementById("excel-input"),
        btnBrowse: document.getElementById("btn-browse"),
        btnDemo: document.getElementById("btn-demo"),
        statusBanner: document.getElementById("status-banner"),
        uploadPanel: document.getElementById("upload-panel"),
        resultControls: document.getElementById("result-controls"),
        fileBadge: document.getElementById("file-badge"),
        fileMetaText: document.getElementById("file-meta-text"),
        statBen: document.getElementById("stat-ben"),
        statDoses: document.getElementById("stat-doses"),
        statOverdue: document.getElementById("stat-overdue"),
        btnPrintPdf: document.getElementById("btn-print-pdf"),
        btnPreviewPdf: document.getElementById("btn-preview-pdf"),
        btnReset: document.getElementById("btn-reset"),
        reportPaper: document.getElementById("report-paper"),
        callingCount: document.getElementById("calling-count"),
        callingSearch: document.getElementById("calling-search"),
        priorityFilter: document.getElementById("priority-filter"),
        callingList: document.getElementById("calling-list")
    };

    // ------------------------- Utilities -------------------------
    function escapeHtml(val) {
        return String(val ?? "")
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    function cleanText(val) {
        if (val === null || val === undefined) return "";
        const s = String(val).trim();
        return s.toLowerCase() === "nan" ? "" : s;
    }

    function sanitizeFilename(name) {
        return String(name || "Session").replace(/[\\/*?:"<>| ]/g, "_");
    }

    function showStatus(msg, type = "info") {
        els.statusBanner.textContent = msg;
        els.statusBanner.className = `status-banner ${type}`;
        els.statusBanner.classList.remove("hidden");
    }

    function hideStatus() {
        els.statusBanner.classList.add("hidden");
    }

    function pad2(n) {
        return String(n).padStart(2, "0");
    }

    const MONTHS_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

    function formatDDMMMYYYY(dateObj) {
        return `${pad2(dateObj.getDate())}-${MONTHS_SHORT[dateObj.getMonth()]}-${dateObj.getFullYear()}`;
    }

    function formatDDMMYYYY(dateObj) {
        return `${pad2(dateObj.getDate())}/${pad2(dateObj.getMonth() + 1)}/${dateObj.getFullYear()}`;
    }

    /**
     * Parses DD/MM/YYYY, DD-MM-YYYY, YYYY-MM-DD, or Excel serial number into a local Date (midnight).
     */
    function parseFlexibleDate(raw) {
        const s = cleanText(raw);
        if (!s) return null;

        // DD/MM/YYYY or DD-MM-YYYY
        let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
        if (m) {
            const d = parseInt(m[1], 10);
            const mo = parseInt(m[2], 10) - 1;
            const y = parseInt(m[3], 10);
            const dt = new Date(y, mo, d);
            if (dt.getFullYear() === y && dt.getMonth() === mo && dt.getDate() === d) return dt;
        }

        // YYYY-MM-DD (optionally with time)
        m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
        if (m) {
            const y = parseInt(m[1], 10);
            const mo = parseInt(m[2], 10) - 1;
            const d = parseInt(m[3], 10);
            const dt = new Date(y, mo, d);
            if (dt.getFullYear() === y && dt.getMonth() === mo && dt.getDate() === d) return dt;
        }

        // DD-MMM-YYYY or DD MMM YYYY
        m = s.match(/(\d{1,2})[- ]([A-Za-z]{3})[- ](\d{4})/);
        if (m) {
            const idx = MONTHS_SHORT.findIndex(mon => mon.toLowerCase() === m[2].toLowerCase());
            if (idx !== -1) {
                return new Date(parseInt(m[3], 10), idx, parseInt(m[1], 10));
            }
        }

        // Excel serial date number (e.g. 45321)
        if (/^\d{5}(\.\d+)?$/.test(s)) {
            const serial = Math.floor(parseFloat(s));
            if (serial > 20000 && serial < 80000) {
                const utcEpoch = Date.UTC(1899, 11, 30);
                const dtUtc = new Date(utcEpoch + serial * 86400000);
                return new Date(dtUtc.getUTCFullYear(), dtUtc.getUTCMonth(), dtUtc.getUTCDate());
            }
        }

        return null;
    }

    function normalizeDateStr(raw) {
        const dt = parseFlexibleDate(raw);
        return dt ? formatDDMMYYYY(dt) : cleanText(raw);
    }

    function diffDays(laterDate, earlierDate) {
        const utc1 = Date.UTC(laterDate.getFullYear(), laterDate.getMonth(), laterDate.getDate());
        const utc2 = Date.UTC(earlierDate.getFullYear(), earlierDate.getMonth(), earlierDate.getDate());
        return Math.round((utc1 - utc2) / 86400000);
    }

    function daysInMonth(year, month1To12) {
        return new Date(year, month1To12, 0).getDate();
    }

    function calcAgeComponents(dobStr, today) {
        const dobDt = parseFlexibleDate(dobStr);
        if (!dobDt) return { totalM: 0, daysRem: 0, ageStr: "-" };

        let years = today.getFullYear() - dobDt.getFullYear();
        let months = today.getMonth() - dobDt.getMonth();
        let days = today.getDate() - dobDt.getDate();

        if (days < 0) {
            months -= 1;
            const prevM = today.getMonth() > 0 ? today.getMonth() : 12; // 1..12 of previous month
            const prevY = today.getMonth() > 0 ? today.getFullYear() : today.getFullYear() - 1;
            days += daysInMonth(prevY, prevM);
        }
        if (months < 0) {
            years -= 1;
            months += 12;
        }

        const totalM = Math.max(0, years * 12 + months);
        return { totalM, daysRem: Math.max(0, days), ageStr: `${totalM}m ${Math.max(0, days)}d` };
    }

    // ------------------------- Excel Parser -------------------------
    function parseUwinRows(rows) {
        if (!rows || rows.length < 5) {
            throw new Error("एक्सेल शीट में पर्याप्त पंक्तियाँ नहीं मिलीं। कृपया सही U-WIN Due List अपलोड करें।");
        }

        function findMetaByPrefix(prefix, fallbackRow, fallbackCol) {
            const lowerPrefix = prefix.toLowerCase();
            for (let r = 0; r <= 3 && r < rows.length; r++) {
                const row = rows[r] || [];
                for (let c = 0; c < row.length; c++) {
                    const val = cleanText(row[c]);
                    if (val.toLowerCase().startsWith(lowerPrefix)) {
                        const idx = val.indexOf(":");
                        return idx !== -1 ? val.slice(idx + 1).trim() : val;
                    }
                }
            }
            if (fallbackRow < rows.length && rows[fallbackRow] && fallbackCol < rows[fallbackRow].length) {
                const val = cleanText(rows[fallbackRow][fallbackCol]);
                const idx = val.indexOf(":");
                return idx !== -1 ? val.slice(idx + 1).trim() : val;
            }
            return "";
        }

        const stateName = findMetaByPrefix("State", 1, 0);
        const district = findMetaByPrefix("District", 1, 3);
        const subDistrict = findMetaByPrefix("Sub-district", 1, 7);
        const facility = findMetaByPrefix("Name of Health Facility", 1, 12);
        const vaccinator = findMetaByPrefix("Vaccinator", 2, 0);
        const siteName = findMetaByPrefix("Site Name", 2, 3);
        const village = findMetaByPrefix("Health Village", 2, 7);
        const period = findMetaByPrefix("Due list period", 2, 12);

        const columns = rows[3] || [];
        const h0 = cleanText(columns[0]).toLowerCase();
        const h1 = cleanText(columns[1]).toLowerCase();
        const h3 = cleanText(columns[3]).toLowerCase();
        const h4 = cleanText(columns[4]).toLowerCase();
        const hasUwinHeader =
            columns.length >= 8 &&
            h0.includes("beneficiary") &&
            h1.includes("name") &&
            (h3.includes("birth") || h3.includes("dob")) &&
            h4.includes("mobile");

        const hasMetaMarker = Boolean(stateName || district || vaccinator || siteName || period);
        if (!hasUwinHeader || !hasMetaMarker) {
            throw new Error("यह सही U-WIN Due List Excel फ़ाइल नहीं है! कृपया U-WIN पोर्टल से डाउनलोड की गई Beneficiary Due List (.xlsx/.xls) अपलोड करें।");
        }

        // Reference date priority: Due list period -> today
        let today = new Date();
        today = new Date(today.getFullYear(), today.getMonth(), today.getDate());

        if (period) {
            const periodMatch = period.match(/(\d{1,2})[- ]([A-Za-z]{3})[- ](\d{4})/);
            if (periodMatch) {
                const parsed = parseFlexibleDate(`${periodMatch[1]}-${periodMatch[2]}-${periodMatch[3]}`);
                if (parsed) today = parsed;
            }
        }

        const beneficiaries = [];
        let i = 4;
        while (i < rows.length) {
            const rowMain = rows[i] || [];
            const col0 = cleanText(rowMain[0]);
            const col1 = cleanText(rowMain[1]);

            if (!col0 && !col1) {
                i += 1;
                continue;
            }

            const rowDates = i + 1 < rows.length ? (rows[i + 1] || []) : null;

            const bType = col0;
            const name = col1;
            const guardian = cleanText(rowMain[2]);
            const dob = normalizeDateStr(rowMain[3]);
            const mobile = cleanText(rowMain[4]).replace(/\.0$/, "");
            const idType = cleanText(rowMain[5]);
            const idNum = cleanText(rowMain[6]).replace(/\.0$/, "");

            const vaccines = [];
            for (let colIdx = 7; colIdx < columns.length; colIdx++) {
                const vName = cleanText(rowMain[colIdx]);
                if (vName) {
                    const rawVDate = rowDates ? rowDates[colIdx] : "";
                    const vDate = normalizeDateStr(rawVDate);
                    let delayDays = 0;
                    const dueDt = parseFlexibleDate(rawVDate);
                    if (dueDt) {
                        delayDays = diffDays(today, dueDt);
                    }
                    vaccines.push({
                        category: cleanText(columns[colIdx]),
                        vaccine: vName,
                        due_date: vDate,
                        delay_days: delayDays
                    });
                }
            }

            const maxDelay = vaccines.length ? Math.max(...vaccines.map(v => v.delay_days)) : 0;
            const ageInfo = calcAgeComponents(dob, today);
            let ageStr = ageInfo.ageStr;
            if (bType.toLowerCase() === "pregnant woman" && ageInfo.totalM >= 12) {
                ageStr = `${Math.floor(ageInfo.totalM / 12)} वर्ष`;
            }

            let priority = "P4";
            if (bType.toLowerCase() === "pregnant woman") {
                priority = "P1";
            } else if (bType.toLowerCase() === "infant" || ageInfo.totalM < 12) {
                priority = "P2";
            } else if (ageInfo.totalM <= 24) {
                priority = "P3";
            }

            beneficiaries.push({
                sn: beneficiaries.length + 1,
                type: bType,
                name,
                guardian: guardian || "-",
                dob,
                age_m: ageInfo.totalM,
                age_d: ageInfo.daysRem,
                age_str: ageStr,
                mobile,
                id_type: idType,
                id_num: idNum,
                vaccines,
                vaccine_count: vaccines.length,
                max_delay: maxDelay,
                priority
            });

            i += 2;
        }

        if (beneficiaries.length === 0) {
            throw new Error("शीट से कोई भी लाभार्थी डेटा नहीं मिल सका। कृपया सुनिश्चित करें कि फ़ाइल U-WIN Due List फ़ॉर्मेट में है।");
        }

        const meta = {
            state: stateName,
            district,
            sub_district: subDistrict,
            facility,
            vaccinator,
            operator: "Sudheer Singh",
            site_name: siteName,
            village,
            period,
            ref_date: formatDDMMMYYYY(today)
        };

        return { meta, beneficiaries };
    }

    // ------------------------- Summary & Analytics Engine -------------------------
    function computeSummary(beneficiaries) {
        const totalBen = beneficiaries.length;
        const pwCount = beneficiaries.filter(b => b.priority === "P1").length;
        const infCount = beneficiaries.filter(b => b.priority === "P2").length;
        const todCount = beneficiaries.filter(b => b.priority === "P3").length;
        const olderCount = beneficiaries.filter(b => b.priority === "P4").length;

        const vDict = {};
        let totalDoses = 0;
        let overdueDoses = 0;
        let todayDueDoses = 0;
        let chronicDropouts = 0;
        let missed4PlusCount = 0;

        for (const b of beneficiaries) {
            let isChronic = false;
            if (b.vaccines.length > 4) missed4PlusCount += 1;
            for (const v of b.vaccines) {
                totalDoses += 1;
                const key = v.vaccine.toUpperCase();
                vDict[key] = (vDict[key] || 0) + 1;
                if (v.delay_days > 0) overdueDoses += 1;
                else if (v.delay_days === 0) todayDueDoses += 1;
                if (v.delay_days > 180) isChronic = true;
            }
            if (isChronic) chronicDropouts += 1;
        }

        const overduePct = totalDoses ? Math.round((overdueDoses / totalDoses) * 1000) / 10 : 0;

        // Category rules (covers all UIP vaccines + dynamic extra vaccines)
        const categoryDefs = [
            { label: "MR (खसरा एवं रूबेला)", cap: 10, match: k => k.startsWith("MR"), route: "inj05" },
            { label: "OPV (पोलियो ड्राप)", cap: 20, match: k => k.includes("OPV"), route: "oral" },
            { label: "DPT", cap: 10, match: k => k.includes("DPT"), route: "inj05" },
            { label: "PCV (न्यूमोकोकल)", cap: 5, match: k => k.includes("PCV"), route: "inj05" },
            { label: "fIPV (फ्रैक्शनल IPV)", cap: 10, match: k => k.includes("FIPV"), route: "inj01" },
            { label: "Rotavirus (RVV)", cap: 5, match: k => k.includes("RVV") || k.includes("ROTA"), route: "oral" },
            { label: "Pentavalent", cap: 10, match: k => k.includes("PENTA"), route: "inj05" },
            { label: "Td (वयस्क/गर्भवती)", cap: 10, match: k => k.startsWith("TD") || k.includes(" TT"), route: "inj05" },
            { label: "BCG", cap: 10, match: k => k.includes("BCG"), route: "inj01" },
            { label: "Hep-B (हेपेटाइटिस-बी)", cap: 10, match: k => k.includes("HEP"), route: "inj05" },
            { label: "JE (जापानी इंसेफेलाइटिस)", cap: 5, match: k => k.startsWith("JE"), route: "inj05" },
            { label: "Vitamin-A (विटामिन-ए)", cap: 50, match: k => k.includes("VIT"), route: "oral" }
        ];

        const matchedKeys = new Set();
        const catSummary = [];
        let syringe05 = 0;
        let syringe01 = 0;

        for (const def of categoryDefs) {
            const entries = Object.entries(vDict).filter(([k]) => def.match(k));
            if (entries.length === 0) continue;

            let dCount = 0;
            const breakdownParts = [];
            entries.sort((a, b) => a[0].localeCompare(b[0]));
            for (const [k, cnt] of entries) {
                matchedKeys.add(k);
                dCount += cnt;
                breakdownParts.push(`${k}: ${cnt}`);
            }

            if (def.route === "inj05") syringe05 += dCount;
            if (def.route === "inj01") syringe01 += dCount;

            const vReq = Math.max(1, Math.ceil(dCount / def.cap));
            catSummary.push({
                name: def.label,
                dCount,
                vCap: def.cap,
                vReq,
                desc: breakdownParts.join(" | ")
            });
        }

        // Catch-all for any uncategorized vaccine names in the Excel sheet
        const otherEntries = Object.entries(vDict).filter(([k]) => !matchedKeys.has(k));
        if (otherEntries.length > 0) {
            let dCount = 0;
            const parts = [];
            otherEntries.sort((a, b) => a[0].localeCompare(b[0]));
            for (const [k, cnt] of otherEntries) {
                dCount += cnt;
                parts.push(`${k}: ${cnt}`);
            }
            catSummary.push({
                name: "अन्य टीके (Other Vaccines)",
                dCount,
                vCap: 10,
                vReq: Math.max(1, Math.ceil(dCount / 10)),
                desc: parts.join(" | ")
            });
        }

        // Duplicate detection (same mobile + same DOB + same ID number)
        const mobMap = new Map();
        for (const b of beneficiaries) {
            if (b.mobile) {
                if (!mobMap.has(b.mobile)) mobMap.set(b.mobile, []);
                mobMap.get(b.mobile).push(b);
            }
        }

        const dupAlerts = [];
        for (const [mob, blist] of mobMap.entries()) {
            if (blist.length > 1) {
                for (let j = 0; j < blist.length; j++) {
                    for (let k = j + 1; k < blist.length; k++) {
                        const b1 = blist[j];
                        const b2 = blist[k];
                        if (b1.dob && b1.dob === b2.dob && b1.id_num && b1.id_num === b2.id_num) {
                            dupAlerts.push(
                                `'${b1.name}' (#${b1.sn}) व '${b2.name}' (#${b2.sn}) का आईडी (${b1.id_num}), मोबाइल (${mob}) व जन्मतिथि (${b1.dob}) एक समान हैं। इसे ब्लॉक ऑपरेटर से मर्ज/डिलीट कराएं।`
                            );
                        }
                    }
                }
            }
        }

        const unnamedCount = beneficiaries.filter(
            b => b.name.toLowerCase().includes("baby") || b.name.toLowerCase().includes("new born")
        ).length;

        const p1List = beneficiaries.filter(b => b.priority === "P1");
        const p2List = beneficiaries.filter(b => b.priority === "P2");
        const p3List = beneficiaries.filter(b => b.priority === "P3");
        const p4List = beneficiaries.filter(b => b.priority === "P4");

        // Recommended syringes with ~10% wastage buffer
        const syr05Buffer = syringe05 > 0 ? Math.ceil(syringe05 * 1.1) : 0;
        const syr01Buffer = syringe01 > 0 ? Math.ceil(syringe01 * 1.1) : 0;

        return {
            totalBen,
            pwCount,
            infCount,
            todCount,
            olderCount,
            totalDoses,
            overdueDoses,
            todayDueDoses,
            overduePct,
            chronicDropouts,
            missed4PlusCount,
            catSummary,
            dupAlerts,
            unnamedCount,
            p1List,
            p2List,
            p3List,
            p4List,
            syringe05,
            syringe01,
            syr05Buffer,
            syr01Buffer
        };
    }

    // ------------------------- Report HTML Builder -------------------------
    function buildReportInnerHtml(meta, summary) {
        const {
            totalBen, pwCount, infCount, todCount, olderCount,
            totalDoses, overdueDoses, todayDueDoses, overduePct, chronicDropouts,
            missed4PlusCount, catSummary, dupAlerts, unnamedCount,
            p1List, p2List, p3List, p4List,
            syringe05, syringe01, syr05Buffer, syr01Buffer
        } = summary;

        const vaccineRowsHtml = catSummary.map((item, idx) => `
            <tr>
                <td style="text-align:center;">${idx + 1}</td>
                <td><b>${escapeHtml(item.name)}</b></td>
                <td style="text-align:center;"><b>${item.dCount}</b></td>
                <td><b>${item.vReq} वाइल</b> (${item.vCap} Doses/vial)</td>
                <td>${escapeHtml(item.desc)}</td>
            </tr>`).join("");

        const dupListHtml = dupAlerts.map(da => `<li><b>डुप्लीकेट प्रविष्टि:</b> ${escapeHtml(da)}</li>`).join("");

        const p1RowsHtml = p1List.length
            ? p1List.map(b => {
                const vNames = b.vaccines.map(v => `<b>${escapeHtml(v.vaccine)}</b>`).join(", ") || "-";
                const vDates = b.vaccines.map(v => escapeHtml(v.due_date || "-")).join(", ") || "-";
                const maxD = b.max_delay;
                const dTxt = maxD > 0
                    ? `<b style="color:#b21f1f;">${maxD} दिन लेट (Overdue)</b>`
                    : `<b style="color:#166534;">समय पर (On Time)</b>`;
                const rowCls = maxD === 0 ? "row-today" : "";
                return `
            <tr class="${rowCls}">
                <td style="text-align:center;">${b.sn}</td>
                <td><b>${escapeHtml(b.name)}</b></td>
                <td style="text-align:center;">${escapeHtml(b.mobile)}</td>
                <td style="text-align:center;">${vNames}</td>
                <td style="text-align:center;">${vDates}</td>
                <td>${dTxt}</td>
            </tr>`;
            }).join("")
            : `<tr><td colspan="6" style="text-align:center; color:#666;">इस सत्र में कोई गर्भवती महिला देय नहीं है।</td></tr>`;

        const p2RowsHtml = p2List.length
            ? p2List.map(b => {
                const vList = b.vaccines.map(v => `<b>${escapeHtml(v.vaccine)}</b> (${escapeHtml(v.due_date)})`).join(", ");
                const rowCls = b.max_delay === 0 ? "row-today" : "";
                return `
            <tr class="${rowCls}">
                <td style="text-align:center;">${b.sn}</td>
                <td><b>${escapeHtml(b.name)}</b></td>
                <td>${escapeHtml(b.guardian)}</td>
                <td style="text-align:center;">${escapeHtml(b.mobile)}</td>
                <td style="text-align:center;">${escapeHtml(b.dob)}</td>
                <td style="text-align:center;"><b>${escapeHtml(b.age_str)}</b></td>
                <td>${vList}</td>
            </tr>`;
            }).join("")
            : `<tr><td colspan="7" style="text-align:center; color:#666;">इस श्रेणी में कोई शिशु देय नहीं है।</td></tr>`;

        const p3RowsHtml = p3List.length
            ? p3List.map(b => {
                const vList = b.vaccines.map(v => `<b>${escapeHtml(v.vaccine)}</b> (${escapeHtml(v.due_date)})`).join(", ");
                const rowCls = b.max_delay === 0 ? "row-today" : "";
                return `
            <tr class="${rowCls}">
                <td style="text-align:center;">${b.sn}</td>
                <td><b>${escapeHtml(b.name)}</b></td>
                <td>${escapeHtml(b.guardian)}</td>
                <td style="text-align:center;">${escapeHtml(b.mobile)}</td>
                <td style="text-align:center;">${escapeHtml(b.dob)}</td>
                <td style="text-align:center;"><b>${escapeHtml(b.age_str)}</b></td>
                <td>${vList}</td>
            </tr>`;
            }).join("")
            : `<tr><td colspan="7" style="text-align:center; color:#666;">इस श्रेणी में कोई बच्चा देय नहीं है।</td></tr>`;

        const p4RowsHtml = p4List.length
            ? p4List.map(b => {
                const vList = b.vaccines.map(v => `<b>${escapeHtml(v.vaccine)}</b> (${v.delay_days}d)`).join(", ");
                const rowCls = b.max_delay > 365 ? "row-danger" : "";
                return `
            <tr class="${rowCls}">
                <td style="text-align:center;">${b.sn}</td>
                <td><b>${escapeHtml(b.name)}</b></td>
                <td>${escapeHtml(b.guardian)}</td>
                <td style="text-align:center;">${escapeHtml(b.mobile)}</td>
                <td style="text-align:center;">${escapeHtml(b.dob)}</td>
                <td style="text-align:center;"><b>${escapeHtml(b.age_str)}</b></td>
                <td>${vList}</td>
            </tr>`;
            }).join("")
            : `<tr><td colspan="7" style="text-align:center; color:#666;">इस श्रेणी में कोई बड़ा बच्चा/ड्रॉपआउट देय नहीं है।</td></tr>`;

        const syringeText = `0.5ml AD सीरिंज (${syringe05} डोज़ हेतु ~${syr05Buffer} नग), 0.1ml fIPV/BCG सीरिंज (${syringe01} डोज़ हेतु ~${syr01Buffer} नग), ड्रॉपर, विटामिन-ए सिरप व चम्मच साथ रखें।`;

        return `
<div class="header-banner">
    <h1>NATIONAL HEALTH MISSION - UNIVERSAL IMMUNIZATION PROGRAMME</h1>
    <h2>U-WIN Beneficiary Due List: Field Analysis &amp; Operational Micro-Plan</h2>
    <div class="meta-sub">सत्र स्थल: <b>${escapeHtml(meta.site_name || "-")}</b> | ${escapeHtml(meta.facility || "-")} | ड्यू अवधि: <b>${escapeHtml(meta.period || meta.ref_date)}</b></div>
</div>

<div class="info-box">
    <div><strong>राज्य / ज़िला:</strong> ${escapeHtml(meta.state || "-")} / ${escapeHtml(meta.district || "-")}</div>
    <div><strong>ब्लॉक / CHC:</strong> ${escapeHtml(meta.sub_district || "-")} / ${escapeHtml(meta.facility || "-")}</div>
    <div><strong>सत्र स्थल:</strong> ${escapeHtml(meta.site_name || "-")}</div>
    <div><strong>ड्यू अवधि:</strong> ${escapeHtml(meta.period || meta.ref_date)}</div>
    <div><strong>वैक्सीनेटर:</strong> ${escapeHtml(meta.vaccinator || "-")}</div>
    <div><strong>पोर्टल ऑपरेटर:</strong> ${escapeHtml(meta.operator)}</div>
    <div><strong>कुल लाभार्थी:</strong> ${totalBen} (गर्भवती: ${pwCount} | शिशु: ${infCount} | बच्चे: ${todCount + olderCount})</div>
    <div><strong>कुल देय खुराकें:</strong> ${totalDoses} Doses</div>
    <div style="grid-column: 1 / -1;"><strong>ओवरड्यू दर:</strong> ${overdueDoses} Doses (${overduePct}%) | आज देय: ${todayDueDoses}</div>
</div>

<div class="kpi-container">
    <div class="kpi-card" style="background:#eaf2fb; border-color:#99c2ec;">
        <div class="kpi-title">कुल लाभार्थी (Beneficiaries)</div>
        <div class="kpi-value" style="color:#104e8b;">${totalBen}</div>
    </div>
    <div class="kpi-card" style="background:#fef0ea; border-color:#f6b99d;">
        <div class="kpi-title">कुल देय खुराकें (Total Doses)</div>
        <div class="kpi-value" style="color:#b23b00;">${totalDoses}</div>
    </div>
    <div class="kpi-card" style="background:#fdeeee; border-color:#f4a8a8;">
        <div class="kpi-title">समय से लेट (Overdue Doses)</div>
        <div class="kpi-value" style="color:#b21f1f;">${overdueDoses} (${overduePct}%)</div>
    </div>
    <div class="kpi-card" style="background:#fff9e6; border-color:#f2d480;">
        <div class="kpi-title">क्रोनिक ड्रॉपआउट्स (&gt;6 माह लेट)</div>
        <div class="kpi-value" style="color:#9e7800;">${chronicDropouts} बच्चे</div>
    </div>
</div>

<div class="section-title">1. वैक्सीन मांग एवं कोल्ड-चेन आपूर्ति (Vaccine Logistics Plan)</div>
<table>
    <tr>
        <th style="width:5%; text-align:center;">क्र.</th>
        <th style="width:26%;">वैक्सीन का नाम</th>
        <th style="width:12%; text-align:center;">कुल डोज़</th>
        <th style="width:24%;">अनुमानित वाइल (Vials)</th>
        <th style="width:33%;">खुराक विवरण (Dose Breakdown)</th>
    </tr>
    ${vaccineRowsHtml}
</table>
<div style="font-size:10px; color:#854d0e; margin-bottom:12px;">
    * <b>लॉजिस्टिक्स नोट:</b> ${escapeHtml(syringeText)}
</div>

<div class="section-title">2. डेटा त्रुटियां एवं पोर्टल सुधार (Critical Discrepancy Alerts)</div>
<div class="alert-box">
    <ul>
        ${dupListHtml}
        <li><b>अनाम बच्चे:</b> कुल ${unnamedCount} बच्चे 'Baby of [माता]' या 'New Born' नाम से दर्ज हैं। इनके वास्तविक नाम U-WIN पोर्टल पर अपडेट कराएं।</li>
        <li><b>ऑफलाइन बैक-एंट्री सत्यापन:</b> जिन बच्चों के 4 से अधिक टीके एक साथ छूटे हैं (${missed4PlusCount} बच्चे), उनका टीकाकरण कार्ड देखकर दी जा चुकी खुराकों का पोर्टल पर बैक-अपडेट कराएं।</li>
    </ul>
</div>

<div class="page-break"></div>

<div class="section-title">3. प्राथमिकता 1: गर्भवती महिलाएं (Pregnant Women - TD) - कुल ${p1List.length}</div>
<table>
    <tr>
        <th style="width:6%; text-align:center;">क्र.</th>
        <th style="width:24%;">महिला का नाम</th>
        <th style="width:16%; text-align:center;">मोबाइल नंबर</th>
        <th style="width:12%; text-align:center;">टीका</th>
        <th style="width:14%; text-align:center;">देय तारीख</th>
        <th style="width:28%;">विलंब एवं अनुवर्ती स्थिति (Follow-up)</th>
    </tr>
    ${p1RowsHtml}
</table>

<div class="section-title">4. प्राथमिकता 2: 1 वर्ष से कम आयु के शिशु (Infants &lt; 1 yr: Primary Series) - कुल ${p2List.length}</div>
<table>
    <tr>
        <th style="width:5%; text-align:center;">क्र.</th>
        <th style="width:20%;">शिशु का नाम</th>
        <th style="width:16%;">माता / अभिभावक</th>
        <th style="width:14%; text-align:center;">मोबाइल</th>
        <th style="width:11%; text-align:center;">जन्म तिथि</th>
        <th style="width:9%; text-align:center;">आयु</th>
        <th style="width:25%;">बकाया टीके (खुराक एवं देय तारीख)</th>
    </tr>
    ${p2RowsHtml}
</table>

<div class="page-break"></div>

<div class="section-title">5. प्राथमिकता 3: बच्चे 12 से 24 माह (Children 1-2 yrs: Booster-1 / MR-2) - कुल ${p3List.length}</div>
<table>
    <tr>
        <th style="width:5%; text-align:center;">क्र.</th>
        <th style="width:20%;">बच्चे का नाम</th>
        <th style="width:16%;">माता / अभिभावक</th>
        <th style="width:14%; text-align:center;">मोबाइल</th>
        <th style="width:11%; text-align:center;">जन्म तिथि</th>
        <th style="width:9%; text-align:center;">आयु</th>
        <th style="width:25%;">बकाया टीके (खुराक एवं देय तारीख)</th>
    </tr>
    ${p3RowsHtml}
</table>

<div class="section-title">6. प्राथमिकता 4: बड़े बच्चे एवं अति-लंबित ड्रॉपआउट्स (&gt; 2 वर्ष एवं क्रोनिक बैकलॉग) - कुल ${p4List.length}</div>
<table>
    <tr>
        <th style="width:5%; text-align:center;">क्र.</th>
        <th style="width:20%;">बच्चे का नाम</th>
        <th style="width:16%;">माता / अभिभावक</th>
        <th style="width:14%; text-align:center;">मोबाइल</th>
        <th style="width:11%; text-align:center;">जन्म तिथि</th>
        <th style="width:9%; text-align:center;">आयु</th>
        <th style="width:25%;">बकाया टीके (खुराक एवं विलंब)</th>
    </tr>
    ${p4RowsHtml}
</table>

<div class="section-title">7. फील्ड वर्कर्स (ANM व ASHA) के लिए अनिवार्य निर्देश (Field SOP)</div>
<div class="sop-box">
    <ol>
        <li><b>पूर्व-सत्र कॉलिंग (Pre-session Calling):</b> सत्र से पूर्व आशा कार्यकर्ता ड्यू लिस्ट के सभी लाभार्थियों (गर्भवती महिलाओं एवं शिशुओं) को सूचित कर समय से सत्र स्थल पर आने हेतु प्रेरित करें।</li>
        <li><b>ड्रॉपआउट ट्रैकिंग एवं गृह-भ्रमण (Home Visits):</b> लंबे समय से छूटे हुए (क्रोनिक ड्रॉपआउट) बच्चों के परिवारों से आशा कार्यकर्ता व्यक्तिगत गृह-भ्रमण कर टीकाकरण हेतु परामर्श व प्रेरित करें।</li>
        <li><b>ओपन वाइल पॉलिसी (Open Vial Policy):</b> MR एवं BCG वाइल खुलने के 4 घंटे के भीतर ही उपयोग करें। अन्य टीकों पर राष्ट्रीय ओपन वाइल दिशानिर्देशों का पालन करें।</li>
        <li><b>AEFI प्रबंधन:</b> एनाफिलेक्सिस किट (Adrenaline इंजेक्शन) सत्र स्थल पर अनिवार्य रूप से कार्यशील स्थिति में रखें।</li>
        <li><b>U-WIN रियल-टाइम एंट्री:</b> टीका लगते ही लाभार्थी का विवरण उसी दिन U-WIN पोर्टल पर ऑनलाइन दर्ज करें ताकि ड्यू लिस्ट स्वतः अपडेट रहे।</li>
    </ol>
</div>

<table class="sig-table">
    <tr>
        <td style="width:25%;">हस्ताक्षर: एएनएम (ANM)</td>
        <td style="width:25%;">हस्ताक्षर: आशा</td>
        <td style="width:25%;">हस्ताक्षर: सुपरवाइज़र</td>
        <td style="width:25%;">प्रतिहस्ताक्षर: MOIC (${escapeHtml(meta.facility || "CHC")})</td>
    </tr>
</table>`;
    }

    // ------------------------- Calling Helper Table -------------------------
    function buildReminderMessage(meta, b) {
        const vNamesOnly = b.vaccines.map(v => v.vaccine).join(", ");
        const facility = meta.facility || "स्वास्थ्य केंद्र";
        const site = meta.site_name || "सत्र स्थल";
        if (b.priority === "P1") {
            const addressee = (b.guardian && b.guardian !== "-") ? b.guardian : b.name;
            return `नमस्ते ${addressee} जी! ${facility} अंतर्गत ${site} पर दिनांक ${meta.ref_date} को आपका टिटनेस (Td) का टीकाकरण सत्र है। कृपया समय पर पहुंचकर टीका अवश्य लगवाएं।`;
        }
        return `नमस्ते ${b.guardian} जी! ${facility} अंतर्गत ${site} पर दिनांक ${meta.ref_date} को आपके बच्चे '${b.name}' का टीकाकरण सत्र है। देय टीके: ${vNamesOnly}। कृपया समय पर पहुंचकर टीका लगवाएं।`;
    }

    function renderCallingTable() {
        if (!state.meta) return;
        const query = els.callingSearch.value.trim().toLowerCase();
        const prio = els.priorityFilter.value;

        const filtered = state.beneficiaries.filter(b => {
            if (prio !== "ALL" && b.priority !== prio) return false;
            if (!query) return true;
            const vacStr = b.vaccines.map(v => v.vaccine).join(" ").toLowerCase();
            return (
                b.name.toLowerCase().includes(query) ||
                b.guardian.toLowerCase().includes(query) ||
                b.mobile.toLowerCase().includes(query) ||
                b.dob.toLowerCase().includes(query) ||
                vacStr.includes(query)
            );
        });

        const pBadgeMap = {
            P1: "P1: गर्भवती",
            P2: "P2: शिशु",
            P3: "P3: बच्चे",
            P4: "P4: ड्रॉपआउट"
        };

        if (filtered.length === 0) {
            els.callingList.innerHTML = `<div class="empty-calling">कोई लाभार्थी नहीं मिला।</div>`;
            return;
        }

        els.callingList.innerHTML = filtered.map(b => {
            const msg = buildReminderMessage(state.meta, b);
            const digits = b.mobile.replace(/\D/g, "");
            const telHref = digits ? `tel:${escapeHtml(digits)}` : "";
            const waPhone = digits.length === 10 ? `91${digits}` : digits;
            const waUrl = waPhone ? `https://wa.me/${waPhone}?text=${encodeURIComponent(msg)}` : "";
            const vacText = b.vaccines.map(v => `${v.vaccine} (${v.due_date})`).join(", ");
            const delayText = b.max_delay > 0 ? `${b.max_delay} दिन लेट` : "आज देय";
            const delayCls = b.max_delay > 0 ? "delay-chip" : "delay-chip ontime";

            const guardianPart = b.priority === "P1" ? "" : `अभिभावक: ${escapeHtml(b.guardian)} • `;

            return `
            <div class="call-card">
                <div class="call-card-top">
                    <span class="call-name">#${b.sn} ${escapeHtml(b.name)}${b.dob ? ` <span class="call-dob">(${escapeHtml(b.dob)})</span>` : ""}</span>
                    <span class="prio-tag prio-${escapeHtml(b.priority)}">${escapeHtml(pBadgeMap[b.priority] || b.priority)}</span>
                </div>
                <div class="call-meta">
                    ${guardianPart}${escapeHtml(b.age_str)} • ${b.mobile
                        ? `<button type="button" class="phone-copy" data-phone="${escapeHtml(b.mobile)}" title="नंबर कॉपी करें">${escapeHtml(b.mobile)}</button>`
                        : "-"}
                </div>
                <div class="call-vaccines">${escapeHtml(vacText)}</div>
                <div class="call-actions">
                    <span class="${delayCls}">${escapeHtml(delayText)}</span>
                    <div class="action-btns">
                        ${telHref ? `<a class="mini-btn mini-phone" href="${telHref}" title="कॉल करें" aria-label="कॉल करें"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"/></svg></a>` : ""}
                        ${waUrl ? `<a class="mini-btn mini-wa" href="${waUrl}" target="_blank" rel="noopener">WhatsApp</a>` : ""}
                        <button type="button" class="mini-btn mini-copy" data-msg="${escapeHtml(msg)}">Copy</button>
                    </div>
                </div>
            </div>`;
        }).join("");
    }

    // ------------------------- Render & UI Flow -------------------------
    function renderParsedState(meta, beneficiaries, sourceLabel) {
        state.meta = meta;
        state.beneficiaries = beneficiaries;
        state.summary = computeSummary(beneficiaries);
        state.fileName = sourceLabel;

        const innerHtml = buildReportInnerHtml(meta, state.summary);
        els.reportPaper.innerHTML = innerHtml;

        els.fileBadge.textContent = sourceLabel;
        els.fileMetaText.textContent = `${meta.site_name || "सत्र स्थल"} • ${meta.ref_date}`;
        els.statBen.textContent = beneficiaries.length;
        els.statDoses.textContent = state.summary.totalDoses;
        els.statOverdue.textContent = `${state.summary.overdueDoses} (${state.summary.overduePct}%)`;
        els.callingCount.textContent = beneficiaries.length;

        renderCallingTable();

        els.uploadPanel.classList.add("hidden");
        els.resultControls.classList.remove("hidden");
        hideStatus();
    }

    function handleExcelFile(file) {
        if (!file) return;
        if (typeof XLSX === "undefined") {
            showStatus("SheetJS (XLSX) लाइब्रेरी लोड नहीं हुई है। कृपया इंटरनेट कनेक्शन जांचें और पेज रीलोड करें।", "error");
            return;
        }
        if (file.name.startsWith("~$")) {
            showStatus("यह Excel की अस्थायी लॉक फ़ाइल (~$) है। कृपया मुख्य .xlsx फ़ाइल चुनें।", "error");
            return;
        }
        if (!/\.(xlsx|xls)$/i.test(file.name)) {
            showStatus("अमान्य फ़ाइल! कृपया केवल U-WIN Due List की .xlsx या .xls Excel फ़ाइल ही अपलोड करें।", "error");
            els.excelInput.value = "";
            return;
        }

        showStatus(`फ़ाइल पढ़ी जा रही है: ${file.name} ...`, "info");

        const reader = new FileReader();
        reader.onload = function (evt) {
            try {
                const data = new Uint8Array(evt.target.result);
                const workbook = XLSX.read(data, { type: "array" });
                const firstSheetName = workbook.SheetNames && workbook.SheetNames[0];
                const sheet = firstSheetName ? workbook.Sheets[firstSheetName] : null;
                if (!sheet) {
                    throw new Error("एक्सेल फ़ाइल में कोई डेटा शीट नहीं मिली।");
                }
                const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: "" });

                const { meta, beneficiaries } = parseUwinRows(rows);
                state.rawRows = rows;
                renderParsedState(meta, beneficiaries, file.name);
            } catch (err) {
                console.error(err);
                showStatus(`त्रुटि: ${err.message || "एक्सेल फ़ाइल प्रोसेस नहीं हो सकी।"}`, "error");
            }
        };
        reader.onerror = function () {
            showStatus("फ़ाइल पढ़ने में त्रुटि हुई। कृपया दोबारा प्रयास करें।", "error");
        };
        reader.readAsArrayBuffer(file);
    }

    // ------------------------- Demo Data Loader -------------------------
    function loadDemoData() {
        const sampleRows = [
            ["Due list period : 05-Dec-2026 to 05-Dec-2026"],
            ["State: Uttar Pradesh", "", "", "District: Kaushambi", "", "", "", "Sub-district: Kara", "", "", "", "", "Name of Health Facility: CHC Kara"],
            ["Vaccinator: Sunita Devi", "", "", "Site Name: HSC Sirathu (Demo)", "", "", "", "Health Village: Sirathu", "", "", "", "", "Due list period: 05-Dec-2026"],
            ["Beneficiary Type", "Beneficiary Name", "Guardian Name", "DOB", "Mobile No.", "ID Type", "ID Number", "Td", "MR", "OPV", "DPT", "Pentavalent", "PCV", "fIPV", "Rotavirus"],
            ["Pregnant Woman", "Roshni Devi", "Ramesh Kumar", "15/06/2001", "9876543210", "Aadhaar", "XXXX1234", "TD-2", "", "", "", "", "", "", ""],
            ["", "", "", "", "", "", "", "05/12/2026", "", "", "", "", "", "", ""],
            ["Pregnant Woman", "Pooja Verma", "Anil Verma", "20/03/1999", "9876543211", "Aadhaar", "XXXX5678", "TD-2", "", "", "", "", "", "", ""],
            ["", "", "", "", "", "", "", "20/11/2026", "", "", "", "", "", "", ""],
            ["Infant", "Baby of Sunita", "Sunita", "10/08/2026", "9876543212", "RCH ID", "RCH001", "", "", "OPV-2", "", "PENTA-2", "PCV-2", "fIPV-2", "RVV-2"],
            ["", "", "", "", "", "", "", "", "", "05/12/2026", "", "05/12/2026", "05/12/2026", "05/12/2026", "05/12/2026"],
            ["Child", "Aarav Singh", "Manoj Singh", "10/05/2025", "9876543213", "RCH ID", "RCH002", "", "MR-2", "OPV BOOSTER", "DPT BOOSTER-1", "", "PCV BOOSTER", "", ""],
            ["", "", "", "", "", "", "", "", "15/11/2026", "15/11/2026", "15/11/2026", "", "15/11/2026", "", ""],
            ["Child", "Karan Yadav", "Suresh Yadav", "01/04/2023", "9876543214", "RCH ID", "RCH003", "", "MR-2", "OPV BOOSTER", "DPT BOOSTER-1", "", "", "", ""],
            ["", "", "", "", "", "", "", "", "10/10/2025", "10/10/2025", "10/10/2025", "", "", "", ""]
        ];
        const { meta, beneficiaries } = parseUwinRows(sampleRows);
        state.rawRows = sampleRows;
        renderParsedState(meta, beneficiaries, "Demo_UWIN_Sheet.xlsx");
    }

    // ------------------------- Event Listeners -------------------------
    function init() {
        els.btnBrowse.addEventListener("click", e => {
            e.stopPropagation();
            els.excelInput.click();
        });

        els.dropZone.addEventListener("click", () => els.excelInput.click());
        els.dropZone.addEventListener("keydown", e => {
            if (e.key === "Enter" || e.key === " ") {
                e.preventDefault();
                els.excelInput.click();
            }
        });

        els.dropZone.addEventListener("dragover", e => {
            e.preventDefault();
            els.dropZone.classList.add("drag-over");
        });
        els.dropZone.addEventListener("dragleave", () => els.dropZone.classList.remove("drag-over"));
        els.dropZone.addEventListener("drop", e => {
            e.preventDefault();
            els.dropZone.classList.remove("drag-over");
            const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
            if (file) handleExcelFile(file);
        });

        els.excelInput.addEventListener("change", e => {
            const file = e.target.files && e.target.files[0];
            if (file) handleExcelFile(file);
        });

        els.btnDemo.addEventListener("click", loadDemoData);

        function triggerPdfDownload() {
            if (!state.meta) return;
            const originalTitle = document.title;
            const siteClean = sanitizeFilename(state.meta.site_name || "Session");
            const dateClean = sanitizeFilename(state.meta.ref_date);
            document.title = `UWIN_Duelist_${siteClean}_${dateClean}`;
            window.print();
            setTimeout(() => { document.title = originalTitle; }, 500);
        }

        function buildPreviewTabHtml(meta, innerHtml) {
            const siteClean = sanitizeFilename(meta.site_name || "Session");
            const dateClean = sanitizeFilename(meta.ref_date);
            const docTitle = `UWIN_Duelist_${siteClean}_${dateClean}`;

            return `<!DOCTYPE html>
<html lang="hi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${escapeHtml(docTitle)}</title>
<style>
@page { size: A4; margin: 10mm 12mm 12mm 12mm; }
* { box-sizing: border-box; -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
body { font-family: 'Nirmala UI', 'Mangal', 'Noto Sans Devanagari', 'Segoe UI', Arial, sans-serif; font-size: 11px; line-height: 1.45; color: #222; margin: 0; padding: 0 0 24px 0; background: #eef2f6; }
.preview-topbar { position: sticky; top: 0; z-index: 50; background: #ffffff; border-bottom: 1px solid #dbe3ec; padding: 7px 14px; margin-bottom: 12px; }
.preview-topbar-inner { max-width: 210mm; margin: 0 auto; display: flex; align-items: center; justify-content: space-between; gap: 8px; }
.preview-title { font-size: 12.5px; font-weight: 700; color: #184c78; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.preview-actions { display: flex; align-items: center; gap: 6px; flex-shrink: 0; }
.p-btn { border: none; border-radius: 0; width: 30px; height: 30px; padding: 0; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; }
.p-btn-download { background: #184c78; color: #fff; width: auto; padding: 0 11px; gap: 5px; font-size: 12px; font-weight: 600; font-family: inherit; }
.p-btn-download:hover { background: #123b5e; }
.p-btn-close { background: transparent; color: #475569; border: none; width: auto; padding: 0 4px; }
.p-btn-close:hover { color: #0f172a; }
.sheet-wrap { padding: 0 12px; overflow-x: auto; }
.sheet { width: 210mm; min-height: 297mm; margin: 0 auto; background: #fff; padding: 10mm 12mm 12mm 12mm; border: 1px solid #d2d8de; border-radius: 4px; }
.header-banner { background: #184c78; color: #fff; padding: 11px 14px; border-radius: 4px; text-align: center; margin-bottom: 11px; }
.header-banner h1 { margin: 0 0 3px 0; font-size: 15.5px; letter-spacing: 0.5px; font-weight: 700; }
.header-banner h2 { margin: 0 0 4px 0; font-size: 12px; font-weight: 500; color: #e3edf7; }
.header-banner .meta-sub { font-size: 10px; color: #c8dcf0; }
.info-box { background: #f4f8fb; border: 1px solid #d0e0ee; border-radius: 4px; padding: 9px 13px; margin-bottom: 13px; display: grid; grid-template-columns: 1fr 1fr; gap: 5px 16px; font-size: 10.5px; }
.info-box div strong { color: #184c78; }
.kpi-container { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin-bottom: 14px; }
.kpi-card { border: 1px solid #ddd; border-radius: 4px; padding: 8px 6px; text-align: center; }
.kpi-title { font-size: 10px; color: #555; margin-bottom: 3px; font-weight: 600; }
.kpi-value { font-size: 16.5px; font-weight: 700; }
.section-title { font-size: 12px; font-weight: 700; color: #184c78; border-bottom: 1.5px solid #184c78; padding-bottom: 3px; margin: 14px 0 7px 0; }
table { width: 100%; border-collapse: collapse; margin-bottom: 10px; font-size: 10.5px; }
table, th, td { border: 1px solid #d2d8de; }
th { background: #1f497d; color: #fff; padding: 5.5px 7px; font-weight: 700; font-size: 10.5px; text-align: left; }
td { padding: 5px 7px; vertical-align: middle; word-break: break-word; }
tr:nth-child(even) { background-color: #f9fbfd; }
tr { page-break-inside: avoid; }
.alert-box { background: #fff6f4; border: 1px solid #f0bebe; border-radius: 4px; padding: 8px 12px; margin-bottom: 12px; font-size: 10px; color: #8c2020; }
.alert-box ul { margin: 0; padding-left: 16px; }
.alert-box li { margin-bottom: 3px; }
.row-today { background-color: #fffde6 !important; }
.row-danger { background-color: #fff0f0 !important; }
.page-break { page-break-before: always; }
.sop-box { background: #f8fbf9; border: 1px solid #c8e0d0; border-radius: 4px; padding: 8px 12px; margin-top: 10px; font-size: 10px; }
.sop-box ol { margin: 0; padding-left: 16px; }
.sop-box li { margin-bottom: 3px; }
.sig-table { width: 100%; margin-top: 30px; border: none; }
.sig-table td { border: none; border-top: 1.5px solid #666; text-align: center; padding-top: 6px; font-size: 10.5px; font-weight: 700; color: #333; background: transparent !important; }
@media print {
    body { background: #fff; padding: 0; margin: 0; }
    .no-print { display: none !important; }
    .sheet-wrap { padding: 0; overflow: visible; }
    .sheet { width: 100%; min-height: 0; margin: 0; padding: 0; border: none; border-radius: 0; }
}
</style>
</head>
<body>
<header class="preview-topbar no-print">
    <div class="preview-topbar-inner">
        <span class="preview-title">${escapeHtml(meta.site_name || "U-WIN Preview")} • ${escapeHtml(meta.ref_date)}</span>
        <div class="preview-actions">
            <button type="button" class="p-btn p-btn-download" onclick="window.print()"><svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>Download</button>
            <button type="button" id="btn-close-preview" class="p-btn p-btn-close" title="बंद करें" aria-label="बंद करें"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></button>
        </div>
    </div>
</header>
<div class="sheet-wrap">
    <div class="sheet">${innerHtml}</div>
</div>
<script>
(function() {
    var closeBtn = document.getElementById("btn-close-preview");
    if (closeBtn) {
        closeBtn.addEventListener("click", function() {
            window.close();
        });
    }
})();
<\/script>
</body>
</html>`;
        }

        els.btnPrintPdf.addEventListener("click", triggerPdfDownload);

        els.btnPreviewPdf.addEventListener("click", () => {
            if (!state.meta) return;
            const htmlDoc = buildPreviewTabHtml(state.meta, els.reportPaper.innerHTML);
            const blob = new Blob([htmlDoc], { type: "text/html;charset=utf-8" });
            const url = URL.createObjectURL(blob);
            const win = window.open(url, "_blank");
            if (!win) {
                alert("पॉप-अप ब्लॉक है। कृपया ब्राउज़र में Pop-up की अनुमति दें।");
            }
            setTimeout(() => URL.revokeObjectURL(url), 60000);
        });

        els.btnReset.addEventListener("click", () => {
            state.rawRows = null;
            state.meta = null;
            state.beneficiaries = [];
            state.summary = null;
            state.fileName = "";
            els.excelInput.value = "";
            els.resultControls.classList.add("hidden");
            els.uploadPanel.classList.remove("hidden");
            els.reportPaper.innerHTML = "";
            hideStatus();
        });

        els.callingSearch.addEventListener("input", renderCallingTable);
        els.priorityFilter.addEventListener("change", renderCallingTable);

        function copyTextToClipboard(text) {
            if (!text) return Promise.reject();
            if (navigator.clipboard && navigator.clipboard.writeText) {
                return navigator.clipboard.writeText(text).catch(() => fallbackCopy(text));
            }
            return fallbackCopy(text);
        }

        function fallbackCopy(text) {
            return new Promise((resolve, reject) => {
                try {
                    const ta = document.createElement("textarea");
                    ta.value = text;
                    ta.style.position = "fixed";
                    ta.style.opacity = "0";
                    document.body.appendChild(ta);
                    ta.select();
                    document.execCommand("copy");
                    ta.remove();
                    resolve();
                } catch (err) {
                    reject(err);
                }
            });
        }

        els.callingList.addEventListener("click", e => {
            const phoneBtn = e.target.closest(".phone-copy");
            if (phoneBtn) {
                const phone = phoneBtn.getAttribute("data-phone") || "";
                copyTextToClipboard(phone).then(() => {
                    phoneBtn.classList.add("copied");
                    setTimeout(() => {
                        phoneBtn.classList.remove("copied");
                    }, 800);
                });
                return;
            }

            const copyBtn = e.target.closest(".mini-copy");
            if (!copyBtn) return;
            const msg = copyBtn.getAttribute("data-msg") || "";
            copyTextToClipboard(msg).then(() => {
                const old = copyBtn.textContent;
                copyBtn.textContent = "Copied!";
                setTimeout(() => { copyBtn.textContent = old; }, 1200);
            });
        });
    }

    init();
})();
