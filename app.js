// 广西工资合并工具 · JavaScript
// 纯前端实现：读 Excel + 计算 + 输出 Excel

// ==================== 配置 ====================
const CONFIG = {
    // 4 个表的列名（key 是固定标识，value 是中文列名）
    perf: {
        id: "员工编号",
        hire_date: "入职时间",
        type: "员工类型",
        perf: "业绩金额",
        deals: "进件数",
    },
    social: {
        id: "员工编号",
        comp_yanglao: "企业养老",
        comp_yiliao: "企业医疗",
        comp_dae: "大额医疗互助保险",
        comp_shiye: "企业失业",
        comp_gongshang: "企业工伤",
        comp_zhufang: "企业住房",
        comp_total: "企业社保合计",
        pers_yanglao: "个人养老",
        pers_yiliao: "个人医疗",
        pers_hulibu: "长期护理保险",
        pers_shiye: "个人失业",
        pers_gongjijin: "个人公积金",
        pers_total: "个人社保合计",
    },
    tax: {
        id: "员工编号",
        cumulative_income: "累计收入额",
        hire_month: "入职月份",
        cumulative_deduct: "累计减除费用",
        cumulative_special: "累计专项扣除",
        deduct_child_edu: "累计子女教育支出扣除",
        deduct_parent: "累计赡养老人支出扣除",
        deduct_continue_edu: "累计继续教育支出扣除",
        deduct_house_loan: "累计住房贷款利息支出扣除",
        deduct_house_rent: "累计住房租金支出扣除",
        deduct_baby_care: "累计婴幼儿照护费用",
        pers_pension: "个人养老金",
        cumulative_paid: "累计已预缴税额",
        taxable: "应纳税所得额",
        rate: "税率",
        quick_deduct: "速扣数",
        year_total_should_pay: "年度累计应纳税额",
        year_total_paid: "年度累计已缴税额",
        month_should_pay: "当月应缴税额",
    },
    attend: {
        id: "员工编号",
        attend_days: "出勤天数",
        sick: "事假",
        bing: "病假",
        nian: "年假",
        hun: "婚假",
        sang: "丧假",
        chan: "产假",
    },

    // 业绩梯度表
    gradients: {
        "自主招聘人员": {
            base: [[0, 400000, 0], [400001, 1000000, 1500], [1000001, 1600000, 2000], [1600001, 999999999, 2500]],
            rate: [[0, 1000000, 0.005], [1000001, 1600000, 0.0055], [1600001, 999999999, 0.006]],
        },
        "辅助及专职购车人员": {
            base: [[0, 400000, 2000], [400001, 1000000, 2000], [1000001, 1600000, 2500], [1600001, 999999999, 2500]],
            rate: [[0, 400000, 0], [400001, 1600000, 0.005], [1600001, 999999999, 0.0055]],
        },
    },

    MIN_WAGE: 2200,
    STANDARD_DAYS: 21.75,

    FORBIDDEN: ["姓名", "身份证", "卡号", "银行"],

    // 输出列定义：(列名, 颜色, 列宽, 分组)
    // 颜色：blue/orange/green/yellow
    outputColumns: [
        ["序号", "blue", 6, null],
        ["员工编号", "blue", 10, null],
        ["入职时间", "blue", 12, null],
        ["员工类型", "blue", 16, null],
        ["业绩金额", "orange", 12, null],
        ["进件数", "orange", 8, null],
        ["底薪", "blue", 10, null],
        ["出勤天数", "blue", 10, null],
        ["事假", "orange", 8, "请假"],
        ["病假", "orange", 8, "请假"],
        ["年假", "orange", 8, "请假"],
        ["婚假", "orange", 8, "请假"],
        ["丧假", "orange", 8, "请假"],
        ["产假", "orange", 8, "请假"],
        ["应发基本工资", "blue", 14, null],
        ["提成系数", "blue", 10, null],
        ["提成金额", "blue", 12, null],
        ["市场费用", "blue", 12, null],
        ["补最低工资", "blue", 12, null],
        ["其他补贴", "orange", 12, null],
        ["其他扣减", "orange", 12, null],
        ["应发工资", "blue", 12, null],
        ["企业养老", "green", 12, "企业社保"],
        ["企业医疗", "green", 12, "企业社保"],
        ["大额医疗互助保险", "green", 14, "企业社保"],
        ["企业失业", "green", 12, "企业社保"],
        ["企业工伤", "green", 12, "企业社保"],
        ["企业住房", "green", 12, "企业社保"],
        ["企业社保合计", "green", 12, null],
        ["个人养老", "green", 12, "个人社保"],
        ["个人医疗", "green", 12, "个人社保"],
        ["长期护理保险", "green", 12, "个人社保"],
        ["个人失业", "green", 12, "个人社保"],
        ["个人公积金", "green", 12, "个人社保"],
        ["个人社保合计", "green", 12, null],
        ["累计收入额", "yellow", 14, "个税"],
        ["入职月份", "yellow", 10, "个税"],
        ["累计减除费用", "yellow", 14, "个税"],
        ["累计专项扣除", "yellow", 14, "个税"],
        ["累计子女教育支出扣除", "yellow", 16, "个税"],
        ["累计赡养老人支出扣除", "yellow", 16, "个税"],
        ["累计继续教育支出扣除", "yellow", 16, "个税"],
        ["累计住房贷款利息支出扣除", "yellow", 18, "个税"],
        ["累计住房租金支出扣除", "yellow", 16, "个税"],
        ["累计婴幼儿照护费用", "yellow", 16, "个税"],
        ["个人养老金", "yellow", 14, "个税"],
        ["累计已预缴税额", "yellow", 14, "个税"],
        ["应纳税所得额", "yellow", 14, "个税"],
        ["税率", "yellow", 10, "个税"],
        ["速扣数", "yellow", 10, "个税"],
        ["年度累计应纳税额", "yellow", 16, "个税"],
        ["年度累计已缴税额", "yellow", 16, "个税"],
        ["当月应缴税额", "yellow", 14, "个税"],
        ["实发工资", "blue", 12, null],
        ["备注", "blue", 30, null],
    ],

    // 颜色
    colors: {
        blue: "FF4472C4",
        orange: "FFED7D31",
        green: "FF70AD47",
        yellow: "FFFFC000",
    },

    // 分组
    groups: {
        "请假": { start: "事假", end: "产假" },
        "企业社保": { start: "企业养老", end: "企业住房" },
        "个人社保": { start: "个人养老", end: "个人公积金" },
        "个税": { start: "累计收入额", end: "当月应缴税额" },
    },
};

// ==================== 全局状态 ====================
const STATE = {
    files: { perf: null, social: null, tax: null, attend: null },
    parsedData: null,
};

// ==================== 工具函数 ====================
function colIdx(name) {
    return CONFIG.outputColumns.findIndex(c => c[0] === name) + 1;
}

function colLetter(name) {
    const idx = colIdx(name);
    if (idx <= 0) return null;
    let result = "";
    let n = idx;
    while (n > 0) {
        const r = (n - 1) % 26;
        result = String.fromCharCode(65 + r) + result;
        n = Math.floor((n - 1) / 26);
    }
    return result;
}

function checkForbidden(headers, fileName) {
    for (const h of headers) {
        if (!h) continue;
        for (const kw of CONFIG.FORBIDDEN) {
            if (String(h).includes(kw)) {
                throw new Error(`拒绝：${fileName} 含禁止字段 "${h}"（含关键词 "${kw}"）。请用员工编号替代姓名/身份证/卡号。`);
            }
        }
    }
}

function getGradValue(perf, empType, kind) {
    perf = perf || 0;
    const table = CONFIG.gradients[empType];
    if (!table) return 0;
    for (const [low, high, val] of table[kind]) {
        if (low <= perf && perf <= high) return val;
    }
    return 0;
}

function round2(n) {
    return Math.round((n + Number.EPSILON) * 100) / 100;
}

// ==================== 读取 Excel ====================
async function readExcelFile(file) {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });

    if (json.length === 0) return { headers: [], data: [] };

    const headers = json[0].map(h => (h ? String(h).trim() : ""));
    const data = [];
    for (let i = 1; i < json.length; i++) {
        const row = json[i];
        if (row.every(c => c === null || c === "")) continue;
        const record = {};
        for (let j = 0; j < headers.length; j++) {
            if (headers[j]) record[headers[j]] = row[j];
        }
        data.push(record);
    }
    return { headers, data };
}

async function parseTable(file, colMap, fileName) {
    const { headers, data } = await readExcelFile(file);
    checkForbidden(headers, fileName);

    if (!headers.includes(colMap.id)) {
        throw new Error(`${fileName} 缺"${colMap.id}"列`);
    }

    const result = {};
    for (const row of data) {
        const empId = String(row[colMap.id] || "").trim();
        if (!empId) continue;
        const record = { _id: empId, [colMap.id]: empId };
        for (const [key, colName] of Object.entries(colMap)) {
            if (key === "id") continue;
            if (colName in row) {
                record[key] = row[colName];
            }
        }
        result[empId] = record;
    }
    return result;
}

// ==================== 计算 ====================
function computeAll(perfData, socialData, taxData, attendData) {
    const allIds = new Set([
        ...Object.keys(perfData),
        ...Object.keys(socialData),
        ...Object.keys(taxData),
        ...Object.keys(attendData),
    ]);

    const rows = [];
    for (const empId of [...allIds].sort()) {
        const perf = perfData[empId];
        const social = socialData[empId];
        const tax = taxData[empId];
        const attend = attendData[empId];

        const notes = [];
        if (!perf) notes.push("业绩表无此人");
        if (!social) notes.push("社保表无此人");
        if (!tax) notes.push("个税表无此人");
        if (!attend) notes.push("考勤表无此人");

        rows.push({
            empId,
            perf: perf || {},
            social: social || {},
            tax: tax || {},
            attend: attend || {},
            notes: notes.join("; "),
        });
    }
    return rows;
}

// ==================== 生成 Excel 输出 ====================
async function generateOutput(rows, customerName, payPeriod) {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("明细");

    // 标题区
    const lastColLetter = colLetter(CONFIG.outputColumns[CONFIG.outputColumns.length - 1][0]);
    sheet.mergeCells(`A1:${lastColLetter}1`);
    const titleCell = sheet.getCell("A1");
    titleCell.value = `${customerName || ""} · 工资合并明细${payPeriod ? " · " + payPeriod : ""}`;
    titleCell.font = { name: "微软雅黑", bold: true, color: { argb: "FF1F4E79" }, size: 14 };
    titleCell.alignment = { horizontal: "center", vertical: "middle" };
    sheet.getRow(1).height = 28;

    // 表头（第 3 行）
    const HEADER_ROW = 3;
    CONFIG.outputColumns.forEach(([name, color, width], idx) => {
        const cell = sheet.getRow(HEADER_ROW).getCell(idx + 1);
        cell.value = name;
        cell.font = { name: "微软雅黑", bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: CONFIG.colors[color] } };
        cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
        cell.border = {
            top: { style: "thin", color: { argb: "FFBFBFBF" } },
            left: { style: "thin", color: { argb: "FFBFBFBF" } },
            bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
            right: { style: "thin", color: { argb: "FFBFBFBF" } },
        };
        sheet.getColumn(idx + 1).width = width;
    });
    sheet.getRow(HEADER_ROW).height = 36;

    // 数据行
    const DATA_START = HEADER_ROW + 1;
    rows.forEach((row, rIdx) => {
        const excelRow = DATA_START + rIdx;
        const sheetRow = sheet.getRow(excelRow);
        const seq = rIdx + 1;

        const perf = row.perf;
        const social = row.social;
        const tax = row.tax;
        const attend = row.attend;

        const perfAmt = perf[CONFIG.perf.perf] || 0;
        const deals = perf[CONFIG.perf.deals] || 0;
        const empType = perf[CONFIG.perf.type] || "";
        const hireDate = perf[CONFIG.perf.hire_date] || "";

        const sick = attend[CONFIG.attend.sick] || 0;
        const bing = attend[CONFIG.attend.bing] || 0;
        const nian = attend[CONFIG.attend.nian] || 0;
        const hun = attend[CONFIG.attend.hun] || 0;
        const sang = attend[CONFIG.attend.sang] || 0;
        const chan = attend[CONFIG.attend.chan] || 0;

        CONFIG.outputColumns.forEach(([name, color, _width, group], cIdx) => {
            const cell = sheetRow.getCell(cIdx + 1);
            cell.font = { name: "微软雅黑", size: 10 };
            cell.border = {
                top: { style: "thin", color: { argb: "FFBFBFBF" } },
                left: { style: "thin", color: { argb: "FFBFBFBF" } },
                bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
                right: { style: "thin", color: { argb: "FFBFBFBF" } },
            };

            if (name === "序号") {
                cell.value = seq;
                cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (name === CONFIG.perf.id) {
                cell.value = row.empId;
                cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (name === CONFIG.perf.hire_date) {
                cell.value = hireDate;
                cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (name === CONFIG.perf.type) {
                cell.value = empType;
                cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (name === CONFIG.perf.perf) {
                cell.value = perfAmt;
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === CONFIG.perf.deals) {
                cell.value = deals;
                cell.numFmt = "0";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "底薪") {
                cell.value = {
                    formula: `IF(${colLetter(CONFIG.perf.type)}${excelRow}="自主招聘人员",IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=400000,0,IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1000000,1500,IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1600000,2000,2500))),IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=400000,2000,IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1000000,2000,IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1600000,2500,2500))))`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "出勤天数") {
                const sa = colLetter(CONFIG.attend.sick);
                const bi = colLetter(CONFIG.attend.bing);
                const ni = colLetter(CONFIG.attend.nian);
                const hu = colLetter(CONFIG.attend.hun);
                const sg = colLetter(CONFIG.attend.sang);
                const ch = colLetter(CONFIG.attend.chan);
                cell.value = {
                    formula: `21.75-IFERROR(${sa}${excelRow},0)-IFERROR(${bi}${excelRow},0)-IFERROR(${ni}${excelRow},0)-IFERROR(${hu}${excelRow},0)-IFERROR(${sg}${excelRow},0)-IFERROR(${ch}${excelRow},0)`,
                };
                cell.numFmt = "0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if ([CONFIG.attend.sick, CONFIG.attend.bing, CONFIG.attend.nian, CONFIG.attend.hun, CONFIG.attend.sang, CONFIG.attend.chan].includes(name)) {
                cell.value = attend[name] !== undefined ? attend[name] : "";
                cell.numFmt = "0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "应发基本工资") {
                cell.value = {
                    formula: `ROUND(${colLetter("底薪")}${excelRow}/21.75*${colLetter("出勤天数")}${excelRow},2)`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "提成系数") {
                cell.value = {
                    formula: `IF(${colLetter(CONFIG.perf.type)}${excelRow}="自主招聘人员",IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1000000,0.005,IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1600000,0.0055,0.006)),IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=400000,0,IF(${colLetter(CONFIG.perf.perf)}${excelRow}<=1600000,0.005,0.0055)))`,
                };
                cell.numFmt = "0.0000";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "提成金额") {
                cell.value = {
                    formula: `ROUND(${colLetter(CONFIG.perf.perf)}${excelRow}*${colLetter("提成系数")}${excelRow},2)`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "市场费用") {
                cell.value = {
                    formula: `IFERROR(MAX(${colLetter(CONFIG.perf.perf)}${excelRow}*0.003,${colLetter(CONFIG.perf.deals)}${excelRow}*300),0)`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "补最低工资") {
                cell.value = {
                    formula: `IF(AND(IFERROR(${colLetter(CONFIG.attend.sick)}${excelRow},0)=0,(${colLetter("应发基本工资")}${excelRow}+${colLetter("提成金额")}${excelRow})<2200),2200-${colLetter("应发基本工资")}${excelRow}-${colLetter("提成金额")}${excelRow},0)`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "其他补贴" || name === "其他扣减") {
                cell.value = "";
                cell.font = { name: "微软雅黑", italic: true, color: { argb: "FF999999" }, size: 9 };
                cell.alignment = { horizontal: "center", vertical: "middle" };
            } else if (name === "应发工资") {
                cell.value = {
                    formula: `${colLetter("应发基本工资")}${excelRow}+${colLetter("提成金额")}${excelRow}+${colLetter("市场费用")}${excelRow}+${colLetter("补最低工资")}${excelRow}+IFERROR(${colLetter("其他补贴")}${excelRow},0)+IFERROR(${colLetter("其他扣减")}${excelRow},0)`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "实发工资") {
                cell.value = {
                    formula: `${colLetter("应发工资")}${excelRow}-IFERROR(${colLetter(CONFIG.social.pers_total)}${excelRow},0)-IFERROR(${colLetter(CONFIG.tax.month_should_pay)}${excelRow},0)`,
                };
                cell.numFmt = "#,##0.00";
                cell.alignment = { horizontal: "right", vertical: "middle" };
            } else if (name === "备注") {
                cell.value = row.notes || "";
                cell.alignment = { horizontal: "left", vertical: "middle" };
            } else if (Object.values(CONFIG.social).includes(name)) {
                const key = Object.keys(CONFIG.social).find(k => CONFIG.social[k] === name);
                const val = social[key];
                cell.value = val !== undefined ? val : "";
                if (typeof val === "number") {
                    cell.numFmt = "#,##0.00";
                    cell.alignment = { horizontal: "right", vertical: "middle" };
                } else {
                    cell.alignment = { horizontal: "center", vertical: "middle" };
                }
            } else if (Object.values(CONFIG.tax).includes(name)) {
                const key = Object.keys(CONFIG.tax).find(k => CONFIG.tax[k] === name);
                const val = tax[key];
                cell.value = val !== undefined ? val : "";
                if (typeof val === "number") {
                    cell.numFmt = "#,##0.00";
                    cell.alignment = { horizontal: "right", vertical: "middle" };
                } else {
                    cell.alignment = { horizontal: "center", vertical: "middle" };
                }
            }
        });
    });

    // 冻结
    sheet.views = [{ state: "frozen", xSplit: colIdx(CONFIG.perf.type), ySplit: DATA_START }];

    // 分组（outline）
    Object.entries(CONFIG.groups).forEach(([groupName, info]) => {
        const startIdx = colIdx(info.start);
        const endIdx = colIdx(info.end);
        for (let c = startIdx; c <= endIdx; c++) {
            sheet.getColumn(c).outlineLevel = 1;
        }
        sheet.getColumn(startIdx).collapsed = true;
    });

    // ====== 提成系数表 ======
    const gradSheet = workbook.addWorksheet("提成系数表");
    gradSheet.mergeCells("A1:D1");
    const gradTitle = gradSheet.getCell("A1");
    gradTitle.value = "提成系数表 · 自主招 + 辅助";
    gradTitle.font = { name: "微软雅黑", bold: true, color: { argb: "FF1F4E79" }, size: 14 };
    gradTitle.alignment = { horizontal: "center", vertical: "middle" };

    ["业绩下限", "业绩上限", "底薪(元)", "提成系数"].forEach((h, idx) => {
        const cell = gradSheet.getRow(3).getCell(idx + 1);
        cell.value = h;
        cell.font = { name: "微软雅黑", bold: true };
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
        cell.alignment = { horizontal: "center", vertical: "middle" };
        cell.border = {
            top: { style: "thin" }, left: { style: "thin" }, bottom: { style: "thin" }, right: { style: "thin" },
        };
    });

    const zizhao = [
        [0, 400000, 0, 0.005],
        [400001, 1000000, 1500, 0.005],
        [1000001, 1600000, 2000, 0.0055],
        [1600001, 999999999, 2500, 0.006],
    ];
    zizhao.forEach((row, rIdx) => {
        row.forEach((val, cIdx) => {
            const cell = gradSheet.getRow(4 + rIdx).getCell(cIdx + 1);
            cell.value = val;
            cell.alignment = { horizontal: "center" };
            cell.border = {
                top: { style: "thin" }, left: { style: "thin" }, bottom: { style: "thin" }, right: { style: "thin" },
            };
            if (cIdx === 3) cell.numFmt = "0.0000";
        });
    });

    const fuzhu = [
        [0, 400000, 2000, 0],
        [400001, 1000000, 2000, 0.005],
        [1000001, 1600000, 2500, 0.005],
        [1600001, 999999999, 2500, 0.0055],
    ];
    fuzhu.forEach((row, rIdx) => {
        row.forEach((val, cIdx) => {
            const cell = gradSheet.getRow(9 + rIdx).getCell(cIdx + 1);
            cell.value = val;
            cell.alignment = { horizontal: "center" };
            cell.border = {
                top: { style: "thin" }, left: { style: "thin" }, bottom: { style: "thin" }, right: { style: "thin" },
            };
            if (cIdx === 3) cell.numFmt = "0.0000";
        });
    });

    // ====== 汇总 ======
    const sumSheet = workbook.addWorksheet("汇总");
    sumSheet.mergeCells("A1:B1");
    const sumTitle = sumSheet.getCell("A1");
    sumTitle.value = "工资合并汇总";
    sumTitle.font = { name: "微软雅黑", bold: true, color: { argb: "FF1F4E79" }, size: 14 };
    sumTitle.alignment = { horizontal: "center", vertical: "middle" };

    const DATA_END = DATA_START + rows.length - 1;
    const summaryItems = [
        ["员工人数", `COUNTA(${colLetter(CONFIG.perf.id)}${DATA_START}:${colLetter(CONFIG.perf.id)}${DATA_END})`, "int"],
        ["应发基本工资总额", `SUM(${colLetter("应发基本工资")}${DATA_START}:${colLetter("应发基本工资")}${DATA_END})`, "money"],
        ["提成金额总额", `SUM(${colLetter("提成金额")}${DATA_START}:${colLetter("提成金额")}${DATA_END})`, "money"],
        ["市场费用总额", `SUM(${colLetter("市场费用")}${DATA_START}:${colLetter("市场费用")}${DATA_END})`, "money"],
        ["补最低工资总额", `SUM(${colLetter("补最低工资")}${DATA_START}:${colLetter("补最低工资")}${DATA_END})`, "money"],
        ["应发工资总额", `SUM(${colLetter("应发工资")}${DATA_START}:${colLetter("应发工资")}${DATA_END})`, "money"],
        ["实发工资总额", `SUM(${colLetter("实发工资")}${DATA_START}:${colLetter("实发工资")}${DATA_END})`, "money"],
    ];

    summaryItems.forEach(([k, formula, kind], idx) => {
        const rIdx = 3 + idx;
        const kCell = sumSheet.getRow(rIdx).getCell(1);
        kCell.value = k;
        kCell.font = { name: "微软雅黑", size: 10 };
        kCell.alignment = { horizontal: "left", indent: 1 };

        const vCell = sumSheet.getRow(rIdx).getCell(2);
        vCell.value = { formula };
        vCell.font = { name: "微软雅黑", size: 10 };
        if (kind === "money") {
            vCell.numFmt = "#,##0.00";
            vCell.alignment = { horizontal: "right" };
        } else {
            vCell.numFmt = "#,##0";
            vCell.alignment = { horizontal: "center" };
        }
    });

    sumSheet.getColumn(1).width = 24;
    sumSheet.getColumn(2).width = 18;

    // 生成 buffer 并触发下载
    const buffer = await workbook.xlsx.writeBuffer();
    const filename = `${customerName || "工资"}_${payPeriod || new Date().toISOString().slice(0, 7)}_工资合并结果.xlsx`;
    saveAs(new Blob([buffer], { type: "application/octet-stream" }), filename);
    return filename;
}

// ==================== UI ====================
function setupUpload() {
    const types = ["perf", "social", "tax", "attend"];
    types.forEach(type => {
        const input = document.getElementById(`file${type.charAt(0).toUpperCase() + type.slice(1)}`);
        const status = document.getElementById(`status${type.charAt(0).toUpperCase() + type.slice(1)}`);
        const item = input.closest(".upload-item");

        input.addEventListener("change", e => {
            const file = e.target.files[0];
            if (file) {
                STATE.files[type] = file;
                status.textContent = `✓ ${file.name}`;
                item.classList.add("loaded");
                checkAllLoaded();
            }
        });
    });
}

function checkAllLoaded() {
    const allLoaded = Object.values(STATE.files).every(f => f !== null);
    document.getElementById("generateBtn").disabled = !allLoaded;
}

function showProgress(msg) {
    const progress = document.getElementById("progress");
    progress.textContent = msg;
    progress.classList.remove("hidden");
}

function showResult(msg, isSuccess = true) {
    const result = document.getElementById("result");
    result.textContent = msg;
    result.className = `result ${isSuccess ? "success" : "error"}`;
    result.classList.remove("hidden");
}

// ==================== 入口 ====================
document.addEventListener("DOMContentLoaded", () => {
    setupUpload();

    document.getElementById("generateBtn").addEventListener("click", async () => {
        const btn = document.getElementById("generateBtn");
        btn.disabled = true;
        document.getElementById("result").classList.add("hidden");

        try {
            const customerName = document.getElementById("customerName").value.trim();
            const payPeriod = document.getElementById("payPeriod").value.trim();

            showProgress("📖 读业绩表...");
            const perfData = await parseTable(STATE.files.perf, CONFIG.perf, "业绩表");
            showProgress("📖 读社保表...");
            const socialData = await parseTable(STATE.files.social, CONFIG.social, "社保表");
            showProgress("📖 读个税表...");
            const taxData = await parseTable(STATE.files.tax, CONFIG.tax, "个税表");
            showProgress("📖 读考勤表...");
            const attendData = await parseTable(STATE.files.attend, CONFIG.attend, "考勤表");

            showProgress("🧮 计算中...");
            const rows = computeAll(perfData, socialData, taxData, attendData);

            showProgress("📊 生成 Excel...");
            const filename = await generateOutput(rows, customerName, payPeriod);

            showProgress("");
            showResult(`✅ 生成成功！文件已下载：${filename}\n共处理 ${rows.length} 人`, true);
        } catch (e) {
            showProgress("");
            showResult(`❌ ${e.message}`, false);
            console.error(e);
        } finally {
            btn.disabled = false;
        }
    });
});