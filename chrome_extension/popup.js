const MONTH_CN = {
  1: "一月",
  2: "二月",
  3: "三月",
  4: "四月",
  5: "五月",
  6: "六月",
  7: "七月",
  8: "八月",
  9: "九月",
  10: "十月",
  11: "十一月",
  12: "十二月"
};

const state = {
  rows: [],
  months: [],
  fileName: ""
};

const csvFile = document.getElementById("csvFile");
const uploadZone = document.getElementById("uploadZone");
const uploadTitle = document.getElementById("uploadTitle");
const uploadMeta = document.getElementById("uploadMeta");
const monthSelect = document.getElementById("monthSelect");
const generateBtn = document.getElementById("generateBtn");
const statusBox = document.getElementById("statusBox");
const statusText = document.getElementById("statusText");

csvFile.addEventListener("change", async (event) => {
  const [file] = event.target.files || [];
  if (!file) {
    return;
  }

  try {
    setStatus("正在解析 CSV 文件...", "default");
    const rows = await readCsvRows(file);
    if (!rows.length) {
      throw new Error("CSV 文件为空，或列名无法识别。");
    }

    const months = getAvailableMonths(rows);
    if (!months.length) {
      throw new Error("没有识别到“考核月份”列中的有效年月。");
    }

    state.rows = rows;
    state.months = months;
    state.fileName = file.name;

    uploadZone.classList.add("loaded");
    uploadTitle.textContent = file.name;
    uploadMeta.textContent = `已识别 ${rows.length} 条记录`;
    populateMonthOptions(months);
    generateBtn.disabled = false;
    setStatus(`已载入 ${rows.length} 条记录，请选择月份后生成。`, "good");
  } catch (error) {
    state.rows = [];
    state.months = [];
    monthSelect.innerHTML = '<option value="">请重新上传 CSV 文件</option>';
    monthSelect.disabled = true;
    generateBtn.disabled = true;
    uploadZone.classList.remove("loaded");
    uploadTitle.textContent = "点击选择 CSV 文件";
    uploadMeta.textContent = "支持 UTF-8 / GBK / GB18030";
    setStatus(error.message || "CSV 解析失败。", "error");
  }
});

generateBtn.addEventListener("click", async () => {
  const selectedKey = monthSelect.value;
  if (!selectedKey) {
    setStatus("请先选择一个月份。", "error");
    return;
  }

  try {
    const [yearText, monthText] = selectedKey.split("-");
    const year = Number.parseInt(yearText, 10);
    const month = Number.parseInt(monthText, 10);
    const filtered = state.rows.filter((row) => {
      const ym = extractYearMonth(row["考核月份"]);
      return ym && ym.year === year && ym.month === month;
    });

    if (!filtered.length) {
      throw new Error("该月份没有可生成的数据。");
    }

    generateBtn.disabled = true;
    setStatus(`正在生成 ${filtered.length} 份 Excel，请稍候...`, "default");

    const zip = new JSZip();
    for (let index = 0; index < filtered.length; index += 1) {
      const person = filtered[index];
      const { fileName, buffer } = await createWorkbook(person, month, year);
      zip.file(fileName, buffer);
      setStatus(`正在生成第 ${index + 1}/${filtered.length} 份表单...`, "default");
    }

    const zipBlob = await zip.generateAsync({ type: "blob" });
    const monthLabel = `${year}年${MONTH_CN[month] || `${month}月`}`;
    downloadBlob(zipBlob, `${monthLabel}绩效考核表.zip`);
    setStatus(`生成完成，已下载 ${filtered.length} 份表单压缩包。`, "good");
  } catch (error) {
    setStatus(error.message || "生成失败，请检查 CSV 内容。", "error");
  } finally {
    generateBtn.disabled = false;
  }
});

function setStatus(message, tone) {
  statusText.textContent = message;
  statusBox.classList.remove("good", "error");
  if (tone === "good" || tone === "error") {
    statusBox.classList.add(tone);
  }
}

function populateMonthOptions(months) {
  monthSelect.innerHTML = "";
  for (const item of months) {
    const option = document.createElement("option");
    option.value = `${item.year}-${item.month}`;
    option.textContent = `${item.label} (${item.count} 人)`;
    monthSelect.appendChild(option);
  }
  monthSelect.disabled = false;
}

async function readCsvRows(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  const encodings = ["utf-8", "gb18030", "gbk", "gb2312"];
  let bestRows = [];

  for (const encoding of encodings) {
    try {
      const text = new TextDecoder(encoding).decode(bytes);
      const parsed = Papa.parse(text, {
        header: true,
        skipEmptyLines: true
      });
      const rows = (parsed.data || [])
        .map(normalizeRow)
        .filter((row) => Object.values(row).some((value) => String(value || "").trim()));

      if (hasExpectedColumns(rows)) {
        return rows;
      }

      if (rows.length > bestRows.length) {
        bestRows = rows;
      }
    } catch (error) {
      continue;
    }
  }

  return bestRows;
}

function normalizeRow(row) {
  return Object.fromEntries(
    Object.entries(row || {}).map(([key, value]) => [String(key || "").trim(), String(value ?? "").trim()])
  );
}

function hasExpectedColumns(rows) {
  if (!rows.length) {
    return false;
  }
  const sample = rows[0];
  return ["人员", "部门", "考核月份"].every((key) => Object.prototype.hasOwnProperty.call(sample, key));
}

function getAvailableMonths(rows) {
  const counts = new Map();
  for (const row of rows) {
    const ym = extractYearMonth(row["考核月份"]);
    if (!ym) {
      continue;
    }
    const key = `${ym.year}-${ym.month}`;
    counts.set(key, (counts.get(key) || 0) + 1);
  }

  return Array.from(counts.entries())
    .map(([key, count]) => {
      const [yearText, monthText] = key.split("-");
      const year = Number.parseInt(yearText, 10);
      const month = Number.parseInt(monthText, 10);
      return {
        year,
        month,
        count,
        label: `${year}年${MONTH_CN[month] || `${month}月`}`
      };
    })
    .sort((left, right) => (left.year === right.year ? right.month - left.month : right.year - left.year));
}

function extractYearMonth(dateText) {
  const text = String(dateText || "").trim();
  if (!text) {
    return null;
  }

  for (const separator of ["/", "-"]) {
    if (!text.includes(separator)) {
      continue;
    }
    const [yearText, monthText] = text.split(separator);
    const year = Number.parseInt(yearText, 10);
    const month = Number.parseInt(monthText, 10);
    if (!Number.isNaN(year) && !Number.isNaN(month)) {
      return { year, month };
    }
  }

  return null;
}

function extractKpis(person) {
  const items = [];
  for (let index = 1; index <= 7; index += 1) {
    const weightKey = index < 7 ? `占比${index}` : "占比";
    const name = String(person[`考核项${index}`] || "").trim();
    if (!name) {
      continue;
    }
    items.push({
      name,
      weight: String(person[weightKey] || "0").trim() || "0"
    });
  }
  return items;
}

function simplifyDept(dept) {
  const text = String(dept || "").trim();
  if (!text) {
    return "";
  }
  if (text.includes("-")) {
    const parts = text.split("-");
    return String(parts[parts.length - 1] || "").trim();
  }
  return text;
}

function isCoopKpi(text) {
  const keywords = ["配合", "遵守", "规章", "工作汇报", "工作作风", "及时准确", "跨部门", "制度", "领导交付"];
  return keywords.some((keyword) => String(text || "").includes(keyword));
}

async function createWorkbook(person, month, year) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Sheet1");

  worksheet.columns = [
    { key: "A", width: 10 },
    { key: "B", width: 6 },
    { key: "C", width: 15 },
    { key: "D", width: 55 },
    { key: "E", width: 8 },
    { key: "F", width: 8 },
    { key: "G", width: 10 }
  ];

  const monthCn = MONTH_CN[month] || `${month}月`;
  const yearPrefix = year ? `${year}年` : "";
  const name = String(person["人员"] || "未知").trim();
  const dept = simplifyDept(person["部门"]);
  const kpis = extractKpis(person);
  const finalKpis = kpis.length ? kpis : [{ name: "(无考核项)", weight: "1" }];
  const kpiHeaderRow = 4;
  const kpiStartRow = 5;
  const kpiEndRow = kpiStartRow + finalKpis.length - 1;

  const fontTitle = { name: "等线", size: 11, bold: true };
  const fontInfo = { name: "等线", size: 9 };
  const fontHeader = { name: "等线", size: 9, bold: true };
  const fontNormal = { name: "等线", size: 9 };
  const alignCenter = { horizontal: "center", vertical: "middle", wrapText: true };
  const alignLeft = { horizontal: "left", vertical: "middle", wrapText: true };
  const borderAll = {
    top: { style: "thin" },
    left: { style: "thin" },
    bottom: { style: "thin" },
    right: { style: "thin" }
  };

  worksheet.mergeCells("A1:G1");
  worksheet.getCell("A1").value = `${dept}${yearPrefix}${monthCn}绩效考核表`;
  worksheet.getCell("A1").font = fontTitle;
  worksheet.getCell("A1").alignment = alignCenter;
  worksheet.getRow(1).height = 30;

  worksheet.mergeCells("A2:G2");
  worksheet.getCell("A2").value = `员工编号：________________        姓名：${name}       部门：${dept}`;
  worksheet.getCell("A2").font = fontInfo;
  worksheet.getCell("A2").alignment = alignLeft;
  worksheet.getRow(2).height = 22;

  worksheet.mergeCells("A3:G3");
  worksheet.getRow(3).height = 6;

  worksheet.mergeCells(`A${kpiHeaderRow}:A${kpiEndRow}`);
  worksheet.getCell("A4").value = "绩效评分";
  worksheet.getCell("A4").font = fontHeader;
  worksheet.getCell("A4").alignment = alignCenter;
  worksheet.mergeCells(`B${kpiHeaderRow}:B${kpiEndRow}`);

  const headers = ["关键目标", "考核标准", "权重", "评分", "评分说明"];
  const columns = ["C", "D", "E", "F", "G"];
  for (let index = 0; index < columns.length; index += 1) {
    const cell = worksheet.getCell(`${columns[index]}4`);
    cell.value = headers[index];
    cell.font = fontHeader;
    cell.alignment = alignCenter;
  }

  finalKpis.forEach((kpi, index) => {
    const rowNumber = kpiStartRow + index;
    worksheet.getCell(`C${rowNumber}`).value = isCoopKpi(kpi.name) ? "配合完成其他工作" : "完成既定目标";
    worksheet.getCell(`C${rowNumber}`).font = fontNormal;
    worksheet.getCell(`C${rowNumber}`).alignment = alignCenter;

    worksheet.getCell(`D${rowNumber}`).value = kpi.name;
    worksheet.getCell(`D${rowNumber}`).font = fontNormal;
    worksheet.getCell(`D${rowNumber}`).alignment = alignLeft;

    const numericWeight = Number.parseFloat(kpi.weight);
    worksheet.getCell(`E${rowNumber}`).value = Number.isNaN(numericWeight) ? kpi.weight : numericWeight;
    worksheet.getCell(`E${rowNumber}`).font = fontNormal;
    worksheet.getCell(`E${rowNumber}`).alignment = alignCenter;

    const textLen = kpi.name.length;
    const lineCount = Math.max(1, Math.floor(textLen / 40) + (kpi.name.match(/\n/g) || []).length + 1);
    worksheet.getRow(rowNumber).height = Math.max(22, Math.min(80, lineCount * 18));
  });

  applyBorderGrid(worksheet, 4, kpiEndRow, ["A", "B", "C", "D", "E", "F", "G"], borderAll);

  let rowNumber = kpiEndRow + 1;
  const footers = [
    ["评分标准：单项满分均为100分，单项打分需为整数，结果保留到小数点后一位。", 1, 22],
    ["考核要求：在试用期内，需按照部门领导根据岗位职责及工作目标下达的月度绩效任务要求完成工作；若乙方当月绩效未达到试用期绩效标准，视为不符合试用期录用条件。\n", 1, 40],
    ["本人认可并接受以上绩效目标及考核标准.\n\n签字：____________________                                         日期：_______________________", 1, 55]
  ];

  for (const [text, span, height] of footers) {
    worksheet.mergeCells(`B${rowNumber}:G${rowNumber}`);
    const cell = worksheet.getCell(`B${rowNumber}`);
    cell.value = text;
    cell.font = fontNormal;
    cell.alignment = alignLeft;
    worksheet.getRow(rowNumber).height = height;
    rowNumber += span;
  }

  const interviewStart = rowNumber;
  const interviewSections = [
    ["考核上级评语：\n签字：____________________                                         日期：_______________________", 2, 40],
    ["员工意见：\n签字：____________________                                         日期：_______________________", 2, 40],
    ["考核上级的主管领导评语：\n签字：____________________                                         日期：_______________________", 2, 40],
    ["面谈说明：\n1.若员工与考核上级意见一致，双方签字确认后，由考核上级提交至人力资源部备案；\n2.若员工与考核上级意见不一致，由考核上级将结果反馈至人力资源部，由人力资源部提交考核上级的主管领导进行复议，最终由员工签字认可。", 1, 55]
  ];

  for (const [text, span, height] of interviewSections) {
    const endRow = rowNumber + span - 1;
    worksheet.mergeCells(`B${rowNumber}:G${endRow}`);
    const cell = worksheet.getCell(`B${rowNumber}`);
    cell.value = text;
    cell.font = fontNormal;
    cell.alignment = alignLeft;
    for (let row = rowNumber; row <= endRow; row += 1) {
      worksheet.getRow(row).height = height;
    }
    rowNumber = endRow + 1;
  }

  const interviewEnd = rowNumber - 1;
  worksheet.mergeCells(`A${interviewStart}:A${interviewEnd}`);
  worksheet.getCell(`A${interviewStart}`).value = "绩效面谈";
  worksheet.getCell(`A${interviewStart}`).font = fontHeader;
  worksheet.getCell(`A${interviewStart}`).alignment = alignCenter;

  worksheet.pageSetup = {
    orientation: "portrait",
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5 }
  };

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    fileName: `${name}-${monthCn}绩效考核表.xlsx`,
    buffer
  };
}

function applyBorderGrid(worksheet, startRow, endRow, columns, border) {
  for (let row = startRow; row <= endRow; row += 1) {
    for (const column of columns) {
      worksheet.getCell(`${column}${row}`).border = border;
    }
  }
}

function downloadBlob(blob, filename) {
  const link = document.createElement("a");
  const url = URL.createObjectURL(blob);
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
