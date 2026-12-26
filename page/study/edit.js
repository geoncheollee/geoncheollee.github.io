"use strict";

const spreadsheetNS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const relationshipNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const categorySheetName = "카테고리";
const workbookFile = "xl/workbook.xml";
const workbookRelationsFile = "xl/_rels/workbook.xml.rels";
const editors = new Set([8624096]); // geoncheollee
const repository = "geoncheollee/geoncheollee.github.io";
const workbookPath = "page/study/study-records.xlsx";
const contents = `/repos/${repository}/contents/${workbookPath}`;
const branch = "main";
const tokenStorageKey = "study.editor.github-token";

const studyFields = [
  { name: "발표 제목", required: true, wide: true },
  { name: "발표자", label: "담당자", required: true },
  { name: "대표 분야", label: "카테고리" },
  { name: "기술 태그", wide: true },
  { name: "세부 내용", multiline: true },
  { name: "자료 링크", multiline: true },
  { name: "스터디 연도", required: true },
  { name: "회차", required: true },
  { name: "원본 날짜", label: "날짜", type: "date" },
  { name: "기록 유형", options: ["발표", "공통 논의"] },
];

const byId = id => document.getElementById(id);
const tokenInput = byId("githubToken");
const rememberToken = byId("rememberToken");
const forgetToken = byId("forgetToken");
const gitDialog = byId("gitDialog");
const gitSettings = byId("gitSettings");
const params = new URLSearchParams(location.search);
let recordId = params.get("id");
let mode = recordId ? "edit" : params.get("mode");
let token = "";
let snapshot;
let connecting = false;

function readRememberedToken() {
  try {
    return sessionStorage.getItem(tokenStorageKey) ?? "";
  } catch {
    return "";
  }
}

function setRememberedToken(value) {
  try {
    if (value) sessionStorage.setItem(tokenStorageKey, value);
    else sessionStorage.removeItem(tokenStorageKey);
    return true;
  } catch {
    return false;
  }
}

function refreshTokenControls() {
  const remembered = Boolean(readRememberedToken());
  tokenInput.placeholder = remembered ? "기억한 토큰 사용" : "";
  forgetToken.hidden = !remembered && !token;
}

function status(message, error = false) {
  const output = byId(gitDialog.open ? "connectStatus" : "status");
  output.textContent = message;
  output.toggleAttribute("data-error", error);
}

function showSettings() {
  if (gitDialog.open) return;
  refreshTokenControls();
  byId("connectStatus").textContent = "";
  gitDialog.showModal();
  tokenInput.focus();
}

async function github(path, accessToken, body) {
  const response = await fetch("https://api.github.com" + path, {
    method: body ? "PUT" : "GET",
    headers: {
      Accept: "application/vnd.github+json",
      Authorization: "Bearer " + accessToken,
      ...(body ? { "Content-Type": "application/json" } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
    cache: "no-store",
    redirect: "error",
    credentials: "omit",
  });
  if (response.ok) return response.json();
  if (response.status === 401) {
    if (readRememberedToken() === accessToken) setRememberedToken("");
    refreshTokenControls();
    throw new Error("토큰이 올바르지 않거나 만료됐습니다. 새 토큰으로 연결해 주세요.");
  }
  if (body && response.status === 409) throw new Error("다른 변경이 먼저 저장됐습니다. 입력한 내용을 복사한 뒤 페이지를 다시 열어 주세요.");
  if (response.status === 403 || response.status === 404) throw new Error("저장소 접근 권한을 확인해 주세요. 토큰에 이 저장소의 Contents 쓰기 권한이 필요합니다.");
  throw new Error(`GitHub 요청에 실패했습니다. (HTTP ${response.status})`);
}

async function readXml(zip, path) {
  const file = zip.file(path);
  if (!file) throw new Error("엑셀 파일에서 필요한 항목을 찾지 못했습니다.");
  const source = (await file.async("string")).replace(/^\uFEFF/, "");
  const xml = new DOMParser().parseFromString(source, "application/xml");
  if (xml.querySelector("parsererror")) throw new Error("엑셀 파일을 읽을 수 없습니다.");
  return xml;
}

const elements = (parent, name) => Array.from(parent.getElementsByTagNameNS(spreadsheetNS, name));
const cells = row => Array.from(row.children).filter(node => node.localName === "c" && node.namespaceURI === spreadsheetNS);
const columnOf = cell => cell.getAttribute("r").match(/^[A-Z]+/)?.[0];
const columnNumber = column => [...column].reduce((number, char) => number * 26 + char.charCodeAt(0) - 64, 0);
const textRuns = node => elements(node, "t").filter(t => t.parentElement.localName !== "rPh").map(t => t.textContent).join("");

function cellText(cell, sharedStrings) {
  if (!cell) return "";
  const type = cell.getAttribute("t");
  if (type === "inlineStr") return textRuns(cell);
  const value = elements(cell, "v")[0]?.textContent ?? "";
  return type === "s" ? sharedStrings[Number(value)] ?? "" : value;
}

function relatedPath(part, relationship, id) {
  const relation = Array.from(relationship.documentElement.children).find(item => item.getAttribute("Id") === id);
  const target = relation?.getAttribute("Target");
  if (!target || relation.getAttribute("TargetMode") === "External") {
    throw new Error("엑셀 내부 파일의 경로를 읽을 수 없습니다.");
  }
  return new URL(target, "https://workbook.invalid/" + part).pathname.slice(1);
}

const createSheetElement = (xml, name) => xml.createElementNS(spreadsheetNS, name);
const saveXml = (zip, file, xml) => zip.file(file, new XMLSerializer().serializeToString(xml));

function readRows(xml) {
  const sheetData = elements(xml, "sheetData")[0];
  if (!sheetData) throw new Error("엑셀 시트에서 행을 찾지 못했습니다.");
  return elements(sheetData, "row");
}

async function readWorkbook(content) {
  const zip = await JSZip.loadAsync(content, { base64: true });
  const bookXml = await readXml(zip, workbookFile);
  const date1904 = ["1", "true"].includes(elements(bookXml, "workbookPr")[0]?.getAttribute("date1904"));
  const relationships = await readXml(zip, workbookRelationsFile);
  const sheets = elements(bookXml, "sheet");
  const sheet = sheets.find(item => item.getAttribute("name") === "스터디 기록");
  if (!sheet) throw new Error("스터디 기록 시트가 없습니다.");
  const getSheetPath = item => relatedPath(workbookFile, relationships, item.getAttributeNS(relationshipNS, "id"));
  const path = getSheetPath(sheet);
  const xml = await readXml(zip, path);
  const strings = zip.file("xl/sharedStrings.xml")
    ? elements(await readXml(zip, "xl/sharedStrings.xml"), "si").map(textRuns)
    : [];

  const [header, ...rows] = readRows(xml);
  if (!header) throw new Error("스터디 기록이 비어 있습니다.");
  const columns = new Map(cells(header).map(cell => [cellText(cell, strings).trim(), columnOf(cell)]));
  if (!["기록 ID", ...studyFields.map(field => field.name)].every(name => columns.get(name))) {
    throw new Error("스터디 기록 시트에 필수 열이 없습니다.");
  }
  const getCell = (row, name) => cells(row).find(cell => columnOf(cell) === columns.get(name));
  const categorySheet = sheets.find(item => item.getAttribute("name") === categorySheetName);
  const categoryPath = categorySheet ? getSheetPath(categorySheet) : null;
  const categoryXml = categoryPath ? await readXml(zip, categoryPath) : null;
  const categorySettings = new Map();
  if (categoryXml) {
    readRows(categoryXml).slice(1).forEach(row => {
      const rowCells = cells(row);
      const name = cellText(rowCells.find(cell => columnOf(cell) === "A"), strings).trim();
      if (name) categorySettings.set(name, cellText(rowCells.find(cell => columnOf(cell) === "B"), strings).trim() !== "숨김");
    });
  }
  const presenters = new Set();
  const tags = new Set();
  rows.forEach(row => {
    const name = cellText(getCell(row, "대표 분야"), strings).trim();
    if (name && !categorySettings.has(name)) categorySettings.set(name, true);
    const person = cellText(getCell(row, "발표자"), strings).trim();
    if (person) presenters.add(person);
    cellText(getCell(row, "기술 태그"), strings).split(/[,\r\n]+/).forEach(value => {
      const tag = value.trim();
      if (tag) tags.add(tag);
    });
  });
  return { zip, path, xml, bookXml, date1904, relationships, columns, rows, header, strings, getCell, categoryPath, categorySettings, presenters, tags };
}

const dayMs = 86400000;
const excelEpoch = date1904 => date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);

function inputDate(raw, numeric, date1904) {
  if (!numeric) return raw.match(/^\d{4}-\d{2}-\d{2}/)?.[0] ?? "";
  const serial = Math.floor(Number(raw));
  if (serial < 0 || (!date1904 && serial === 60)) return "";
  // The 1900 date system reserves serial 60 for the nonexistent 1900-02-29.
  const days = !date1904 && serial > 60 ? serial - 1 : serial;
  const date = new Date(excelEpoch(date1904) + days * dayMs);
  return Number.isFinite(date.valueOf()) && date.getUTCFullYear() <= 9999 ? date.toISOString().slice(0, 10) : "";
}

function recordFields(book, id) {
  const matches = book.rows.filter(row => cellText(book.getCell(row, "기록 ID"), book.strings).trim() === id);
  if (matches.length !== 1) throw new Error("편집할 기록을 한 건으로 확인할 수 없습니다.");
  const row = matches[0];
  const fields = studyFields.map(field => {
    const cell = book.getCell(row, field.name);
    const raw = cellText(cell, book.strings);
    const numericDate = field.type === "date" && raw !== "" && Number.isFinite(Number(raw))
      && [null, "n"].includes(cell?.getAttribute("t"));
    return {
      ...field,
      cell,
      column: book.columns.get(field.name),
      value: field.type === "date" ? inputDate(raw, numericDate, book.date1904) : raw,
      numericDate,
      formula: cell ? elements(cell, "f").length > 0 : false,
    };
  });

  return { row, fields };
}

function placeCell(xml, row, field) {
  const create = name => createSheetElement(xml, name);
  const cell = field.cell ?? create("c");
  if (!field.cell) {
    cell.setAttribute("r", field.column + row.getAttribute("r"));
    const nextCell = cells(row).find(other => columnNumber(columnOf(other)) > columnNumber(field.column));
    row.insertBefore(cell, nextCell ?? null);
  }
  return cell;
}

function prepareCell(xml, row, field, type) {
  const cell = placeCell(xml, row, field);
  cell.setAttribute("t", type);
  for (const child of Array.from(cell.children)) {
    if (child.namespaceURI === spreadsheetNS && ["is", "v"].includes(child.localName)) child.remove();
  }
  return cell;
}

function writeTextCell(xml, row, field, value) {
  const create = name => createSheetElement(xml, name);
  // Inline strings keep edits separate from shared strings and preserve cell formatting.
  const cell = prepareCell(xml, row, field, "inlineStr");
  const inline = create("is");
  const text = create("t");
  text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
  // Excel interprets literal _xHHHH_ sequences when opening an OOXML string.
  text.textContent = value.replace(/_x[\da-f]{4}_/gi, match => "_x005F_" + match.slice(1));
  inline.append(text);
  cell.prepend(inline);
  return cell;
}

function writeNumberCell(xml, row, field, value) {
  const cell = prepareCell(xml, row, field, "n");
  const number = createSheetElement(xml, "v");
  number.textContent = value;
  cell.prepend(number);
}

function writeRecordValue(book, row, field, value) {
  if (field.name === "스터디 연도") {
    writeNumberCell(book.xml, row, field, value);
    return;
  }
  if (field.numericDate && value) {
    const timestamp = Date.parse(value + "T00:00:00Z");
    const days = (timestamp - excelEpoch(book.date1904)) / dayMs;
    if (days >= 0) {
      const serial = !book.date1904 && timestamp >= Date.UTC(1900, 2, 1) ? days + 1 : days;
      writeNumberCell(book.xml, row, field, serial);
      return;
    }
  }
  writeTextCell(book.xml, row, field, value);
}

function extendRange(element, previous, next) {
  const ref = element?.getAttribute("ref");
  if (!ref) return;
  const match = ref.match(/^([A-Z]+\d+:)([A-Z]+)(\d+)$/);
  if (match && Number(match[3]) === previous) element.setAttribute("ref", match[1] + match[2] + next);
}

async function addRecord(book, values) {
  const last = book.rows.at(-1) ?? book.header;
  const previous = Number(last.getAttribute("r"));
  if (!Number.isInteger(previous) || previous < 1 || previous >= 1048576) {
    throw new Error("스터디 기록 시트에 새 행을 추가할 수 없습니다.");
  }
  const next = previous + 1;
  const row = createSheetElement(book.xml, "row");
  row.setAttribute("r", next);
  const id = values["스터디 연도"] + "-web-" + crypto.randomUUID();
  values["기록 ID"] = id;
  for (const [name, column] of book.columns) {
    if (!column) continue;
    const value = values[name] ?? "";
    const cell = placeCell(book.xml, row, { column });
    const style = book.getCell(last, name)?.getAttribute("s");
    if (last !== book.header && style !== null && style !== undefined) cell.setAttribute("s", style);
    writeRecordValue(book, row, { cell, name }, value);
  }
  last.parentElement.append(row);
  extendRange(elements(book.xml, "dimension")[0], previous, next);
  extendRange(elements(book.xml, "autoFilter")[0], previous, next);

  const tableParts = elements(book.xml, "tablePart");
  if (tableParts.length) {
    const relsFile = book.path.replace(/([^/]+)$/, "_rels/$1.rels");
    const rels = await readXml(book.zip, relsFile);
    for (const tablePart of tableParts) {
      const file = relatedPath(book.path, rels, tablePart.getAttributeNS(relationshipNS, "id"));
      const table = await readXml(book.zip, file);
      const root = table.documentElement;
      const oldRef = root.getAttribute("ref");
      if (!/^A1:[A-Z]+\d+$/.test(oldRef) || Number(oldRef.match(/\d+$/)[0]) !== previous) continue;
      extendRange(root, previous, next);
      extendRange(elements(table, "autoFilter")[0], previous, next);
      saveXml(book.zip, file, table);
    }
  }
  saveXml(book.zip, book.path, book.xml);
  return id;
}

async function saveCategories(book, categories) {
  let file = book.categoryPath;
  if (!file) {
    const sheetList = elements(book.bookXml, "sheets")[0];
    const sheetId = Math.max(...elements(book.bookXml, "sheet").map(sheet => Number(sheet.getAttribute("sheetId")))) + 1;
    const relationId = "rIdStudyCategories" + crypto.randomUUID().replaceAll("-", "");
    file = "xl/worksheets/" + relationId + ".xml";
    const sheet = createSheetElement(book.bookXml, "sheet");
    sheet.setAttribute("name", categorySheetName);
    sheet.setAttribute("sheetId", sheetId);
    sheet.setAttributeNS(relationshipNS, "r:id", relationId);
    sheetList.append(sheet);

    const root = book.relationships.documentElement;
    const link = book.relationships.createElementNS(root.namespaceURI, "Relationship");
    link.setAttribute("Id", relationId);
    link.setAttribute("Type", relationshipNS + "/worksheet");
    link.setAttribute("Target", "/" + file);
    root.append(link);

    const typesFile = "[Content_Types].xml";
    const types = await readXml(book.zip, typesFile);
    const override = types.createElementNS(types.documentElement.namespaceURI, "Override");
    override.setAttribute("PartName", "/" + file);
    override.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
    types.documentElement.append(override);
    saveXml(book.zip, workbookFile, book.bookXml);
    saveXml(book.zip, workbookRelationsFile, book.relationships);
    saveXml(book.zip, typesFile, types);
  }
  const xml = document.implementation.createDocument(spreadsheetNS, "worksheet");
  const sheetData = createSheetElement(xml, "sheetData");
  xml.documentElement.append(sheetData);
  const entries = [[categorySheetName, "표시 여부"], ...Array.from(categories, ([name, visible]) => [name, visible ? "표시" : "숨김"])];
  entries.forEach(([name, visibility], index) => {
    const row = createSheetElement(xml, "row");
    row.setAttribute("r", index + 1);
    sheetData.append(row);
    writeTextCell(xml, row, { column: "A" }, name);
    writeTextCell(xml, row, { column: "B" }, visibility);
  });
  saveXml(book.zip, file, xml);
}

function categoryRecords(book, name) {
  return book.rows.map(row => ({ row, cell: book.getCell(row, "대표 분야") }))
    .filter(({ cell }) => cellText(cell, book.strings).trim() === name);
}

async function updateCategory(book, oldName, newName, visible) {
  const categories = new Map(book.categorySettings);
  if (oldName === newName && categories.get(oldName) === visible) return false;
  if (newName && oldName !== newName && categories.has(newName)) throw new Error("이미 등록된 카테고리입니다.");
  const matching = oldName && oldName !== newName
    ? categoryRecords(book, oldName) : [];
  if (matching.some(({ cell }) => elements(cell, "f").length)) {
    throw new Error("수식으로 분야가 지정된 기록이 있어 이 카테고리를 변경할 수 없습니다.");
  }
  matching.forEach(({ row, cell }) => writeTextCell(book.xml, row, { cell }, newName));
  if (matching.length) saveXml(book.zip, book.path, book.xml);
  if (oldName) categories.delete(oldName);
  if (newName) categories.set(newName, visible);
  await saveCategories(book, categories);
  return true;
}

function localDate() {
  const date = new Date();
  const twoDigits = value => String(value).padStart(2, "0");
  return date.getFullYear() + "-" + twoDigits(date.getMonth() + 1) + "-" + twoDigits(date.getDate());
}

function attachTagSuggestions(input, rawTags) {
  const tags = [...rawTags].sort((a,b) => a.localeCompare(b, "ko"));
  const suggestions = byId("tagOptions");
  const update = () => {
    const comma = input.value.lastIndexOf(",");
    const previous = input.value.slice(0, comma + 1);
    const suffix = input.value.slice(comma + 1);
    const leadingSpace = suffix.match(/^\s*/)[0];
    const used = new Set(previous.split(",").map(tag => tag.trim().toLowerCase()));
    suggestions.replaceChildren(...tags.filter(tag => !used.has(tag.toLowerCase()))
      .map(tag => new Option(previous + leadingSpace + tag, previous + leadingSpace + tag)));
  };
  input.setAttribute("list", suggestions.id);
  input.addEventListener("input", update);
  update();
}

function renderForm(book, selectedCategory = "") {
  const categories = [...book.categorySettings.keys()].sort((a,b) => a.localeCompare(b, "ko"));
  const fields = mode === "edit" ? recordFields(book, recordId).fields
    : mode === "add" ? studyFields
    : [
      { name: "카테고리", options: ["", ...categories], placeholder: "새 카테고리 등록", wide: true },
      { name: "카테고리 이름", required: true, wide: true },
      { name: "표시 여부", options: ["표시", "숨김"], wide: true },
    ];
  byId("recordId").hidden = mode !== "edit";
  byId("recordId").textContent = mode === "edit" ? "기록 ID " + recordId : "";
  const options = byId("categoryOptions");
  options.replaceChildren(...categories.map(name => new Option(name, name)));
  byId("presenterOptions").replaceChildren(...[...book.presenters].sort((a,b) => a.localeCompare(b, "ko")).map(name => new Option(name, name)));
  byId("deleteCategory").hidden = true;
  byId("save").textContent = mode === "categories" ? "등록" : "저장";
  byId("recordFields").replaceChildren(...fields.map((field, index) => {
    const group = document.createElement("div");
    if (field.wide || field.multiline) group.className = "wide";
    const label = document.createElement("label");
    const input = document.createElement(field.options ? "select" : field.multiline ? "textarea" : "input");
    label.htmlFor = input.id = "field-" + index;
    label.textContent = (field.label ?? field.name) + (field.formula ? " · 수식" : "");
    if (field.options) {
      input.replaceChildren(...field.options.map(name => new Option(name || field.placeholder, name)));
      if (field.value !== undefined) input.value = field.value.trim();
      input.disabled = field.formula ?? false;
    } else {
      if (field.type) input.type = field.type;
      if (field.name === "대표 분야") input.setAttribute("list", "categoryOptions");
      if (field.name === "발표자") input.setAttribute("list", "presenterOptions");
      const defaults = {
        "스터디 연도": String(new Date().getFullYear()),
        "원본 날짜": localDate(),
        "대표 분야": params.get("category") ?? "",
      };
      input.value = field.value ?? defaults[field.name] ?? "";
      input.readOnly = field.formula ?? false;
      input.maxLength = 32767;
    }
    if (field.name === "기술 태그") attachTagSuggestions(input, book.tags);
    input.dataset.initialValue = input.value;
    input.required = field.required ?? false;
    group.append(label, input);
    return group;
  }));
  if (mode === "categories") {
    const select = byId("field-0");
    const fillCategory = () => {
      const name = select.value;
      byId("field-1").value = name;
      byId("field-2").value = book.categorySettings.get(name) === false ? "숨김" : "표시";
      byId("deleteCategory").hidden = !name;
      byId("save").textContent = name ? "수정 저장" : "등록";
    };
    select.addEventListener("change", () => {
      fillCategory();
      byId("field-1").focus();
    });
    select.value = selectedCategory;
    fillCategory();
  }
}

function validatedValue(field, raw) {
  const value = raw.trim();
  const label = field.label ?? field.name;
  if (field.required && !value) throw new Error(label + "을(를) 입력해 주세요.");
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(value) || value.length > 32767) {
    throw new Error(label + "에 저장할 수 없는 값이 있습니다.");
  }
  if (field.name === "스터디 연도" && !/^[1-9]\d{3}$/.test(value)) {
    throw new Error("스터디 연도를 네 자리 숫자로 입력해 주세요.");
  }
  if (field.name === "자료 링크" && value.split("\n").some(line => {
    if (!line.trim()) return false;
    try { return !["http:", "https:"].includes(new URL(line.trim()).protocol); }
    catch { return true; }
  })) throw new Error("자료 링크는 한 줄에 하나씩 http:// 또는 https:// 주소로 입력해 주세요.");
  return value;
}

async function connectToGitHub(candidate, remember, automatic = false) {
  if (connecting) return;
  connecting = true;
  tokenInput.value = "";
  byId("connect").disabled = true;
  gitSettings.disabled = true;
  tokenInput.disabled = true;
  rememberToken.disabled = true;
  forgetToken.disabled = true;
  status("GitHub 계정과 최신 엑셀 파일을 확인하는 중입니다.");
  try {
    if (!/^github_pat_[a-zA-Z0-9_]+$/.test(candidate)) throw new Error("Fine-grained 액세스 토큰을 입력해 주세요.");
    if (mode !== "settings" && !window.JSZip) throw new Error("엑셀 편집 라이브러리를 불러오지 못했습니다. 페이지를 다시 열어 주세요.");
    const user = await github("/user", candidate);
    if (!editors.has(user.id)) {
      if (readRememberedToken() === candidate) setRememberedToken("");
      throw new Error("이 GitHub 계정에는 스터디 기록 편집 권한이 없습니다.");
    }

    if (mode !== "settings" && !snapshot) {
      const current = await github(contents + "?ref=" + branch, candidate);
      if (current.encoding !== "base64" || !current.content || !current.sha) {
        throw new Error("GitHub에서 엑셀 파일의 내용을 읽지 못했습니다.");
      }
      const book = await readWorkbook(current.content);
      renderForm(book);
      snapshot = { content: current.content, sha: current.sha };
    }
    token = candidate;
    const stored = setRememberedToken(remember ? token : "");
    refreshTokenControls();
    if (gitDialog.open) gitDialog.close();
    const editing = mode !== "settings";
    byId("saveForm").hidden = !editing;
    const info = remember && !stored ? "이 탭에서는 토큰을 기억할 수 없습니다."
      : editing ? "" : remember ? "같은 탭에서 토큰을 기억했습니다." : "이 탭에서 토큰을 기억하려면 깃 설정에서 옵션을 선택해 주세요.";
    status(info);
    if (editing) byId("field-0").focus();
  } catch (error) {
    if (automatic && !readRememberedToken()) {
      status("");
      showSettings();
    }
    status(error.message, true);
  } finally {
    connecting = false;
    tokenInput.disabled = false;
    rememberToken.disabled = false;
    byId("connect").disabled = false;
    gitSettings.disabled = false;
    forgetToken.disabled = false;
    if (gitDialog.open) tokenInput.focus();
  }
}

byId("connectForm").addEventListener("submit", event => {
  event.preventDefault();
  connectToGitHub(tokenInput.value.trim() || readRememberedToken() || token, rememberToken.checked);
});
gitSettings.addEventListener("click", showSettings);
byId("closeSettings").addEventListener("click", () => gitDialog.close());

rememberToken.addEventListener("change", () => {
  if (!rememberToken.checked) {
    setRememberedToken("");
    refreshTokenControls();
  }
});

forgetToken.addEventListener("click", () => {
  setRememberedToken("");
  token = "";
  byId("saveForm").hidden = true;
  byId("commitLink").hidden = true;
  byId("connect").disabled = false;
  tokenInput.disabled = false;
  tokenInput.value = "";
  rememberToken.disabled = false;
  refreshTokenControls();
  status("토큰을 지우고 연결을 해제했습니다.");
  tokenInput.focus();
});

byId("saveForm").addEventListener("submit", async event => {
  event.preventDefault();
  if (!token || !snapshot || byId("fields").disabled) return;
  byId("fields").disabled = true;
  gitSettings.disabled = true;
  forgetToken.disabled = true;
  byId("commitLink").hidden = true;
  status("저장하는 중입니다.");
  try {
    const book = await readWorkbook(snapshot.content);
    let newId;
    let message;
    let activeCategory = "";
    if (mode === "categories") {
      const oldName = byId("field-0").value;
      const deleting = event.submitter === byId("deleteCategory");
      if (deleting) {
        if (!oldName) return;
        const count = categoryRecords(book, oldName).length;
        const prompt = count
          ? "‘" + oldName + "’ 카테고리를 삭제할까요?\n연결된 기록 " + count + "건은 미분류로 이동합니다."
          : "‘" + oldName + "’ 카테고리를 삭제할까요?";
        if (!window.confirm(prompt)) {
          status("삭제를 취소했습니다.");
          return;
        }
      }
      const newName = deleting ? "" : validatedValue({ name:"카테고리 이름", required:true }, byId("field-1").value);
      const visible = byId("field-2").value === "표시";
      if (!await updateCategory(book, oldName, newName, visible)) {
        status("수정된 항목이 없습니다.");
        return;
      }
      activeCategory = newName;
      message = deleting ? "Delete study category" : oldName ? "Update study category" : "Add study category";
    } else if (mode === "add") {
      const values = Object.fromEntries(studyFields.map((field, index) => [
        field.name, validatedValue(field, byId("field-" + index).value),
      ]));
      newId = await addRecord(book, values);
      message = "Add study record " + newId;
    } else {
      const { row, fields } = recordFields(book, recordId);
      const changes = fields.map((field, index) => ({ field, input: byId("field-" + index) }))
        .filter(({ field, input }) => !field.formula && input.value !== input.dataset.initialValue);
      if (!changes.length) {
        status("수정된 항목이 없습니다.");
        return;
      }
      changes.forEach(({ field, input }) => writeRecordValue(book, row, field, validatedValue(field, input.value)));
      saveXml(book.zip, book.path, book.xml);
      message = "Update study record " + recordId;
    }
    const content = await book.zip.generateAsync({ type: "base64", compression: "DEFLATE" });
    const savedBook = await readWorkbook(content);
    const result = await github(contents, token, {
      branch,
      sha: snapshot.sha,
      content,
      message,
    });
    snapshot = { content, sha: result.content.sha };
    if (newId) {
      mode = "edit";
      recordId = newId;
      history.replaceState(null, "", "./edit.html?id=" + encodeURIComponent(newId));
      byId("heading").textContent = "스터디 기록 편집";
    }
    renderForm(savedBook, activeCategory);
    const commit = byId("commitLink");
    commit.href = `https://github.com/${repository}/commit/${encodeURIComponent(result.commit.sha)}`;
    commit.hidden = false;
    status("기존 엑셀 파일에 저장했습니다. 마인드맵에는 Pages 배포가 끝나면 표시됩니다.");
  } catch (error) {
    status(error.message, true);
  } finally {
    byId("fields").disabled = false;
    gitSettings.disabled = false;
    forgetToken.disabled = false;
  }
});

refreshTokenControls();
if (mode === "add") byId("heading").textContent = "스터디 기록 추가";
else if (mode === "categories") byId("heading").textContent = "스터디 카테고리 관리";
else if (mode === "settings") byId("heading").textContent = "깃 설정";
if (mode === "settings") {
  showSettings();
} else if (["edit", "add", "categories"].includes(mode)) {
  const remembered = readRememberedToken();
  if (remembered) connectToGitHub(remembered, true, true);
  else showSettings();
} else {
  gitSettings.hidden = true;
  status("마인드맵에서 기록을 연 뒤 편집을 선택해 주세요.", true);
}
