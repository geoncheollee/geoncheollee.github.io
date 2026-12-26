"use strict";

const spreadsheetNS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const relationshipNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const editors = new Set([8624096]); // geoncheollee
const repository = "geoncheollee/geoncheollee.github.io";
const workbookPath = "page/study/study-records.xlsx";
const contents = `/repos/${repository}/contents/${workbookPath}`;
const branch = "main";

const editableFields = [
  { name: "발표 제목", required: true, wide: true },
  { name: "발표자", required: true },
  { name: "대표 분야" },
  { name: "기술 태그", wide: true },
  { name: "세부 내용", multiline: true },
  { name: "자료 링크", multiline: true },
];

const byId = id => document.getElementById(id);
const recordId = new URLSearchParams(location.search).get("id");
let token = "";
let snapshot;

function status(message, error = false) {
  const output = byId("status");
  output.textContent = message;
  output.toggleAttribute("data-error", error);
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
  if (response.status === 401) throw new Error("토큰이 올바르지 않거나 만료됐습니다. 페이지를 다시 열어 연결해 주세요.");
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

async function readRecord(content, id) {
  const zip = await JSZip.loadAsync(content, { base64: true });
  const book = await readXml(zip, "xl/workbook.xml");
  const sheet = elements(book, "sheet").find(item => item.getAttribute("name") === "스터디 기록");
  if (!sheet) throw new Error("스터디 기록 시트가 없습니다.");
  const relationships = await readXml(zip, "xl/_rels/workbook.xml.rels");
  const relationId = sheet.getAttributeNS(relationshipNS, "id");
  const relation = Array.from(relationships.documentElement.children).find(item => item.getAttribute("Id") === relationId);
  const target = relation?.getAttribute("Target");
  if (!target || relation.getAttribute("TargetMode") === "External") throw new Error("스터디 기록 시트의 경로를 읽을 수 없습니다.");
  const path = new URL(target, "https://workbook.invalid/xl/workbook.xml").pathname.slice(1);
  const xml = await readXml(zip, path);
  const strings = zip.file("xl/sharedStrings.xml")
    ? elements(await readXml(zip, "xl/sharedStrings.xml"), "si").map(textRuns)
    : [];

  const sheetData = elements(xml, "sheetData")[0];
  const [header, ...rows] = Array.from(sheetData?.children ?? []);
  if (!header) throw new Error("스터디 기록이 비어 있습니다.");
  const columns = new Map(cells(header).map(cell => [cellText(cell, strings).trim(), columnOf(cell)]));
  if (!["기록 ID", ...editableFields.map(field => field.name)].every(name => columns.get(name))) {
    throw new Error("스터디 기록 시트에 필수 열이 없습니다.");
  }
  const getCell = (row, name) => cells(row).find(cell => columnOf(cell) === columns.get(name));
  const matches = rows.filter(row => cellText(getCell(row, "기록 ID"), strings).trim() === id);
  if (matches.length !== 1) throw new Error("편집할 기록을 한 건으로 확인할 수 없습니다.");
  const row = matches[0];
  const fields = editableFields.map(field => {
    const cell = getCell(row, field.name);
    return {
      ...field,
      cell,
      column: columns.get(field.name),
      value: cellText(cell, strings),
      formula: cell ? elements(cell, "f").length > 0 : false,
    };
  });

  return { zip, path, xml, row, fields };
}

function writeTextCell(book, field, value) {
  const create = name => book.xml.createElementNS(spreadsheetNS, name);
  const cell = field.cell ?? create("c");
  if (!field.cell) {
    cell.setAttribute("r", field.column + book.row.getAttribute("r"));
    const nextCell = cells(book.row).find(other => columnNumber(columnOf(other)) > columnNumber(field.column));
    book.row.insertBefore(cell, nextCell ?? null);
  }

  // Inline strings keep edits separate from shared strings and preserve cell formatting.
  cell.setAttribute("t", "inlineStr");
  for (const child of Array.from(cell.children)) {
    if (child.namespaceURI === spreadsheetNS && ["is", "v"].includes(child.localName)) child.remove();
  }
  const inline = create("is");
  const text = create("t");
  text.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
  // Excel interprets literal _xHHHH_ sequences when opening an OOXML string.
  text.textContent = value.replace(/_x[\da-f]{4}_/gi, match => "_x005F_" + match.slice(1));
  inline.append(text);
  cell.prepend(inline);
}

function renderForm(book) {
  byId("recordId").textContent = "기록 ID " + recordId;
  byId("recordFields").replaceChildren(...book.fields.map((field, index) => {
    const group = document.createElement("div");
    if (field.wide || field.multiline) group.className = "wide";
    const label = document.createElement("label");
    const input = document.createElement(field.multiline ? "textarea" : "input");
    label.htmlFor = input.id = "field-" + index;
    label.textContent = field.name + (field.formula ? " · 수식" : "");
    input.value = field.value;
    input.defaultValue = input.value;
    input.required = field.required ?? false;
    input.readOnly = field.formula;
    input.maxLength = 32767;
    group.append(label, input);
    return group;
  }));
}

byId("connectForm").addEventListener("submit", async event => {
  event.preventDefault();
  const candidate = byId("githubToken").value.trim();
  byId("githubToken").value = "";
  byId("connect").disabled = true;
  byId("githubToken").disabled = true;
  status("GitHub 계정과 최신 엑셀 파일을 확인하는 중입니다.");
  try {
    if (!/^github_pat_[a-zA-Z0-9_]+$/.test(candidate)) throw new Error("Fine-grained 액세스 토큰을 입력해 주세요.");
    if (!window.JSZip) throw new Error("엑셀 편집 라이브러리를 불러오지 못했습니다. 페이지를 다시 열어 주세요.");
    const user = await github("/user", candidate);
    if (!editors.has(user.id)) throw new Error("이 GitHub 계정에는 스터디 기록 편집 권한이 없습니다.");
    const current = await github(contents + "?ref=" + branch, candidate);
    if (current.encoding !== "base64" || !current.content || !current.sha) throw new Error("GitHub에서 엑셀 파일의 내용을 읽지 못했습니다.");

    const book = await readRecord(current.content, recordId);
    renderForm(book);
    snapshot = { content: current.content, sha: current.sha };
    token = candidate;
    byId("connectForm").hidden = true;
    byId("saveForm").hidden = false;
    status("");
    byId("field-0").focus();
  } catch (error) {
    status(error.message, true);
    byId("githubToken").disabled = false;
    byId("connect").disabled = false;
    byId("githubToken").focus();
  }
});

byId("saveForm").addEventListener("submit", async event => {
  event.preventDefault();
  if (!token || !snapshot || byId("fields").disabled) return;
  byId("fields").disabled = true;
  byId("commitLink").hidden = true;
  status("저장하는 중입니다.");
  try {
    const book = await readRecord(snapshot.content, recordId);
    let changes = 0;
    book.fields.forEach((field, index) => {
      const input = byId("field-" + index);
      if (field.formula || input.value === input.defaultValue) return;
      const value = input.value.trim();
      if (field.required && !value) throw new Error(field.name + "을(를) 입력해 주세요.");
      if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/u.test(value)) {
        throw new Error(field.name + "에 저장할 수 없는 문자가 있습니다.");
      }
      if (field.name === "자료 링크" && value.split("\n").some(line => {
        if (!line.trim()) return false;
        try { return !["http:", "https:"].includes(new URL(line.trim()).protocol); }
        catch { return true; }
      })) throw new Error("자료 링크는 한 줄에 하나씩 http:// 또는 https:// 주소로 입력해 주세요.");
      writeTextCell(book, field, value);
      changes += 1;
    });
    if (!changes) {
      status("수정된 항목이 없습니다.");
      return;
    }
    book.zip.file(book.path, new XMLSerializer().serializeToString(book.xml));
    const content = await book.zip.generateAsync({ type: "base64", compression: "DEFLATE" });
    const result = await github(contents, token, {
      branch,
      sha: snapshot.sha,
      content,
      message: "Update study record " + recordId,
    });
    snapshot = { content, sha: result.content.sha };
    byId("recordFields").querySelectorAll("input,textarea").forEach(input => {
      if (input.value !== input.defaultValue) input.defaultValue = input.value = input.value.trim();
    });
    const commit = byId("commitLink");
    commit.href = `https://github.com/${repository}/commit/${encodeURIComponent(result.commit.sha)}`;
    commit.hidden = false;
    status("기존 엑셀 파일에 저장했습니다. 마인드맵에는 Pages 배포가 끝나면 표시됩니다.");
  } catch (error) {
    status(error.message, true);
  } finally {
    byId("fields").disabled = false;
  }
});

if (!recordId) {
  byId("connectForm").hidden = true;
  status("마인드맵에서 기록을 연 뒤 편집을 선택해 주세요.", true);
}
