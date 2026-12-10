import * as XLSX from "xlsx";

export interface SatisfactionRow {
  phone: string;
  name: string;
  date: Date | null;
  complaintDate: Date | null;
  complaintNumber: string;
  receivedReference: string;
  operator: string;
  interviewer: string;
  result: string;
  treatmentDuration: string;
  callDuration: string;
  waitTime: string;
  waitIvr: string;
  waitQueue: string;
  supervisorNote: string;
  operatorNote: string;
  city: string;
  contactEase: string;
  welcomeQuality: string;
  attemptCount: string;
  attemptReason: string;
  direction: string;
  metier: string;
  expectedDelay: string;
  clarity: string;
  suggestion: string;
  overallScore: string;
  resolution: string;
  delaySatisfaction: string;
}

export interface SatisfactionParseResult {
  rows: SatisfactionRow[];
  headers: string[];
  sheetName: string;
}

type SatisfactionField = keyof SatisfactionRow;

const SATISFACTION_QUESTION_FIELDS = new Set<SatisfactionField>([
  "contactEase",
  "welcomeQuality",
  "attemptCount",
  "attemptReason",
  "receivedReference",
  "expectedDelay",
  "clarity",
  "suggestion",
  "overallScore",
  "resolution",
  "delaySatisfaction",
]);
const MIN_QUESTION_FIELDS = 3;

const FIELD_LABELS: Record<SatisfactionField, string[]> = {
  phone: ["header telephone", "telephone"],
  name: ["header nom", "nom"],
  date: ["date enquete", "date de lenquete", "date"],
  complaintDate: ["date reclamation", "date de la reclamation"],
  complaintNumber: [
    "n reclamation sigid",
    "numero reclamation sigid",
  ],
  receivedReference: [
    "numero de reclamation",
    "numero reclamation",
    "reference de suivi",
    "avez vous recu un numero de reclamation ou une reference de suivi",
  ],
  operator: ["teleoperateur"],
  interviewer: ["teleconseiller enqueteur", "teleconseiller enquete"],
  result: ["resultat"],
  treatmentDuration: ["traitement duree"],
  callDuration: ["appel duree"],
  waitTime: ["temps dattente"],
  waitIvr: ["temps dattente ivr"],
  waitQueue: ["temps dattente queue"],
  supervisorNote: ["superviseur note"],
  operatorNote: ["teleoperateur note"],
  city: ["header ville", "ville"],
  contactEase: ["facilite de contact", "avez vous pu joindre facilement le crc"],
  welcomeQuality: [
    "qualite de laccueil",
    "qualite accueil",
    "comment evaluez vous laccueil du teleconseiller ecoute",
  ],
  attemptReason: [
    "motif des tentatives dappel",
    "motif tentatives dappel",
    "si plus de 1 appel pourquoi",
  ],
  attemptCount: [
    "tentatives dappel",
    "tentatives appel",
    "combien dappels avez vous du passer pour que votre demande soit prise en compte",
  ],
  direction: ["direction provinciale"],
  metier: ["metier", "profession", "page1 Métier"],
  expectedDelay: [
    "delai previsionnel",
    "avez vous ete informe du delai previsionnel estime de traitement",
  ],
  clarity: [
    "clarte des explications",
    "le teleconseiller vous a t il clairement explique les suites a donner a votre reclamation les etapes de traitement de votre reclamation",
  ],
  suggestion: [
    "suggestion",
    "avez vous une suggestion pour ameliorer le traitement des reclamations au crc",
  ],
  overallScore: [
    "note globale sur 10",
    "quelle note globale sur 10 donnez vous a votre experience avec le crc",
  ],
  resolution: [
    "resolution de la reclamation",
    "resolution du reclamation",
    "resoulution du reclamation",
    "votre reclamation a t elle ete resolue",
  ],
  delaySatisfaction: [
    "satisfaction du delai de resolution",
    "si resolue etes vous satisfait du delai de resolution",
  ],
};

function normalizeHeader(value: unknown): string {
  return String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/['’]/g, "")
    .replace(/[\/_-]/g, " ")
    .replace(/[^\p{L}\p{N}\s]/gu, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function fieldForHeader(header: unknown): SatisfactionField | null {
  const normalized = normalizeHeader(header);
  if (!normalized) return null;
  if (normalized.includes("sigid") && normalized.includes("reclamation")) {
    return "complaintNumber";
  }
  if (normalized.includes("date") && normalized.includes("reclamation")) return "complaintDate";
  if (normalized.includes("date") && normalized.includes("enquete")) return "date";
  if (normalized.includes("date") && !normalized.includes("reclamation")) return "date";
  if (normalized.includes("teleconseiller") && normalized.includes("enqueteur")) {
    return "interviewer";
  }

  for (const [field, labels] of Object.entries(FIELD_LABELS) as [
    SatisfactionField,
    string[],
  ][]) {
    if (labels.some((label) => normalized === label || normalized.endsWith(` ${label}`))) {
      return field;
    }
  }
  return null;
}

function parseDate(value: unknown): Date | null {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value;
  const text = String(value ?? "").trim();
  if (!text) return null;
  const frenchDate = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
  if (frenchDate) {
    const [, day, month, year] = frenchDate;
    const parsed = new Date(Number(year), Number(month) - 1, Number(day));
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }
  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function stringifyCell(value: unknown): string {
  if (value == null) return "";
  if (typeof value === "boolean") return value ? "Oui" : "Non";
  return String(value).trim();
}

function findHeaderRow(grid: unknown[][]): number {
  let bestIndex = -1;
  let bestQuestionMatches = 0;
  for (let index = 0; index < Math.min(grid.length, 30); index += 1) {
    const matches = new Set(
      (grid[index] ?? [])
        .map(fieldForHeader)
        .filter((field): field is SatisfactionField => field !== null),
    );
    const questionMatches = [...matches].filter((field) =>
      SATISFACTION_QUESTION_FIELDS.has(field),
    ).length;
    if (questionMatches > bestQuestionMatches) {
      bestQuestionMatches = questionMatches;
      bestIndex = index;
    }
  }
  return bestQuestionMatches >= MIN_QUESTION_FIELDS ? bestIndex : -1;
}

function rowsFromSheet(sheet: XLSX.WorkSheet) {
  return XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: false,
    defval: "",
    blankrows: false,
  });
}

function parseWorkbook(workbook: XLSX.WorkBook): SatisfactionParseResult {
  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const grid = rowsFromSheet(sheet);
    const headerIndex = findHeaderRow(grid);
    if (headerIndex < 0) continue;

    const headers = (grid[headerIndex] ?? []).map(stringifyCell);
    const columns = headers.map(fieldForHeader);
    const rows = grid.slice(headerIndex + 1).map((cells): SatisfactionRow => {
      const row: SatisfactionRow = {
        phone: "",
        name: "",
        date: null,
        complaintDate: null,
        complaintNumber: "",
        receivedReference: "",
        operator: "",
        interviewer: "",
        result: "",
        treatmentDuration: "",
        callDuration: "",
        waitTime: "",
        waitIvr: "",
        waitQueue: "",
        supervisorNote: "",
        operatorNote: "",
        city: "",
        contactEase: "",
        welcomeQuality: "",
        attemptCount: "",
        attemptReason: "",
        direction: "",
        metier: "",
        expectedDelay: "",
        clarity: "",
        suggestion: "",
        overallScore: "",
        resolution: "",
        delaySatisfaction: "",
      };
      columns.forEach((field, columnIndex) => {
        if (!field) return;
        const value = cells[columnIndex];
        if (field === "date" || field === "complaintDate") row[field] = parseDate(value);
        else if (field === "suggestion") {
          const suggestion = stringifyCell(value);
          if (suggestion) row.suggestion = [row.suggestion, suggestion].filter(Boolean).join(" ");
        } else {
          row[field] = stringifyCell(value);
        }
      });
      return row;
    }).filter((row) =>
      Object.values(row).some((value) => value instanceof Date ? value !== null : Boolean(value)),
    );

    return { rows, headers, sheetName };
  }

  throw new Error(
    "Ce fichier ne semble pas correspondre à l’enquête de satisfaction. Vérifiez qu’il contient au moins trois colonnes de questions, comme Facilité de contact, Qualité de l’accueil ou Résolution de la réclamation.",
  );
}

export async function parseSatisfactionFile(file: File): Promise<SatisfactionParseResult> {
  const name = file.name.toLowerCase();
  if (name.endsWith(".csv") || file.type === "text/csv") {
    const text = (await file.text()).replace(/^\uFEFF/, "");
    const firstLine = text.split(/\r?\n/).find((line) => line.trim()) ?? "";
    const delimiter =
      (firstLine.match(/;/g)?.length ?? 0) > (firstLine.match(/,/g)?.length ?? 0)
        ? ";"
        : ",";
    return parseWorkbook(XLSX.read(text, { type: "string", FS: delimiter }));
  }
  if (!name.endsWith(".xls") && !name.endsWith(".xlsx")) {
    throw new Error("Format non pris en charge. Importez un fichier Excel ou CSV.");
  }
  const workbook = XLSX.read(await file.arrayBuffer(), {
    type: "array",
    cellDates: true,
  });
  return parseWorkbook(workbook);
}
