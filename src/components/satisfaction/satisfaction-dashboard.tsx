"use client";

import Link from "next/link";
import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSXStyle from "xlsx-js-style";
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import { ThemeToggle } from "@/components/theme-toggle";
import { LoadingOverlay } from "@/components/loading-overlay";
import {
  parseSatisfactionFile,
  type SatisfactionRow,
} from "@/lib/satisfaction-parser";

const CHART_COLORS = ["#0ea5e9", "#6366f1", "#14b8a6", "#f59e0b", "#f43f5e", "#8b5cf6"];

function Panel({
  title,
  subtitle,
  children,
  className,
  dir,
}: {
  title: string;
  subtitle?: string;
  children: React.ReactNode;
  className?: string;
  dir?: "ltr" | "rtl";
}) {
  return (
    <section dir={dir} className={`glass-panel min-w-0 p-5 sm:p-6 ${className ?? ""}`}>
      <div className="mb-4">
        <h2 className="text-lg font-semibold tracking-tight text-slate-900 dark:text-slate-50">
          {title}
        </h2>
        {subtitle ? (
          <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">{subtitle}</p>
        ) : null}
      </div>
      {children}
    </section>
  );
}

type BreakdownKey =
  | "receivedReference"
  | "contactEase"
  | "welcomeQuality"
  | "clarity"
  | "resolution"
  | "delaySatisfaction"
  | "attemptCount"
  | "expectedDelay";

type DetailField = BreakdownKey | "overallScore" | "direction" | "result";
type RecapField = Exclude<DetailField, "direction" | "result">;

type ChartDetailFilter = {
  field: DetailField;
  title: string;
  value: string;
};

const RECAP_QUESTIONS: { title: string; field: RecapField }[] = [
  { title: "1.1 Avez-vous pu joindre facilement le CRC ?", field: "contactEase" },
  { title: "1.2 Comment évaluez-vous l'accueil du téléconseiller (écoute) ?", field: "welcomeQuality" },
  {
    title: "1.3 Combien d'appels avez-vous dû passer pour que votre demande soit prise en compte ?",
    field: "attemptCount",
  },
  { title: "2.1 Avez-vous reçu un numéro de réclamation ou une référence de suivi ?", field: "receivedReference" },
  {
    title: "2.2 Avez-vous été informé du délai prévisionnel (estimé) de traitement ?",
    field: "expectedDelay",
  },
  {
    title: "2.3 Le téléconseiller vous a-t-il clairement expliqué les suites à donner à votre réclamation ?",
    field: "clarity",
  },
  { title: "3.1 Votre réclamation a-t-elle été résolue ?", field: "resolution" },
  { title: "3.2 Si résolue, êtes-vous satisfait du délai de résolution ?", field: "delaySatisfaction" },
  {
    title: "4.1 Quelle note globale sur 10 donnez-vous à votre expérience avec le CRC ?",
    field: "overallScore",
  },
];

const ARABIC_QUESTION_LABELS: Record<RecapField, string> = {
  contactEase: "1.1 هل تمكنت من التواصل بسهولة مع مركز علاقات العملاء؟",
  welcomeQuality: "1.2 كيف تقيّم استقبال المستشار الهاتفي (الإنصات)؟",
  attemptCount: "1.3 كم عدد المكالمات التي اضطررت لإجرائها حتى تتم معالجة طلبك؟",
  receivedReference: "2.1 هل تلقيت رقم شكوى أو مرجعًا للمتابعة؟",
  expectedDelay: "2.2 هل تم إبلاغك بالمدة المتوقعة لمعالجة الشكوى؟",
  clarity: "2.3 هل شرح لك المستشار الهاتفي بوضوح الخطوات التالية لمعالجة شكواك؟",
  resolution: "3.1 هل تم حل شكواك؟",
  delaySatisfaction: "3.2 إذا تم حل الشكوى، هل أنت راضٍ عن مدة الحل؟",
  overallScore: "4.1 ما تقييمك الإجمالي لتجربتك مع مركز علاقات العملاء من 10؟",
};

const ARABIC_CHART_SUBTITLES: Partial<Record<RecapField, string>> = {
  attemptCount: "عدد الإجابات حسب عدد المكالمات",
  expectedDelay: "عدد الإجابات حسب المدة المتوقعة",
  overallScore: "عدد الإجابات حسب التقييم",
};

function getBreakdown(rows: SatisfactionRow[], key: BreakdownKey) {
  const counts = new Map<string, number>();
  rows.forEach((row) => {
    const answer = row[key].trim();
    if (answer) counts.set(answer, (counts.get(answer) ?? 0) + 1);
  });
  return [...counts.entries()]
    .map(([name, value]) => ({ name, value }))
    .sort((a, b) => b.value - a.value)
    .slice(0, 8);
}

function getRecapAnswers(rows: SatisfactionRow[], field: RecapField) {
  if (field === "overallScore") return getScoreBreakdown(rows);
  const counts = new Map<string, number>();
  rows.forEach((row) => {
    const answer = row[field].trim();
    if (answer) counts.set(answer, (counts.get(answer) ?? 0) + 1);
  });
  return [...counts.entries()]
    .map(([name, value]) => ({ name, value }))
    .sort((a, b) => b.value - a.value);
}

function getChartLabel(entry: unknown, key: string): string | null {
  if (typeof entry !== "object" || entry === null) return null;
  if (key in entry) {
    const value = entry[key as keyof typeof entry];
    if (typeof value === "string") return value;
  }
  if ("payload" in entry) return getChartLabel(entry.payload, key);
  return null;
}

function getDetailValue(row: SatisfactionRow, field: DetailField): string {
  if (field === "overallScore") return parseScore(row.overallScore)?.toString() ?? "";
  if (field === "direction") return row.direction.trim() || "Non renseignée";
  if (field === "result") return row.result.trim();
  return row[field].trim();
}

function parseScore(value: string): number | null {
  const match = value.trim().match(/^(\d{1,2}(?:[.,]\d+)?)\s*(?:\/\s*10)?$/);
  if (!match) return null;
  const score = Number(match[1].replace(",", "."));
  return score >= 0 && score <= 10 ? score : null;
}

function parseDurationSeconds(value: string): number | null {
  const text = value.trim();
  if (!text) return null;
  const parts = text.match(/^(\d+):(\d{1,2})(?::(\d{1,2}(?:[.,]\d+)?))?$/);
  if (parts) {
    const first = Number(parts[1]);
    const second = Number(parts[2]);
    const third = parts[3] ? Number(parts[3].replace(",", ".")) : null;
    return third === null ? first * 60 + second : first * 3600 + second * 60 + third;
  }
  const numeric = Number(text.replace(",", "."));
  if (!Number.isFinite(numeric) || numeric < 0) return null;
  return numeric > 0 && numeric < 1 ? numeric * 86400 : numeric;
}

function average(values: number[]): number | null {
  return values.length ? values.reduce((sum, value) => sum + value, 0) / values.length : null;
}

function formatDuration(seconds: number | null): string {
  if (seconds === null) return "—";
  const rounded = Math.round(seconds);
  const hours = Math.floor(rounded / 3600);
  const minutes = Math.floor((rounded % 3600) / 60);
  const remainder = rounded % 60;
  return hours
    ? `${hours} h ${String(minutes).padStart(2, "0")} min`
    : `${minutes} min ${String(remainder).padStart(2, "0")} s`;
}

function getScoreBreakdown(rows: SatisfactionRow[]) {
  const counts = new Map<number, number>();
  rows.forEach((row) => {
    const score = parseScore(row.overallScore);
    if (score !== null) counts.set(score, (counts.get(score) ?? 0) + 1);
  });
  return [...counts.entries()]
    .sort(([a], [b]) => a - b)
    .map(([score, value]) => ({ name: String(score), value }));
}

function getTopDirections(rows: SatisfactionRow[]) {
  const counts = new Map<string, number>();
  rows.forEach(({ direction }) => {
    const name = direction.trim() || "Non renseignée";
    counts.set(name, (counts.get(name) ?? 0) + 1);
  });
  return [...counts.entries()]
    .map(([direction, responses]) => ({ direction, responses }))
    .sort((a, b) => b.responses - a.responses)
    .slice(0, 7);
}

function getAverageScoresByDirection(rows: SatisfactionRow[]) {
  const scores = new Map<string, { sum: number; count: number }>();
  rows.forEach((row) => {
    const score = parseScore(row.overallScore);
    if (score === null) return;
    const direction = row.direction.trim() || "Non renseignée";
    const current = scores.get(direction);
    scores.set(direction, {
      sum: (current?.sum ?? 0) + score,
      count: (current?.count ?? 0) + 1,
    });
  });
  return [...scores.entries()]
    .map(([direction, { sum, count }]) => ({
      direction,
      average: Number((sum / count).toFixed(2)),
      responses: count,
    }))
    .sort((a, b) => b.average - a.average);
}

function StatCard({ title, value, caption }: { title: string; value: string; caption: string }) {
  return (
    <div className="glass-panel p-5">
      <p className="text-sm font-medium text-slate-600 dark:text-slate-400">{title}</p>
      <p className="mt-2 text-3xl font-bold tabular-nums text-slate-900 dark:text-white">{value}</p>
      <p className="mt-1 text-xs text-slate-500 dark:text-slate-400">{caption}</p>
    </div>
  );
}

function RatingChart({
  title,
  subtitle = "Nombre de réponses par appréciation",
  data,
  field,
  onSelect,
  arabic,
}: {
  title: string;
  subtitle?: string;
  data: { name: string; value: number }[];
  field: RecapField;
  onSelect: (field: DetailField, title: string, value: string) => void;
  arabic: boolean;
}) {
  const displayTitle = arabic ? ARABIC_QUESTION_LABELS[field] : title;
  return (
    <Panel
      title={displayTitle}
      subtitle={arabic ? ARABIC_CHART_SUBTITLES[field] ?? "عدد الإجابات حسب الخيار" : subtitle}
      dir={arabic ? "rtl" : "ltr"}
    >
      {data.length ? (
        <div className="h-72">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={data} margin={{ left: 0, right: 12, bottom: 24 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="#94a3b8" opacity={0.25} />
              <XAxis dataKey="name" angle={-20} textAnchor="end" interval={0} height={62} tick={{ fontSize: 11 }} />
              <YAxis allowDecimals={false} tick={{ fontSize: 11 }} />
              <Tooltip />
              <Bar
                dataKey="value"
                name="Réponses"
                radius={[8, 8, 0, 0]}
                style={{ cursor: "pointer" }}
                onClick={(entry) => {
                  const name = getChartLabel(entry, "name");
                  if (name !== null) onSelect(field, displayTitle, name);
                }}
              >
                {data.map((entry, index) => (
                  <Cell key={entry.name} fill={CHART_COLORS[index % CHART_COLORS.length]} />
                ))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      ) : (
        <p className="py-12 text-center text-sm text-slate-500">
          {arabic ? "لا توجد إجابات مسجلة." : "Aucune réponse renseignée."}
        </p>
      )}
    </Panel>
  );
}

export default function SatisfactionDashboard() {
  const [rows, setRows] = useState<SatisfactionRow[]>([]);
  const [sourceName, setSourceName] = useState("");
  const [sheetName, setSheetName] = useState("");
  const [selectedDirection, setSelectedDirection] = useState("Toutes les directions");
  const [selectedMetier, setSelectedMetier] = useState("Tous les métiers");
  const [arabicQuestionnaire, setArabicQuestionnaire] = useState(false);
  const [visibleRecapQuestions, setVisibleRecapQuestions] = useState<Set<RecapField> | null>(null);
  const [visibleRecapAnswers, setVisibleRecapAnswers] = useState<Partial<Record<RecapField, Set<string>>>>({});
  const [recapSelectorOpen, setRecapSelectorOpen] = useState(false);
  const [recapExportError, setRecapExportError] = useState<string | null>(null);
  const [detailFilter, setDetailFilter] = useState<ChartDetailFilter | null>(null);
  const [showFullDetails, setShowFullDetails] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const detailPopupCloseRef = useRef<HTMLButtonElement>(null);
  const recapSelectorCloseRef = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    if (!detailFilter) return;
    detailPopupCloseRef.current?.focus();
    const previousOverflow = document.body.style.overflow;
    document.body.style.overflow = "hidden";
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") setDetailFilter(null);
    };
    window.addEventListener("keydown", closeOnEscape);
    return () => {
      document.body.style.overflow = previousOverflow;
      window.removeEventListener("keydown", closeOnEscape);
    };
  }, [detailFilter]);

  useEffect(() => {
    if (!recapSelectorOpen) return;
    recapSelectorCloseRef.current?.focus();
    const closeOnEscape = (event: KeyboardEvent) => {
      if (event.key === "Escape") setRecapSelectorOpen(false);
    };
    window.addEventListener("keydown", closeOnEscape);
    return () => window.removeEventListener("keydown", closeOnEscape);
  }, [recapSelectorOpen]);

  const onFile = async (file?: File) => {
    if (!file) return;
    setBusy(true);
    setError(null);
    try {
      const result = await parseSatisfactionFile(file);
      setRows(result.rows);
      setSourceName(file.name);
      setSheetName(result.sheetName);
      setSelectedDirection("Toutes les directions");
      setSelectedMetier("Tous les métiers");
      setVisibleRecapQuestions(null);
      setVisibleRecapAnswers({});
      setDetailFilter(null);
      setShowFullDetails(false);
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "Impossible de lire ce fichier.");
    } finally {
      setBusy(false);
    }
  };

  const directions = useMemo(
    () => [...new Set(rows.map((row) => row.direction.trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b, "fr")),
    [rows],
  );
  const metiers = useMemo(
    () => [...new Set(rows.map((row) => row.metier.trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b, "fr")),
    [rows],
  );
  const filteredRows = useMemo(
    () => rows.filter((row) =>
      (selectedDirection === "Toutes les directions" || row.direction === selectedDirection) &&
      (selectedMetier === "Tous les métiers" || row.metier === selectedMetier),
    ),
    [rows, selectedDirection, selectedMetier],
  );
  const detailRows = useMemo(
    () => detailFilter
      ? filteredRows.filter((row) => getDetailValue(row, detailFilter.field) === detailFilter.value)
      : filteredRows,
    [filteredRows, detailFilter],
  );
  const selectChartDetail = (field: DetailField, title: string, value: string) => {
    setDetailFilter({ field, title, value });
    setShowFullDetails(false);
  };
  const receivedReferenceBreakdown = useMemo(
    () => getBreakdown(filteredRows, "receivedReference"),
    [filteredRows],
  );
  const contactBreakdown = useMemo(() => getBreakdown(filteredRows, "contactEase"), [filteredRows]);
  const welcomeBreakdown = useMemo(() => getBreakdown(filteredRows, "welcomeQuality"), [filteredRows]);
  const clarityBreakdown = useMemo(() => getBreakdown(filteredRows, "clarity"), [filteredRows]);
  const resolutionBreakdown = useMemo(() => getBreakdown(filteredRows, "resolution"), [filteredRows]);
  const delaySatisfactionBreakdown = useMemo(() => getBreakdown(filteredRows, "delaySatisfaction"), [filteredRows]);
  const attemptCountBreakdown = useMemo(() => getBreakdown(filteredRows, "attemptCount"), [filteredRows]);
  const expectedDelayBreakdown = useMemo(() => getBreakdown(filteredRows, "expectedDelay"), [filteredRows]);
  const scoreBreakdown = useMemo(() => getScoreBreakdown(filteredRows), [filteredRows]);
  const questionRecap = useMemo(
    () => RECAP_QUESTIONS.map((question) => {
      const answers = getRecapAnswers(filteredRows, question.field);
      return {
        ...question,
        answers,
        total: answers.reduce((sum, answer) => sum + answer.value, 0),
      };
    }),
    [filteredRows],
  );
  const displayedQuestionRecap = useMemo(
    () => questionRecap
      .filter((question) => visibleRecapQuestions === null || visibleRecapQuestions.has(question.field))
      .map((question) => {
        const selectedAnswers = visibleRecapAnswers[question.field];
        const answers = selectedAnswers
          ? question.answers.filter((answer) => selectedAnswers.has(answer.name))
          : question.answers;
        return {
          ...question,
          answers,
          hasAvailableAnswers: question.answers.length > 0,
          total: answers.reduce((sum, answer) => sum + answer.value, 0),
        };
      }),
    [questionRecap, visibleRecapAnswers, visibleRecapQuestions],
  );
  const toggleRecapQuestion = (field: RecapField) => {
    setVisibleRecapQuestions((current) => {
      const next = new Set(current ?? RECAP_QUESTIONS.map((question) => question.field));
      if (next.has(field)) next.delete(field);
      else next.add(field);
      return next;
    });
  };
  const toggleRecapAnswer = (field: RecapField, answerName: string) => {
    const question = questionRecap.find((item) => item.field === field);
    if (!question) return;
    setVisibleRecapAnswers((current) => {
      const selected = new Set(current[field] ?? question.answers.map((answer) => answer.name));
      if (selected.has(answerName)) selected.delete(answerName);
      else selected.add(answerName);
      return { ...current, [field]: selected };
    });
  };
  const exportRecapToExcel = () => {
    setRecapExportError(null);
    try {
      const questionHeader = arabicQuestionnaire ? "السؤال" : "Question";
      const answerHeader = arabicQuestionnaire ? "الإجابة" : "Réponse";
      const countHeader = arabicQuestionnaire ? "العدد" : "Nombre";
      const noAnswer = arabicQuestionnaire ? "لا توجد إجابات" : "Aucune réponse";
      const totalLabel = arabicQuestionnaire ? "إجمالي الإجابات" : "Total réponses";
      const recapRows: (string | number)[][] = [];

      displayedQuestionRecap.forEach((question) => {
        const title = arabicQuestionnaire
          ? ARABIC_QUESTION_LABELS[question.field]
          : question.title;
        if (question.answers.length) {
          recapRows.push(...question.answers.map((answer) => [title, answer.name, answer.value]));
          recapRows.push([title, totalLabel, question.total]);
        } else {
          recapRows.push([title, noAnswer, 0]);
        }
      });

      const workbook = XLSXStyle.utils.book_new();
      const activeFilters = [
        selectedDirection === "Toutes les directions" ? null : `Direction: ${selectedDirection}`,
        selectedMetier === "Tous les métiers" ? null : `Métier: ${selectedMetier}`,
      ].filter((filter): filter is string => filter !== null);
      const filterSummary = activeFilters.length ? activeFilters.join(" · ") : "Toutes les directions et tous les métiers";
      const exportedAt = new Date().toLocaleString("fr-FR");

      const addReportSheet = (
        sheetName: string,
        title: string,
        subtitle: string,
        headers: string[],
        dataRows: (string | number)[][],
        columnWidths: number[],
      ) => {
        const worksheet = XLSXStyle.utils.aoa_to_sheet([
          [title],
          [subtitle],
          [],
          headers,
          ...dataRows,
        ]);
        const lastColumn = XLSXStyle.utils.encode_col(headers.length - 1);
        worksheet["!merges"] = [
          { s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } },
          { s: { r: 1, c: 0 }, e: { r: 1, c: headers.length - 1 } },
        ];
        worksheet["!cols"] = columnWidths.map((wch) => ({ wch }));
        worksheet["!rows"] = [{ hpt: 28 }, { hpt: 24 }, { hpt: 8 }, { hpt: 24 }];
        worksheet["!autofilter"] = {
          ref: `A4:${lastColumn}${Math.max(4, dataRows.length + 4)}`,
        };
        const tableBorder = {
          top: { style: "thin", color: { rgb: "CBD5E1" } },
          bottom: { style: "thin", color: { rgb: "CBD5E1" } },
          left: { style: "thin", color: { rgb: "CBD5E1" } },
          right: { style: "thin", color: { rgb: "CBD5E1" } },
        };
        const styles = {
          title: {
            font: { name: "Aptos Display", sz: 16, bold: true, color: { rgb: "FFFFFF" } },
            fill: { patternType: "solid", fgColor: { rgb: "0F172A" } },
            alignment: { horizontal: arabicQuestionnaire && sheetName === "Récapitulatif" ? "right" : "left", vertical: "center" },
            border: tableBorder,
          },
          subtitle: {
            font: { name: "Aptos", sz: 10, color: { rgb: "334155" } },
            fill: { patternType: "solid", fgColor: { rgb: "E0F2FE" } },
            alignment: { horizontal: "left", vertical: "center", wrapText: true },
            border: tableBorder,
          },
          header: {
            font: { name: "Aptos", sz: 10, bold: true, color: { rgb: "FFFFFF" } },
            fill: { patternType: "solid", fgColor: { rgb: "0369A1" } },
            alignment: { horizontal: "center", vertical: "center", wrapText: true },
            border: tableBorder,
          },
          body: {
            font: { name: "Aptos", sz: 10, color: { rgb: "1E293B" } },
            fill: { patternType: "solid", fgColor: { rgb: "FFFFFF" } },
            alignment: { vertical: "top", wrapText: true },
            border: tableBorder,
          },
          alternate: {
            font: { name: "Aptos", sz: 10, color: { rgb: "1E293B" } },
            fill: { patternType: "solid", fgColor: { rgb: "F1F5F9" } },
            alignment: { vertical: "top", wrapText: true },
            border: tableBorder,
          },
          total: {
            font: { name: "Aptos", sz: 10, bold: true, color: { rgb: "0F172A" } },
            fill: { patternType: "solid", fgColor: { rgb: "DBEAFE" } },
            alignment: { vertical: "center", wrapText: true },
            border: tableBorder,
          },
        };
        for (let rowIndex = 0; rowIndex < dataRows.length + 4; rowIndex += 1) {
          if (rowIndex === 2) continue;
          const isTotalRow =
            sheetName === "Récapitulatif" && dataRows[rowIndex - 4]?.[1] === totalLabel;
          for (let columnIndex = 0; columnIndex < headers.length; columnIndex += 1) {
            const address = XLSXStyle.utils.encode_cell({ r: rowIndex, c: columnIndex });
            const cell = worksheet[address] ?? (worksheet[address] = { t: "s", v: "" });
            if (rowIndex === 0) cell.s = styles.title;
            else if (rowIndex === 1) cell.s = styles.subtitle;
            else if (rowIndex === 3) cell.s = styles.header;
            else if (isTotalRow) cell.s = styles.total;
            else cell.s = (rowIndex - 4) % 2 === 0 ? styles.body : styles.alternate;
          }
        }
        XLSXStyle.utils.book_append_sheet(workbook, worksheet, sheetName);
      };

      addReportSheet(
        "Récapitulatif",
        arabicQuestionnaire ? "ملخص الإجابات" : "Récapitulatif des réponses",
        `${arabicQuestionnaire ? "تم التصدير في" : "Exporté le"} ${exportedAt} · ${filterSummary}`,
        [questionHeader, answerHeader, countHeader],
        recapRows,
        [76, 42, 16],
      );

      const detailHeaders = [
        "Nom client",
        "Téléphone",
        "Date enquête",
        "N° réclamation (SIGID)",
        "Date de la réclamation",
        "Référence reçue (2.1)",
        "Direction provinciale",
        "Ville",
        "Métier",
        "Téléopérateur",
        "Téléconseiller enquêteur",
        "Résultat",
        "Traitement / durée",
        "Appel / durée",
        "Temps d’attente",
        "Attente IVR",
        "Attente Queue",
        "Note superviseur",
        "Note téléopérateur",
        "Motif des tentatives",
        "Facilité de contact",
        "Qualité de l’accueil",
        "Tentatives d’appel",
        "Délai prévisionnel",
        "Clarté des explications",
        "Suggestion",
        "Note globale / 10",
        "Résolution de la réclamation",
        "Satisfaction du délai",
      ];
      const formatDate = (value: Date | null) => value?.toLocaleDateString("fr-FR") ?? "";
      const detailData = filteredRows.map((row) => [
        row.name,
        row.phone,
        formatDate(row.date),
        row.complaintNumber,
        formatDate(row.complaintDate),
        row.receivedReference,
        row.direction,
        row.city,
        row.metier,
        row.operator,
        row.interviewer,
        row.result,
        row.treatmentDuration,
        row.callDuration,
        row.waitTime,
        row.waitIvr,
        row.waitQueue,
        row.supervisorNote,
        row.operatorNote,
        row.attemptReason,
        row.contactEase,
        row.welcomeQuality,
        row.attemptCount,
        row.expectedDelay,
        row.clarity,
        row.suggestion,
        row.overallScore,
        row.resolution,
        row.delaySatisfaction,
      ]);
      addReportSheet(
        "Détails complets",
        "Détails complets des réponses",
        `${filteredRows.length.toLocaleString("fr-FR")} réponses · ${exportedAt} · ${filterSummary}`,
        detailHeaders,
        detailData,
        [24, 18, 16, 28, 20, 24, 26, 20, 22, 24, 28, 22, 20, 18, 18, 16, 18, 22, 22, 30, 24, 26, 18, 22, 28, 40, 16, 28, 26],
      );

      const date = new Date().toISOString().slice(0, 10);
      XLSXStyle.writeFile(workbook, `recapitulatif-satisfaction-${date}.xlsx`);
    } catch (reason) {
      setRecapExportError(
        reason instanceof Error ? reason.message : "Impossible d’exporter le récapitulatif.",
      );
    }
  };
  const topDirections = useMemo(() => getTopDirections(filteredRows), [filteredRows]);
  const averageScoresByDirection = useMemo(
    () => getAverageScoresByDirection(filteredRows),
    [filteredRows],
  );
  const operatorsCount = new Set(filteredRows.map((row) => row.operator.trim()).filter(Boolean)).size;
  const ratedResponses = filteredRows.filter((row) =>
    row.contactEase ||
    row.welcomeQuality ||
    row.clarity ||
    row.overallScore ||
    row.resolution ||
    row.delaySatisfaction,
  ).length;
  const ratedPercent = filteredRows.length ? Math.round((ratedResponses / filteredRows.length) * 100) : 0;
  const averageOverallScore = average(
    filteredRows
      .map((row) => parseScore(row.overallScore))
      .filter((score): score is number => score !== null),
  );
  const averageTreatmentDuration = average(
    filteredRows
      .map((row) => parseDurationSeconds(row.treatmentDuration))
      .filter((duration): duration is number => duration !== null),
  );
  const averageCallDuration = average(
    filteredRows
      .map((row) => parseDurationSeconds(row.callDuration))
      .filter((duration): duration is number => duration !== null),
  );
  const suggestionsCount = filteredRows.filter((row) => row.suggestion.trim()).length;
  const resultCounts = useMemo(() => {
    const counts = new Map<string, number>();
    filteredRows.forEach((row) => {
      const result = row.result.trim();
      if (result) counts.set(result, (counts.get(result) ?? 0) + 1);
    });
    return [...counts.entries()]
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value)
      .slice(0, 6);
  }, [filteredRows]);

  const compactDetailView = detailFilter !== null && !showFullDetails;

  return (
    <div className="mx-auto max-w-[1500px] space-y-8 px-4 pb-20 pt-10">
      {busy ? <LoadingOverlay label="Lecture de l’enquête en cours…" /> : null}
      <header className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <Link href="/" className="text-sm font-semibold text-sky-700 hover:text-indigo-600 dark:text-sky-300">
            ← Tableau de bord CRC
          </Link>
          <p className="mt-5 text-[11px] font-bold uppercase tracking-[0.22em] text-sky-600 dark:text-sky-300">
            Axilus · Expérience client
          </p>
          <h1 className="mt-2 text-3xl font-bold tracking-tight text-slate-900 dark:text-white sm:text-4xl">
            Enquête de satisfaction
          </h1>
          <p className="mt-3 max-w-2xl text-sm leading-relaxed text-slate-600 dark:text-slate-400">
            Analyse des retours, des notes, de la résolution et des temps de traitement par direction et métier.
          </p>
        </div>
        <div className="flex items-center gap-3">
          <Link href="/" className="rounded-2xl border border-slate-300 px-4 py-2 text-sm font-semibold text-slate-700 hover:bg-white/70 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800">
            Vue CRC
          </Link>
          <ThemeToggle />
        </div>
      </header>

      <Panel title="Importer les données" subtitle="Fichier Excel ou CSV contenant les colonnes de l’enquête de satisfaction">
        <div className="flex flex-wrap items-center gap-3">
          <label className="inline-flex cursor-pointer rounded-2xl bg-gradient-to-r from-sky-500 via-indigo-500 to-violet-500 px-5 py-3 text-sm font-semibold text-white shadow-lg shadow-indigo-500/20 transition hover:brightness-105">
            <input
              type="file"
              accept=".csv,.xls,.xlsx"
              className="hidden"
              onChange={(event) => {
                void onFile(event.currentTarget.files?.[0]);
                event.currentTarget.value = "";
              }}
            />
            Importer le fichier de l’enquête
          </label>
          {sourceName ? (
            <span className="rounded-full border border-emerald-200 bg-emerald-50/70 px-4 py-1.5 text-xs font-mono text-emerald-800 dark:border-emerald-800 dark:bg-emerald-950/40 dark:text-emerald-300">
              {sourceName} · {sheetName}
            </span>
          ) : null}
          {rows.length > 0 ? (
            <div className="ml-auto flex flex-wrap items-center gap-3">
              <label className="flex items-center gap-2 text-sm text-slate-600 dark:text-slate-300">
                Direction provinciale
                <select
                  value={selectedDirection}
                  onChange={(event) => setSelectedDirection(event.target.value)}
                  className="rounded-xl border border-slate-300 bg-white/80 px-3 py-2 text-slate-800 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                >
                  <option>Toutes les directions</option>
                  {directions.map((direction) => <option key={direction}>{direction}</option>)}
                </select>
              </label>
              <label className="flex items-center gap-2 text-sm text-slate-600 dark:text-slate-300">
                Métier
                <select
                  value={selectedMetier}
                  onChange={(event) => setSelectedMetier(event.target.value)}
                  className="rounded-xl border border-slate-300 bg-white/80 px-3 py-2 text-slate-800 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-100"
                >
                  <option>Tous les métiers</option>
                  {metiers.map((metier) => <option key={metier}>{metier}</option>)}
                </select>
              </label>
            </div>
          ) : null}
        </div>
        {error ? (
          <p role="alert" className="mt-4 rounded-xl border border-rose-300 bg-rose-50 px-4 py-3 text-sm text-rose-800 dark:border-rose-900 dark:bg-rose-950/40 dark:text-rose-200">
            {error}
          </p>
        ) : null}
      </Panel>

      {rows.length ? (
        <>
          <section className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
            <StatCard title="Réponses analysées" value={filteredRows.length.toLocaleString("fr-FR")} caption="Enregistrements de l’enquête" />
            <StatCard
              title="Note globale moyenne"
              value={averageOverallScore === null ? "—" : `${averageOverallScore.toFixed(1)} / 10`}
              caption="Sur les notes renseignées"
            />
            <StatCard
              title="Durée moyenne de traitement"
              value={formatDuration(averageTreatmentDuration)}
              caption="Temps de traitement"
            />
            <StatCard
              title="Durée moyenne d’appel"
              value={formatDuration(averageCallDuration)}
              caption="Durée des appels"
            />
            <StatCard
              title="Avis renseignés"
              value={`${ratedPercent} %`}
              caption={`${ratedResponses.toLocaleString("fr-FR")} ${ratedResponses === 1 ? "réponse avec une évaluation" : "réponses avec une évaluation"}`}
            />
            <StatCard title="Téléopérateurs" value={operatorsCount.toLocaleString("fr-FR")} caption="Opérateurs distincts renseignés" />
            <StatCard
              title="5.1 Suggestions d’amélioration"
              value={suggestionsCount.toLocaleString("fr-FR")}
              caption="Réponses à la question sur les suggestions"
            />
          </section>

          <section className="grid gap-6 xl:grid-cols-2">
            <p className="xl:col-span-2 text-sm text-slate-500 dark:text-slate-400">
              Cliquez sur un élément de graphique pour afficher les réponses correspondantes.
            </p>
            <div className="xl:col-span-2 flex justify-end">
              <button
                type="button"
                aria-pressed={arabicQuestionnaire}
                aria-label={arabicQuestionnaire ? "Afficher les graphiques en français" : "عرض المخططات باللغة العربية"}
                onClick={() => setArabicQuestionnaire((current) => !current)}
                className="rounded-xl border border-slate-300 px-4 py-2 text-sm font-semibold text-slate-700 hover:bg-white/70 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
              >
                {arabicQuestionnaire ? "Français" : "العربية"}
              </button>
            </div>
            <Panel title="Réponses par direction provinciale" subtitle="Les 7 directions avec le plus de réponses">
              <div className="h-72">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={topDirections} layout="vertical" margin={{ left: 12, right: 16 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#94a3b8" opacity={0.25} />
                    <XAxis type="number" allowDecimals={false} tick={{ fontSize: 11 }} />
                    <YAxis type="category" dataKey="direction" width={120} tick={{ fontSize: 11 }} />
                    <Tooltip />
                    <Bar
                      dataKey="responses"
                      name="Réponses"
                      fill="#6366f1"
                      radius={[0, 8, 8, 0]}
                      style={{ cursor: "pointer" }}
                      onClick={(entry) => {
                        const direction = getChartLabel(entry, "direction");
                        if (direction !== null) {
                          selectChartDetail("direction", "Direction provinciale", direction);
                        }
                      }}
                    />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </Panel>

            <RatingChart
              title="1.1 Avez-vous pu joindre facilement le CRC ?"
              data={contactBreakdown}
              field="contactEase"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="1.2 Comment évaluez-vous l'accueil du téléconseiller (écoute) ?"
              data={welcomeBreakdown}
              field="welcomeQuality"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="1.3 Combien d'appels avez-vous dû passer pour que votre demande soit prise en compte ?"
              subtitle="Nombre de réponses par nombre d'appels"
              data={attemptCountBreakdown}
              field="attemptCount"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="2.1 Avez-vous reçu un numéro de réclamation ou une référence de suivi ?"
              data={receivedReferenceBreakdown}
              field="receivedReference"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="2.2 Avez-vous été informé du délai prévisionnel (estimé) de traitement ?"
              subtitle="Nombre de réponses par délai prévu"
              data={expectedDelayBreakdown}
              field="expectedDelay"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="2.3 Le téléconseiller vous a-t-il clairement expliqué les suites à donner à votre réclamation ? (Les étapes de traitement de votre réclamation)"
              data={clarityBreakdown}
              field="clarity"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="3.1 Votre réclamation a-t-elle été résolue ?"
              data={resolutionBreakdown}
              field="resolution"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="3.2 Si résolue, êtes-vous satisfait du délai de résolution ?"
              data={delaySatisfactionBreakdown}
              field="delaySatisfaction"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <RatingChart
              title="4.1 Quelle note globale sur 10 donnez-vous à votre expérience avec le CRC ?"
              subtitle="Nombre de réponses par note"
              data={scoreBreakdown}
              field="overallScore"
              onSelect={selectChartDetail}
              arabic={arabicQuestionnaire}
            />
            <Panel
              title={arabicQuestionnaire
                ? "4.1 متوسط التقييم حسب المديرية الإقليمية"
                : "4.1 Note moyenne par direction provinciale"}
              subtitle={arabicQuestionnaire
                ? "متوسط التقييم من 10 حسب المديرية الإقليمية"
                : "Note moyenne sur 10 par direction provinciale"}
              dir={arabicQuestionnaire ? "rtl" : "ltr"}
            >
              {averageScoresByDirection.length ? (
                <div className="h-72">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart
                      data={averageScoresByDirection}
                      layout="vertical"
                      margin={{ left: 12, right: 16 }}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke="#94a3b8" opacity={0.25} />
                      <XAxis type="number" domain={[0, 10]} tick={{ fontSize: 11 }} />
                      <YAxis type="category" dataKey="direction" width={140} tick={{ fontSize: 11 }} />
                      <Tooltip />
                      <Bar
                        dataKey="average"
                        name={arabicQuestionnaire ? "المتوسط / 10" : "Moyenne / 10"}
                        fill="#0ea5e9"
                        radius={[0, 8, 8, 0]}
                        style={{ cursor: "pointer" }}
                        onClick={(entry) => {
                          const direction = getChartLabel(entry, "direction");
                          if (direction !== null) {
                            selectChartDetail(
                              "direction",
                              arabicQuestionnaire
                                ? "متوسط التقييم حسب المديرية الإقليمية"
                                : "Note moyenne par direction provinciale",
                              direction,
                            );
                          }
                        }}
                      />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              ) : (
                <p className="py-12 text-center text-sm text-slate-500">
                  {arabicQuestionnaire ? "لا توجد تقييمات مسجلة." : "Aucune note renseignée."}
                </p>
              )}
            </Panel>

            <Panel
              className="xl:col-span-2"
              title={arabicQuestionnaire ? "ملخص الإجابات" : "Récapitulatif des réponses"}
              subtitle={arabicQuestionnaire
                ? "عدد الإجابات لكل خيار، مع الإجمالي لكل سؤال"
                : "Nombre de réponses par choix, avec le total pour chaque question"}
              dir={arabicQuestionnaire ? "rtl" : "ltr"}
            >
              <div className="mb-4 flex flex-wrap items-center justify-between gap-3">
                <button
                  type="button"
                  onClick={() => setRecapSelectorOpen(true)}
                  className="rounded-xl border border-slate-300 px-4 py-2 text-sm font-semibold hover:bg-slate-100 dark:border-slate-700 dark:hover:bg-slate-800"
                >
                  {arabicQuestionnaire
                    ? "اختيار الأسئلة والإجابات"
                    : "Choisir les questions et réponses"}
                </button>
                <button
                  type="button"
                  onClick={exportRecapToExcel}
                  className="rounded-xl bg-emerald-600 px-4 py-2 text-sm font-semibold text-white transition hover:bg-emerald-700"
                >
                  {arabicQuestionnaire
                    ? "تصدير الملخص والتفاصيل إلى Excel"
                    : "Exporter le récapitulatif et les détails"}
                </button>
              </div>
              {recapExportError ? (
                <p role="alert" className="mb-4 rounded-xl border border-rose-300 bg-rose-50 px-4 py-3 text-sm text-rose-800 dark:border-rose-900 dark:bg-rose-950/40 dark:text-rose-200">
                  {recapExportError}
                </p>
              ) : null}
              <div className="overflow-auto">
                <table className={`w-full min-w-[700px] text-sm ${arabicQuestionnaire ? "text-right" : "text-left"}`}>
                  <thead className="bg-slate-100 text-slate-700 dark:bg-slate-800 dark:text-slate-200">
                    <tr>
                      <th className="px-3 py-2 font-semibold">{arabicQuestionnaire ? "السؤال" : "Question"}</th>
                      <th className="px-3 py-2 font-semibold">{arabicQuestionnaire ? "الإجابة" : "Réponse"}</th>
                      <th className="px-3 py-2 text-right font-semibold">{arabicQuestionnaire ? "العدد" : "Nombre"}</th>
                    </tr>
                  </thead>
                  {displayedQuestionRecap.map((question) => (
                    <tbody key={question.title} className="border-t border-slate-200 dark:border-slate-700">
                      {question.answers.length ? (
                        <>
                          {question.answers.map((answer, index) => (
                            <tr key={answer.name}>
                              {index === 0 ? (
                                <th
                                  rowSpan={question.answers.length + 1}
                                  scope="rowgroup"
                                  className="max-w-[520px] px-3 py-2 align-top font-medium"
                                >
                                  {arabicQuestionnaire
                                    ? ARABIC_QUESTION_LABELS[question.field]
                                    : question.title}
                                </th>
                              ) : null}
                              <td dir="auto" className="px-3 py-2">{answer.name}</td>
                              <td className="px-3 py-2 text-right tabular-nums">
                                {answer.value.toLocaleString("fr-FR")}
                              </td>
                            </tr>
                          ))}
                          <tr className="font-semibold">
                            <td className="px-3 py-2">
                              {arabicQuestionnaire ? "إجمالي الإجابات" : "Total réponses"}
                            </td>
                            <td className="px-3 py-2 text-right tabular-nums">
                              {question.total.toLocaleString("fr-FR")}
                            </td>
                          </tr>
                        </>
                      ) : (
                        <tr>
                          <th scope="row" className="px-3 py-2 font-medium">
                            {arabicQuestionnaire
                              ? ARABIC_QUESTION_LABELS[question.field]
                              : question.title}
                          </th>
                          <td className="px-3 py-2 text-slate-500">
                            {question.hasAvailableAnswers
                              ? (arabicQuestionnaire ? "لم يتم اختيار إجابات" : "Aucun choix sélectionné")
                              : (arabicQuestionnaire ? "لا توجد إجابات" : "Aucune réponse")}
                          </td>
                          <td className="px-3 py-2 text-right tabular-nums">0</td>
                        </tr>
                      )}
                    </tbody>
                  ))}
                  {displayedQuestionRecap.length === 0 ? (
                    <tbody>
                      <tr>
                        <td colSpan={3} className="px-3 py-6 text-center text-slate-500">
                          {arabicQuestionnaire
                            ? "لم يتم اختيار أي سؤال للعرض."
                            : "Aucune question sélectionnée pour l’affichage."}
                        </td>
                      </tr>
                    </tbody>
                  ) : null}
                </table>
              </div>
            </Panel>
            {recapSelectorOpen ? (
              <div
                className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-950/60 p-4"
                onMouseDown={(event) => {
                  if (event.target === event.currentTarget) setRecapSelectorOpen(false);
                }}
              >
                <section
                  role="dialog"
                  aria-modal="true"
                  aria-labelledby="recap-selector-title"
                  dir={arabicQuestionnaire ? "rtl" : "ltr"}
                  className="glass-panel max-h-[85vh] w-full max-w-3xl overflow-hidden p-5 shadow-2xl sm:p-6"
                >
                  <div className="mb-4 flex items-start justify-between gap-4">
                    <div>
                      <h3 id="recap-selector-title" className="text-lg font-semibold">
                        {arabicQuestionnaire
                          ? "اختيار الأسئلة والإجابات المعروضة"
                          : "Choisir les questions et réponses à afficher"}
                      </h3>
                      <p className="mt-1 text-sm text-slate-600 dark:text-slate-400">
                        {arabicQuestionnaire
                          ? "حدد الأسئلة والإجابات التي تريد تضمينها في الملخص."
                          : "Sélectionnez les questions et réponses à inclure dans le récapitulatif."}
                      </p>
                    </div>
                    <button
                      ref={recapSelectorCloseRef}
                      type="button"
                      onClick={() => setRecapSelectorOpen(false)}
                      aria-label={arabicQuestionnaire ? "إغلاق" : "Fermer"}
                      className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm font-semibold dark:border-slate-700"
                    >
                      ×
                    </button>
                  </div>
                  <div className="max-h-[calc(85vh-160px)] space-y-4 overflow-y-auto pe-1">
                    {questionRecap.map((question) => {
                      const questionVisible =
                        visibleRecapQuestions === null || visibleRecapQuestions.has(question.field);
                      const selectedAnswers = visibleRecapAnswers[question.field];
                      return (
                        <fieldset
                          key={question.field}
                          className="rounded-lg border border-slate-200 p-3 dark:border-slate-700"
                        >
                          <legend className="sr-only">
                            {arabicQuestionnaire
                              ? ARABIC_QUESTION_LABELS[question.field]
                              : question.title}
                          </legend>
                          <label className="flex items-start gap-2 text-sm font-medium">
                            <input
                              type="checkbox"
                              checked={questionVisible}
                              onChange={() => toggleRecapQuestion(question.field)}
                              className="mt-1"
                            />
                            <span>
                              {arabicQuestionnaire
                                ? ARABIC_QUESTION_LABELS[question.field]
                                : question.title}
                            </span>
                          </label>
                          {question.answers.length ? (
                            <div className="mt-2 flex flex-wrap gap-x-4 gap-y-2 ps-6">
                              {question.answers.map((answer) => (
                                <label key={answer.name} className="flex items-center gap-2 text-sm">
                                  <input
                                    type="checkbox"
                                    checked={selectedAnswers
                                      ? selectedAnswers.has(answer.name)
                                      : true}
                                    onChange={() => toggleRecapAnswer(question.field, answer.name)}
                                    className="mt-0.5"
                                  />
                                  <span dir="auto">{answer.name}</span>
                                </label>
                              ))}
                            </div>
                          ) : null}
                        </fieldset>
                      );
                    })}
                  </div>
                  <div className="mt-4 flex flex-wrap justify-between gap-3 border-t border-slate-200 pt-4 dark:border-slate-700">
                    <button
                      type="button"
                      onClick={() => {
                        setVisibleRecapQuestions(null);
                        setVisibleRecapAnswers({});
                      }}
                      className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm font-semibold hover:bg-slate-100 dark:border-slate-700 dark:hover:bg-slate-800"
                    >
                      {arabicQuestionnaire ? "إعادة ضبط الاختيارات" : "Réinitialiser la sélection"}
                    </button>
                    <button
                      type="button"
                      onClick={() => setRecapSelectorOpen(false)}
                      className="rounded-lg bg-sky-600 px-4 py-1.5 text-sm font-semibold text-white hover:bg-sky-700"
                    >
                      {arabicQuestionnaire ? "تم" : "Terminé"}
                    </button>
                  </div>
                </section>
              </div>
            ) : null}

            <Panel title="Résultat des enquêtes" subtitle="Répartition des valeurs renseignées">
              {resultCounts.length ? (
                <div className="h-72">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={resultCounts}
                        dataKey="value"
                        nameKey="name"
                        cx="50%"
                        cy="50%"
                        outerRadius={100}
                        label
                        style={{ cursor: "pointer" }}
                        onClick={(entry) => {
                          const result = getChartLabel(entry, "name");
                          if (result !== null) selectChartDetail("result", "Résultat des enquêtes", result);
                        }}
                      >
                        {resultCounts.map((entry, index) => (
                          <Cell key={entry.name} fill={CHART_COLORS[index % CHART_COLORS.length]} />
                        ))}
                      </Pie>
                      <Tooltip />
                    </PieChart>
                  </ResponsiveContainer>
                </div>
              ) : (
                <p className="py-12 text-center text-sm text-slate-500">Aucun résultat renseigné.</p>
              )}
            </Panel>

          </section>
          {detailFilter ? (
            <div
              className="fixed inset-0 z-[110] flex items-center justify-center bg-slate-950/65 p-3 backdrop-blur-sm sm:p-6"
              onMouseDown={(event) => {
                if (event.target === event.currentTarget) setDetailFilter(null);
              }}
            >
              <section
                role="dialog"
                aria-modal="true"
                aria-labelledby="chart-details-title"
                className="flex max-h-[92vh] w-full max-w-7xl flex-col overflow-hidden rounded-3xl border border-white/40 bg-white shadow-2xl dark:border-slate-700 dark:bg-slate-900"
              >
                <header className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-200 bg-gradient-to-r from-sky-50 via-white to-indigo-50 px-5 py-4 dark:border-slate-700 dark:from-slate-900 dark:via-slate-900 dark:to-indigo-950/40 sm:px-7">
                  <div className="min-w-0">
                    <p className="text-xs font-bold uppercase tracking-[0.18em] text-sky-700 dark:text-sky-300">
                      Détail du graphique
                    </p>
                    <h2 id="chart-details-title" className="mt-1 text-xl font-bold text-slate-900 dark:text-white">
                      {detailFilter.title}
                    </h2>
                    <div className="mt-3 flex flex-wrap items-center gap-2">
                      <span className="rounded-full bg-sky-100 px-3 py-1 text-sm font-semibold text-sky-900 dark:bg-sky-900/60 dark:text-sky-100">
                        {detailFilter.value}
                      </span>
                      <span className="text-sm text-slate-500 dark:text-slate-400">
                        {detailRows.length.toLocaleString("fr-FR")} réponse{detailRows.length === 1 ? "" : "s"}
                      </span>
                    </div>
                  </div>
                  <div className="flex shrink-0 items-center gap-2">
                    <button
                      type="button"
                      onClick={() => setShowFullDetails((current) => !current)}
                      className="rounded-xl border border-slate-300 px-3 py-2 text-sm font-semibold text-slate-700 transition hover:bg-white dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                    >
                      {showFullDetails ? "Vue simplifiée" : "Afficher les détails complets"}
                    </button>
                    <button
                      ref={detailPopupCloseRef}
                      type="button"
                      onClick={() => setDetailFilter(null)}
                      aria-label="Fermer les détails"
                      className="flex h-10 w-10 items-center justify-center rounded-full border border-slate-300 text-xl text-slate-600 transition hover:bg-white dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
                    >
                      ×
                    </button>
                  </div>
                </header>
                <div className="min-h-0 flex-1 p-4 sm:p-6">
                  <div className="h-full max-h-[65vh] overflow-auto rounded-2xl border border-slate-200 dark:border-slate-700">
                    <table className={`w-full ${compactDetailView ? "min-w-[700px]" : "min-w-[2000px]"} text-left text-xs`}>
                      <thead className="sticky top-0 z-10 bg-slate-100 text-slate-700 shadow-sm dark:bg-slate-800 dark:text-slate-200">
                        <tr>
                          {(compactDetailView
                            ? ["Nom client", "Téléphone", "Date enquête", "N° réclamation (SIGID)"]
                            : [
                              "Nom client",
                              "Téléphone",
                              "Date enquête",
                              "N° réclamation (SIGID)",
                              "Date de la réclamation",
                              "Référence reçue (2.1)",
                              "Direction provinciale",
                              "Ville",
                              "Métier",
                              "Téléopérateur",
                              "Téléconseiller enquêteur",
                              "Résultat",
                              "Traitement / durée",
                              "Appel / durée",
                              "Note superviseur",
                              "Note téléopérateur",
                              "Motif des tentatives",
                              "Facilité de contact",
                              "Qualité de l’accueil",
                              "Tentatives d’appel",
                              "Délai prévisionnel",
                              "Clarté des explications",
                              "Note globale / 10",
                              "Résolution de la réclamation",
                              "Satisfaction du délai",
                              "Suggestion (5.1)",
                            ]).map((header) => (
                            <th key={header} className="whitespace-nowrap px-4 py-3 text-left font-semibold">{header}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {detailRows.length ? detailRows.slice(0, 500).map((row, index) => (
                          <tr
                            key={`${row.direction}-${row.metier}-${row.date?.getTime() ?? "sans-date"}-${index}`}
                            className="border-t border-slate-200/80 even:bg-slate-50/80 dark:border-slate-700/80 dark:even:bg-slate-800/40"
                          >
                            {compactDetailView ? (
                              <>
                                <td className="whitespace-nowrap px-4 py-3">{row.name || "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.phone || "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.date?.toLocaleDateString("fr-FR") ?? "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.complaintNumber || "—"}</td>
                              </>
                            ) : (
                              <>
                                <td className="whitespace-nowrap px-4 py-3">{row.name || "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.phone || "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.date?.toLocaleDateString("fr-FR") ?? "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.complaintNumber || "—"}</td>
                                <td className="whitespace-nowrap px-4 py-3">{row.complaintDate?.toLocaleDateString("fr-FR") ?? "—"}</td>
                                <td className="px-4 py-3">{row.receivedReference || "—"}</td>
                                <td className="px-4 py-3">{row.direction || "—"}</td>
                                <td className="px-4 py-3">{row.city || "—"}</td>
                                <td className="px-4 py-3">{row.metier || "—"}</td>
                                <td className="px-4 py-3">{row.operator || "—"}</td>
                                <td className="px-4 py-3">{row.interviewer || "—"}</td>
                                <td className="px-4 py-3">{row.result || "—"}</td>
                                <td className="px-4 py-3">{row.treatmentDuration || "—"}</td>
                                <td className="px-4 py-3">{row.callDuration || "—"}</td>
                                <td className="px-4 py-3">{row.supervisorNote || "—"}</td>
                                <td className="px-4 py-3">{row.operatorNote || "—"}</td>
                                <td className="px-4 py-3">{row.attemptReason || "—"}</td>
                                <td className="px-4 py-3">{row.contactEase || "—"}</td>
                                <td className="px-4 py-3">{row.welcomeQuality || "—"}</td>
                                <td className="px-4 py-3">{row.attemptCount || "—"}</td>
                                <td className="px-4 py-3">{row.expectedDelay || "—"}</td>
                                <td className="px-4 py-3">{row.clarity || "—"}</td>
                                <td className="px-4 py-3">{row.overallScore || "—"}</td>
                                <td className="px-4 py-3">{row.resolution || "—"}</td>
                                <td className="px-4 py-3">{row.delaySatisfaction || "—"}</td>
                                <td className="px-4 py-3">{row.suggestion || "—"}</td>
                              </>
                            )}
                          </tr>
                        )) : (
                          <tr>
                            <td colSpan={compactDetailView ? 4 : 26} className="px-4 py-12 text-center text-slate-500">
                              Aucune réponse ne correspond à ce filtre.
                            </td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>
                  {detailRows.length > 500 ? (
                    <p className="pt-3 text-center text-xs text-slate-500">
                      Affichage limité aux 500 premières lignes.
                    </p>
                  ) : null}
                </div>
              </section>
            </div>
          ) : null}
        </>
      ) : (
        <Panel title="Prêt à analyser votre enquête">
          <p className="py-8 text-center text-sm text-slate-600 dark:text-slate-300">
            Importez le classeur de satisfaction pour afficher les indicateurs, tendances et répartitions des réponses.
          </p>
        </Panel>
      )}
    </div>
  );
}
