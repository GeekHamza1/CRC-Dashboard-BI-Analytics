"use client";

/* eslint-disable @typescript-eslint/no-explicit-any */
import { useTheme } from "next-themes";
import { type ReactNode, useEffect, useMemo, useRef, useState } from "react";
import {
  Area,
  AreaChart,
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Legend,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import Link from "next/link";

import {
  applyFilters,
  chartSemanticPalette,
  classifyStatus,
  defaultDashboardFilters,
  globalKpis,
  hourlyCallDistribution,
  isEmptyField,
  operatorRanking,
  queueAbandonTimeline,
  resultDailySeries,
  resultHourlySeries,
  parseQueueSeconds,
  pivotMétierParRégion,
  pivotNatureParRégion,
  pivotRésultatParRégion,
  rowHasQueueWait,
  shiftResultDistribution,
  type DashboardFilters,
} from "@/lib/crc-analytics";
import {
  AGGREGATE_VOLUME_BAR,
  compareResultBuckets,
  getResultColor,
} from "@/lib/constants/chart-colors";
import {
  REGION_COLORS,
  REGION_ORDER,
  REGION_SHORT,
  normalizePhoneLinesSource,
} from "@/lib/crc-constants";
import { parseImportedFile } from "@/lib/crc-parser";
import {
  type CrcChartKey,
  type CrcKpiKey,
  type CrcReportConfig,
  type CrcTableKey,
  type ExcelSheetKey,
  type PdfBundleKey,
  type PptxSlideKey,
  type RawColumnKey,
  CRC_CHART_KEYS,
  CRC_KPI_KEYS,
  CRC_TABLE_KEYS,
  RAW_COLUMN_KEYS,
  defaultCrcReportConfig,
  loadCrcReportConfig,
  resetCrcReportConfig,
  saveCrcReportConfig,
} from "@/lib/crc-report-config";
import { CrcProvincesPieWidget } from "@/components/crc/crc-provinces-pie-widget";
import { CrcRegionPivotWidget } from "@/components/crc/crc-region-pivot-widget";
import { CrcRegionResultCardWidget } from "@/components/crc/crc-region-result-card-widget";
import { CrcRawPreviewWidget } from "@/components/crc/crc-raw-preview-widget";
import { CrcTeleopStatsWidget } from "@/components/crc/crc-teleop-stats-widget";
import { captureRefToDataUrl } from "@/lib/crc-export-engine";
import {
  exportInvestigationExcel,
  exportInvestigationPdf,
  exportInvestigationPptx,
  type InvestigationColumnKey,
} from "@/lib/crc-export-engine";
import {
  defaultCrcColumnVisibility,
  type CrcColumnVisibilityState,
  type RegionPivotId,
  type TeleOpMetricKey,
} from "@/lib/crc-export-helpers";
import { exportCrcExcel } from "@/lib/export-excel";
import { exportCrcPdf } from "@/lib/export-pdf";
import { exportCrcPowerPoint } from "@/lib/export-pptx";

import type { CrcRow } from "@/lib/crc-types";
import { ThemeToggle } from "@/components/theme-toggle";
import { LoadingOverlay } from "@/components/loading-overlay";

function GlassCard({
  title,
  subtitle,
  accent,
  children,
  action,
  className,
}: {
  title?: string;
  subtitle?: string;
  accent?: string;
  children: React.ReactNode;
  action?: React.ReactNode;
  className?: string;
}) {
  return (
    <section className={`glass-panel p-5 sm:p-6 hover:-translate-y-0.5 hover:shadow-2xl hover:shadow-slate-900/10 dark:hover:shadow-slate-950/40 motion-safe:animate-fade-in ${className ?? ""}`.trim()}>
      <div className="flex flex-col gap-1 sm:flex-row sm:items-start sm:justify-between mb-4">
        <div>
          {title && (
            <h3 className="text-lg font-semibold tracking-tight text-slate-900 dark:text-slate-50">
              {title}
            </h3>
          )}
          {subtitle && (
            <p className="text-sm text-slate-600 dark:text-slate-400 mt-0.5">{subtitle}</p>
          )}
          {accent && (
            <p className="text-xs font-medium text-sky-600 dark:text-sky-300 mt-1">{accent}</p>
          )}
        </div>
        {action}
      </div>
      {children}
    </section>
  );
}

const INVESTIGATION_COLS: InvestigationColumnKey[] = [
  "datetime",
  "teleop",
  "resultat",
  "metier",
  "region",
  "phone",
  "nature",
];

function formatDateTime(d: Date | null) {
  if (!d) return "";
  return `${d.toLocaleDateString("fr-FR")} à ${d.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })}`;
}

const CHART_LABEL_FR: Record<CrcChartKey, string> = {
  geoBars: "Appels par région",
  geoDonut: "Répartition géographique",
  statusPie: "Répartition des résultats des appels",
  waitedResultPie: "Résultats des Appels orientés vers la file d’attente.",
  provincesPie: "Provinces par région",
  soussPhonePie: "Appels Souss-Massa",
  callResultsArea: "Évolution des résultats des appels",
  queueAbandonTimeline: "Appels en file d’attente et abandonnés",
  dailyArea: "Évolution des appels par région",
  monthlyBars: "Nombre d'appels par mois et par région",
  shiftBars: "Répartition shifts horaires",
  peakHours: "Heures de pointe d'appels",
  teleopBars: "Classement des téléopérateurs",
  regionCards: "Cartes région Drâa / Laâyoune / Souss-Massa/ Inconnu",
};

const TABLE_LABEL_FR: Record<CrcTableKey, string> = {
  pivotResult: "Résultat par région",
  pivotMetier: "Métier par région",
  pivotNature: "Nature par région",
  teleOpStats: "Table Statistiques des téléopérateurs",
  rawPreview: "Liste des appels et des tickets",
};

const PDF_BLOCK_LABELS: { id: PdfBundleKey; label: string }[] = [
  { id: "kpisCards", label: "PDF — Bandeau KPI (cartes synthèse)" },
  { id: "summaryCharts", label: "PDF — Graphes recap globaux & horaires" },
  { id: "pivotResultTable", label: "PDF — Tableau Résultat par région" },
  { id: "trendsCharts", label: "PDF — Courbes journalière & mensuelle" },
  { id: "metierNatureTables", label: "PDF — Tables Métier & Nature" },
  { id: "teleopPage", label: "PDF — Page téléopérateurs" },
  { id: "horaires", label: "PDF — Page horaires & shifts" },
];

const EXCEL_SHEET_LABELS: { id: ExcelSheetKey; label: string }[] = [
  { id: "readme", label: "Feuille README" },
  { id: "kpis", label: "Synthèse KPI" },
  { id: "flat", label: "Données brutes" },
  { id: "pivotResult", label: "Résultat par région" },
  { id: "pivotMetier", label: "Métier par région" },
  { id: "pivotNature", label: "Nature par région" },
  { id: "operators", label: "Classement des téléopérateurs" },
  { id: "daily", label: "Évolution journalière" },
  { id: "hourly", label: "Appels par heure" },
  { id: "monthly", label: "Évolution mensuelle" },
  { id: "shifts", label: "Shifts horaires" },
];

const PPTX_BLOCK_LABELS: { id: PptxSlideKey; label: string }[] = [
  { id: "cover", label: "Diapo couverture" },
  { id: "kpi", label: "Diapo KPI régions" },
  { id: "results", label: "Diapo résultats + tendance" },
  { id: "metier", label: "Diapo métiers" },
  { id: "operators", label: "Diapo téléopérateurs" },
  { id: "hourly", label: "Diapo heures de pointe" },
  { id: "shifts", label: "Diapo shifts horaires" },
  { id: "definitions", label: "Diapo définitions + mensuel" },
];

const KPI_LABEL_FR: Record<CrcKpiKey, string> = {
  totalVolume: "Total Appels",
  abandons: "Appels abandonnés",
  decrochesInterrompus: "Appels décrochés interrompus",
  informes: "Clients informés",
  tickets: "Tickets transmis",
  teleopsDistinct: "Téléopérateurs actifs",
  avgWaitingTime: "Temps d'attente moyen",
  clientsWaited: "Appels orientés vers la file d’attente.",
  pctClientsWaited: "% d'appels orientés vers la file d’attente.",
  pctInformes: "Part clients informés",
  pctTickets: "% tickets transmis",
  coverage: "Couverture filtre",
};

const RAW_PREVIEW_COLUMNS: {
  key: RawColumnKey;
  label: string;
  tdClass?: string;
  cell: (r: CrcRow) => ReactNode;
}[] = [
  {
    key: "date",
    label: "Date",
    cell: (r) => (r.date ? r.date.toLocaleDateString("fr-FR") : ""),
  },
  {
    key: "resultatRaw",
    label: "Résultat (Excel)",
    cell: (r) => (
      <span className="font-semibold" style={{ color: getResultColor(r.résultat) }}>
        {r.résultatRaw || "—"}
      </span>
    ),
  },
  {
    key: "teleop",
    label: "Téléopérateur",
    cell: (r) => r.téléopérateur,
  },
  { key: "metier", label: "Métier", cell: (r) => r.metier },
  {
    key: "nature",
    label: "Nature",
    cell: (r) => r.natureRéclamation,
  },
  {
    key: "regionCanon",
    label: "Région canon",
    cell: (r) => (
      <span className="font-semibold" style={{ color: REGION_COLORS[r.régionCanon] }}>
        {REGION_SHORT[r.régionCanon]}
      </span>
    ),
  },
  {
    key: "regionsource",
    label: "Région brute",
    cell: (r) => r.regions,
  },
  {
    key: "valid",
    label: "Valide ?",
    cell: (r) => (
      <span className={r.valid ? "" : "text-rose-600 dark:text-rose-400"}>
        {r.valid ? "oui" : "non"}
      </span>
    ),
  },
  {
    key: "phone",
    label: "Téléphone",
    tdClass: "font-mono text-[10px]",
    cell: (r) => r.téléphone,
  },
];

export default function CrcDashboard() {
  const { resolvedTheme } = useTheme();
  const [mounted, setMounted] = useState(false);
  useEffect(() => setMounted(true), []);

  const [reportConfig, setReportConfig] = useState<CrcReportConfig>(() =>
    typeof window !== "undefined" ? loadCrcReportConfig() : defaultCrcReportConfig(),
  );

  useEffect(() => {
    setReportConfig(loadCrcReportConfig());
  }, []);

  const persistReportConfig = (next: CrcReportConfig) => {
    setReportConfig(next);
    saveCrcReportConfig(next);
  };

  const isDark = mounted && resolvedTheme === "dark";
  const palette = useMemo(() => chartSemanticPalette(isDark), [isDark]);

  const [rows, setRows] = useState<CrcRow[]>([]);
  const [sourceLabel, setSourceLabel] = useState("");
  const [headerDateLabel, setHeaderDateLabel] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [importError, setImportError] = useState<string | null>(null);
  const [filters, setFilters] = useState<DashboardFilters>(defaultDashboardFilters());
  const [configOpen, setConfigOpen] = useState(false);
  const [displaySettingsOpen, setDisplaySettingsOpen] = useState(false);
  const [exportUsesFilters, setExportUsesFilters] = useState(true);
  const [resultTimelineGranularity, setResultTimelineGranularity] = useState<"day" | "hour">("day");
  const [queueAbandonGranularity, setQueueAbandonGranularity] = useState<"day" | "hour">("day");

  const onFile = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
    setBusy(true);
    setImportError(null);
    try {
      const parsed = await parseImportedFile(file);
      setRows(parsed.rows);
      setHeaderDateLabel(parsed.headerDateLabel ?? null);
      setSourceLabel(file.name);
      const ops = [...new Set(parsed.rows.map((r) => r.téléopérateur))].sort((a, b) =>
        a.localeCompare(b, "fr"),
      );
      const res = [...new Set(parsed.rows.map((r) => r.résultat))].sort((a, b) =>
        a.localeCompare(b, "fr"),
      );
      const pls = [...new Set(parsed.rows.map((r) => normalizePhoneLinesSource(r.phoneLinesSource)))].sort((a, b) =>
        a.localeCompare(b, "fr"),
      );
      const met = [...new Set(parsed.rows.map((r) => r.metier))].filter(Boolean).sort((a, b) =>
        a.localeCompare(b, "fr"),
      );
      const prov = [...new Set(parsed.rows.map((r) => r.provinces))].filter(Boolean).sort((a, b) =>
        a.localeCompare(b, "fr"),
      );
      /** reset filtres fichier and auto-fill date bounds from data */
      const dates = parsed.rows.map((r) => r.date).filter(Boolean) as Date[];
      const iso = (d: Date) => d.toISOString().slice(0, 10);
      const dateFrom = dates.length ? iso(new Date(Math.min(...dates.map((d) => d.getTime())))) : null;
      const dateTo = dates.length ? iso(new Date(Math.max(...dates.map((d) => d.getTime())))) : null;
      setFilters({
        ...defaultDashboardFilters(),
        téléopérateurs: ops,
        résultats: res,
        phoneLinesSource: pls,
        metiers: met,
        provinces: prov,
        régions: [...REGION_ORDER],
        dateFrom,
        dateTo,
      });
      setColumnVisibility(defaultCrcColumnVisibility());
    } catch (error) {
      setImportError(
        error instanceof Error
          ? error.message
          : "Impossible de lire ce fichier. Vérifiez son format et réessayez.",
      );
    } finally {
      setBusy(false);
    }
  };

  /** empty télé/rés filt set = désactivé ⇒ pas de sous-ensemble forcé après init */
  const effectiveFilters = useMemo(() => {
    const téléAll = [...new Set(rows.map((r) => r.téléopérateur))];
    const résAll = [...new Set(rows.map((r) => r.résultat))];
    const plsAll = [...new Set(rows.map((r) => normalizePhoneLinesSource(r.phoneLinesSource)))];
    const metAll = [...new Set(rows.map((r) => r.metier))].filter(Boolean);
    const provAll = [...new Set(rows.map((r) => r.provinces))].filter(Boolean);
    return {
      ...filters,
      téléopérateurs:
        filters.téléopérateurs.length > 0 &&
        filters.téléopérateurs.length < téléAll.length &&
        téléAll.length > 0
          ? filters.téléopérateurs
          : [],
      résultats:
        filters.résultats.length > 0 &&
        filters.résultats.length < résAll.length &&
        résAll.length > 0
          ? filters.résultats
          : [],
      phoneLinesSource:
        filters.phoneLinesSource.length > 0 &&
        filters.phoneLinesSource.length < plsAll.length &&
        plsAll.length > 0
          ? filters.phoneLinesSource
          : [],
      metiers:
        filters.metiers.length > 0 &&
        filters.metiers.length < metAll.length &&
        metAll.length > 0
          ? filters.metiers
          : [],
      provinces:
        filters.provinces.length > 0 &&
        filters.provinces.length < provAll.length &&
        provAll.length > 0
          ? filters.provinces
          : [],
    };
  }, [filters, rows]);

  const filteredRows = useMemo(() => applyFilters(rows, effectiveFilters), [rows, effectiveFilters]);
  const dateBounds = useMemo(() => {
    const ds = rows.map((r) => r.date).filter(Boolean) as Date[];
    if (!ds.length) return { min: null as string | null, max: null as string | null };
    const min = new Date(Math.min(...ds.map((d) => d.getTime())));
    const max = new Date(Math.max(...ds.map((d) => d.getTime())));
    const iso = (d: Date) => d.toISOString().slice(0, 10);
    return { min: iso(min), max: iso(max) };
  }, [rows]);
  const shiftDistribution = useMemo(() => shiftResultDistribution(filteredRows), [filteredRows]);
  const hourlyCallSeries = useMemo(() => hourlyCallDistribution(filteredRows), [filteredRows]);
  const shiftWaitBuckets = useMemo(
    () => {
      const buckets = [
        { label: "00h–08h", min: 0, max: 7, count: 0 },
        { label: "08h–16h", min: 8, max: 15, count: 0 },
        { label: "16h–00h", min: 16, max: 23, count: 0 },
      ];

      for (const row of filteredRows) {
        if (!row.date) continue;
        const hour = row.date.getHours();
        const bucket = buckets.find((b) => hour >= b.min && hour <= b.max);
        if (!bucket) continue;
        if (rowHasQueueWait(row)) {
          bucket.count += 1;
        }
      }

      return buckets;
    },
    [filteredRows],
  );
  const [metierResultatFilter, setMetierResultatFilter] = useState("all");

  const visibleRegions = useMemo(
    () => REGION_ORDER.filter((region) => filteredRows.some((row) => row.régionCanon === region)),
    [filteredRows],
  );

  const kpis = useMemo(() => globalKpis(filteredRows), [filteredRows]);
  const pivotResult = useMemo(() => pivotRésultatParRégion(filteredRows), [filteredRows]);
  const pivotMet = useMemo(() => {
  const scoped =
    metierResultatFilter === "all"
      ? filteredRows
      : filteredRows.filter(
          (r) => r.résultat === metierResultatFilter,
        );

  return pivotMétierParRégion(scoped);
}, [filteredRows, metierResultatFilter]);
  const pivotNat = useMemo(() => pivotNatureParRégion(filteredRows), [filteredRows]);
  const résultatSérieJour = useMemo(() => resultDailySeries(filteredRows), [filteredRows]);
  const résultatSérieHeure = useMemo(() => resultHourlySeries(filteredRows), [filteredRows]);
  const queueAbandonSeries = useMemo(
    () => queueAbandonTimeline(filteredRows, queueAbandonGranularity),
    [filteredRows, queueAbandonGranularity],
  );
  const téléopRanking = useMemo(() => operatorRanking(filteredRows), [filteredRows]);

  const téléOptions = [...new Set(rows.map((r) => r.téléopérateur))].sort((a, b) =>
    a.localeCompare(b, "fr"),
  );
  const résOptions = [...new Set(rows.map((r) => r.résultat))].sort((a, b) =>
    a.localeCompare(b, "fr"),
  );
  const phoneLinesSourceOptions = [...new Set(rows.map((r) => normalizePhoneLinesSource(r.phoneLinesSource)))].sort((a, b) =>
    a.localeCompare(b, "fr"),
  );
  const metierOptions = [...new Set(rows.map((r) => r.metier))].filter(Boolean).sort((a, b) =>
    a.localeCompare(b, "fr"),
  );
  const provincesOptions = [...new Set(rows.map((r) => r.provinces))].filter(Boolean).sort((a, b) =>
    a.localeCompare(b, "fr"),
  );
  const metierResultatOptions = useMemo(
  () =>
    Array.from(
      new Set(
        filteredRows
          .map((r) => r.résultat)
          .filter(Boolean),
      ),
    ).sort((a, b) => a.localeCompare(b, "fr")),
  [filteredRows],
);

  const exportDataset = exportUsesFilters ? filteredRows : rows;

  const [columnVisibility, setColumnVisibility] = useState<CrcColumnVisibilityState>(defaultCrcColumnVisibility);

  const pivotResultTableRef = useRef<HTMLDivElement>(null);
  const pivotResultChartRef = useRef<HTMLDivElement>(null);
  const pivotMetierTableRef = useRef<HTMLDivElement>(null);
  const pivotMetierChartRef = useRef<HTMLDivElement>(null);
  const pivotNatureTableRef = useRef<HTMLDivElement>(null);
  const pivotNatureChartRef = useRef<HTMLDivElement>(null);
  const teleTableRef = useRef<HTMLDivElement>(null);
  const teleChartRef = useRef<HTMLDivElement>(null);

  const exportColumnVisibility = useMemo(
    () => ({
      pivotResultRegions: columnVisibility.pivotRegions.pivotResult,
      pivotMetierRegions: columnVisibility.pivotRegions.pivotMetier,
      pivotNatureRegions: columnVisibility.pivotRegions.pivotNature,
      teleOpMetrics: columnVisibility.teleOpMetrics,
    }),
    [columnVisibility],
  );

  const togglePivotRegion = (id: RegionPivotId, short: string) => {
    setColumnVisibility((v) => {
      const prevMap = { ...v.pivotRegions[id] };
      const visible = prevMap[short] !== false;
      prevMap[short] = !visible;
      return {
        ...v,
        pivotRegions: { ...v.pivotRegions, [id]: prevMap },
      };
    });
  };

  const toggleTeleOpMetric = (key: TeleOpMetricKey) => {
    setColumnVisibility((v) => {
      const m = { ...v.teleOpMetrics };
      m[key] = !(m[key] !== false);
      return { ...v, teleOpMetrics: m };
    });
  };

  const toggleRawColumn = (key: RawColumnKey) => {
    persistReportConfig({
      ...reportConfig,
      rawColumns: { ...reportConfig.rawColumns, [key]: !reportConfig.rawColumns[key] },
    });
  };

  const collectWidgetChartImages = async () => {
    const snap = async (chart: HTMLDivElement | null, table: HTMLDivElement | null) =>
      captureRefToDataUrl(chart ?? table);
    const [pivotResult, pivotMetier, pivotNature, teleOp] = await Promise.all([
      snap(pivotResultChartRef.current, pivotResultTableRef.current),
      snap(pivotMetierChartRef.current, pivotMetierTableRef.current),
      snap(pivotNatureChartRef.current, pivotNatureTableRef.current),
      snap(teleChartRef.current, teleTableRef.current),
    ]);
    const out: Partial<Record<"pivotResult" | "pivotMetier" | "pivotNature" | "teleOp", string>> = {};
    if (pivotResult) out.pivotResult = pivotResult;
    if (pivotMetier) out.pivotMetier = pivotMetier;
    if (pivotNature) out.pivotNature = pivotNature;
    if (teleOp) out.teleOp = teleOp;
    return out;
  };

  const exportFileBase = useMemo(
    () => `CRC_${(sourceLabel || "export").replace(/\W+/g, "_")}`,
    [sourceLabel],
  );

  const [detailKpi, setDetailKpi] = useState<null | "abandons" | "decroches" | "informes" | "tickets">(null);
  const [detailRegions, setDetailRegions] = useState<Record<string, boolean>>(
    Object.fromEntries(REGION_ORDER.map((r) => [r, true])),
  );
  const [fauxPage, setFauxPage] = useState(1);
  const [fauxResultatFilter, setFauxResultatFilter] = useState("all");

  const fauxResultatOptions = useMemo(
  () =>
    Array.from(
      new Set(
        filteredRows
          .map((r) => r.résultat)
          .filter(Boolean),
      ),
    ).sort((a, b) => a.localeCompare(b, "fr")),
  [filteredRows],
);

const fauxTraitementsRows = useMemo(() => {
  let rowsFiltered = filteredRows.filter(
    (r) => isEmptyField(r.regions) || isEmptyField(r.metier),
  );

  if (fauxResultatFilter !== "all") {
    rowsFiltered = rowsFiltered.filter(
      (r) => r.résultat === fauxResultatFilter,
    );
  }

  return rowsFiltered;
}, [filteredRows, fauxResultatFilter]);

  const fauxPerPage = 25;
  const fauxPaged = useMemo(
    () => fauxTraitementsRows.slice((fauxPage - 1) * fauxPerPage, fauxPage * fauxPerPage),
    [fauxTraitementsRows, fauxPage],
  );

  const detailRows = useMemo(() => {
    if (!detailKpi) return [] as CrcRow[];
    const byKpi = filteredRows.filter((r) => {
      const st = classifyStatus(r.résultat);
      if (detailKpi === "abandons") return st === "abandon";
      if (detailKpi === "decroches") return st === "appel_abandonne";
      if (detailKpi === "informes") return st === "client_informe";
      return st === "ticket_transmis";
    });
    return byKpi.filter((r) => detailRegions[r.régionCanon] !== false);
  }, [detailKpi, filteredRows, detailRegions]);

const chartTooltip = (
  <Tooltip
    contentStyle={{
      backgroundColor: palette.tooltipBg,
      borderRadius: 12,
      border: `1px solid ${palette.grid}`,
    }}
    labelStyle={{ color: palette.fg }}
    formatter={(value: number, name: string) => {
      const labels: Record<string, string> = {
        volume: "Volume",
        informés: "Clients informés",
        tickets: "Tickets transmis",
        abandons: "Appels abandonnés",
        appelsDécrochésInterrompus:
          "Appels décrochés interrompus",
      };

      return [
        `${Number(value)?.toLocaleString("fr-FR") ?? 0} Appels`,
        labels[name] || name,
      ];
    }}
  />
);

  const résultatSeriesKeys = useMemo(() => {
    const keys = new Set<string>();
    const source = resultTimelineGranularity === "day" ? résultatSérieJour : résultatSérieHeure;
    source.forEach((row) => {
      Object.keys(row).forEach((key) => {
        if (key !== "jour" && key !== "hour" && key !== "total") keys.add(key);
      });
    });
    return [...keys].sort(compareResultBuckets);
  }, [resultTimelineGranularity, résultatSérieJour, résultatSérieHeure]);

  const résultatPieData = useMemo(() => {
    const buckets = filteredRows.map((r) => r.résultat);
    const uniq = [...new Set(buckets)].sort(compareResultBuckets);
    return uniq
      .map((name) => ({
        name,
        value: buckets.filter((x) => x === name).length,
        fill: getResultColor(name),
      }))
      .filter((d) => d.value > 0);
  }, [filteredRows]);

  const waitedResultPieData = useMemo(() => {
    const waited = filteredRows.filter((r) => rowHasQueueWait(r));
    const buckets = waited.map((r) => r.résultat);
    const uniq = [...new Set(buckets)].sort(compareResultBuckets);
    return uniq
      .map((name) => ({
        name,
        value: buckets.filter((x) => x === name).length,
        fill: getResultColor(name),
      }))
      .filter((d) => d.value > 0);
  }, [filteredRows]);

  const waitedTimeBuckets = useMemo(
    () => {
      const buckets = [
        { label: "2–30 s", min: 2, max: 30, count: 0 },
        { label: "31–60 s (0,5–1 min)", min: 31, max: 60, count: 0 },
        { label: "61–120 s (1–2 min)", min: 61, max: 120, count: 0 },
        { label: "121+ s (2+ min)", min: 121, max: Infinity, count: 0 },
      ];
      for (const row of filteredRows) {
        const secs = parseQueueSeconds(row.tempsAttenteQueue);
        if (secs == null || secs < 2) continue;
        const bucket = buckets.find((b) => secs >= b.min && secs <= b.max);
        if (bucket) bucket.count += 1;
      }
      return buckets;
    },
    [filteredRows],
  );

  const phoneLinesSourcePieData = useMemo<{ name: string; value: number }[]>(() => {
    const sousRows = filteredRows.filter((r) => r.régionCanon === "Souss-Massa");
    const sourceCounts = new Map<string, number>();
    
    sousRows.forEach((r) => {
      const normalized = normalizePhoneLinesSource(r.phoneLinesSource ?? "");
      sourceCounts.set(normalized, (sourceCounts.get(normalized) ?? 0) + 1);
    });

    return Array.from(sourceCounts.entries())
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value)
      .filter((d) => d.value > 0);
  }, [filteredRows]);

const téléBar = téléopRanking.slice(0, 12).map((o) => ({
  nom: o.name.length > 18 ? `${o.name.slice(0, 17)}…` : o.name,

  volume: o.volume,

  informés: o.informés,

  tickets: o.tickets,

  abandons: o.abandons,

  appelsDécrochésInterrompus:
    o.appelsDécrochésInterrompus ?? 0,
}));

  const exportTitlePdf =
    reportConfig.reportTitle.trim() ||
    "Département Support Service Informatique DPIA";

  const kpiTiles = useMemo(() => {
    type Item = { key: CrcKpiKey; title: string; subtitle: string; body: ReactNode };
    const tiles: Item[] = [];

    const addTile = (tile: Item) => {
      tiles.push(tile);
    };

    const addPairedTile = (
      countKey: CrcKpiKey,
      pctKey: CrcKpiKey,
      title: string,
      subtitle: string,
      countValue: ReactNode,
      pctValue: string,
      pctLabel: string,
    ) => {
      const countEnabled = reportConfig.kpis[countKey];
      const pctEnabled = reportConfig.kpis[pctKey];
      if (!countEnabled && !pctEnabled) return;

      if (countEnabled && pctEnabled) {
        addTile({
          key: countKey,
          title,
          subtitle,
          body: (
            <div className="space-y-2">
              <div className="text-4xl font-bold tabular-nums">{countValue}</div>
              <div className="text-sm text-slate-500 dark:text-slate-400">{pctValue}</div>
            </div>
          ),
        });
      } else if (countEnabled) {
        addTile({
          key: countKey,
          title,
          subtitle,
          body: countValue,
        });
      } else {
        addTile({
          key: pctKey,
          title: pctLabel,
          subtitle,
          body: pctValue,
        });
      }
    };

    addTile({
      key: "totalVolume",
      title: KPI_LABEL_FR.totalVolume,
      subtitle: "Lignes présentes après filtres dashboard.",
      body: kpis.totalAppels,
    });
    addTile({
      key: "abandons",
      title: KPI_LABEL_FR.abandons,
      subtitle: "Nombre total des appels abandonnés.",
      body: (
        <div className="space-y-2">
          <div className="text-4xl font-bold tabular-nums">{kpis.appelsAbandonnés}</div>
          <div className="text-sm text-slate-500 dark:text-slate-400">
            {filteredRows.length
              ? `${((kpis.appelsAbandonnés / filteredRows.length) * 100).toFixed(1)} %`
              : "—"}
          </div>
        </div>
      ),
    });
    addTile({
      key: "decrochesInterrompus",
      title: KPI_LABEL_FR.decrochesInterrompus,
      subtitle: "Nombre d'appels décrochés puis interrompus.",
      body: (
        <div className="space-y-2">
          <div className="text-4xl font-bold tabular-nums">{kpis.appelsDécrochésInterrompus}</div>
          <div className="text-sm text-slate-500 dark:text-slate-400">
            {filteredRows.length
              ? `${((kpis.appelsDécrochésInterrompus / filteredRows.length) * 100).toFixed(1)} %`
              : "—"}
          </div>
        </div>
      ),
    });
    addPairedTile(
      "informes",
      "pctInformes",
      KPI_LABEL_FR.informes,
      "Nombre de clients informés.",
      kpis.clientsInformés,
      filteredRows.length
        ? `${((kpis.clientsInformés / filteredRows.length) * 100).toFixed(1)} %`
        : "—",
      KPI_LABEL_FR.pctInformes,
    );
    addPairedTile(
      "tickets",
      "pctTickets",
      KPI_LABEL_FR.tickets,
      "Nombre de tickets transmis.",
      kpis.ticketsTransmis,
      filteredRows.length
        ? `${((kpis.ticketsTransmis / filteredRows.length) * 100).toFixed(1)} %`
        : "—",
      KPI_LABEL_FR.pctTickets,
    );
    addTile({
      key: "teleopsDistinct",
      title: KPI_LABEL_FR.teleopsDistinct,
      subtitle: "Total des Téléopérateurs actifs.",
      body: new Set(filteredRows.map((r) => r.téléopérateur)).size,
    });
    addTile({
      key: "avgWaitingTime",
      title: KPI_LABEL_FR.avgWaitingTime,
      subtitle: "Moyenne calculée sur les temps d'attente renseignés.",
      body: kpis.avgWaitingTime,
    });
    addPairedTile(
      "clientsWaited",
      "pctClientsWaited",
      KPI_LABEL_FR.clientsWaited,
      "Nombre de clients avec un temps d'attente renseigné.",
      kpis.totalClientsWaited,
      `${kpis.pctClientsWaited.toFixed(1)} %`,
      KPI_LABEL_FR.pctClientsWaited,
    );
    addTile({
      key: "coverage",
      title: KPI_LABEL_FR.coverage,
      subtitle: "Part des données conservées après application des filtres",
      body: `${filteredRows.length} / ${rows.length}`,
    });

    return tiles;
  }, [filteredRows, kpis, reportConfig.kpis, rows.length]);

  return (
    <div className="max-w-[1640px] mx-auto px-4 pb-20 pt-10 space-y-8">
      {busy ? <LoadingOverlay label="Analyse du fichier en cours…" /> : null}
      <header className="flex flex-wrap items-center gap-4 justify-between">
        <div>
          <p className="text-[11px] uppercase tracking-[0.22em] text-sky-600 dark:text-sky-300 font-bold">
            Axilus CRC Operational
          </p>
          <h1 className="text-3xl sm:text-4xl font-bold text-slate-900 dark:text-white tracking-tight mt-3">
            Tableau de bord CRC
          </h1>
          <p className="text-sm text-slate-600 dark:text-slate-400 max-w-2xl mt-4 leading-relaxed">
            Données issues des exports bureau Axilus : traitements, contacts répétés et réclamations
            multiplex conservés intégralement (pas de suppression de lignes ou d&apos;
            identifiants fictifs obsolètes).
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <Link
            href="/satisfaction"
            className="rounded-2xl border border-slate-300 px-4 py-2 text-sm font-semibold text-slate-700 hover:bg-white/70 dark:border-slate-700 dark:text-slate-200 dark:hover:bg-slate-800"
          >
            Enquête de satisfaction
          </Link>
          <ThemeToggle />
        </div>
      </header>

      <GlassCard title="Imports & diffusion" subtitle="CSV / Excel Axilus (.csv, .xls, .xlsx)">
        <div
          className="flex flex-col gap-3 lg:flex-row lg:items-center flex-wrap"
          onDragOver={(e) => {
            e.preventDefault();
          }}
          onDrop={(e) => {
            e.preventDefault();
            void onFile(e.dataTransfer.files);
          }}
        >
          <label className="inline-flex px-6 py-3 rounded-3xl cursor-pointer bg-gradient-to-r from-sky-500 via-indigo-500 to-violet-500 text-white text-sm font-semibold shadow-lg shadow-indigo-500/30 hover:brightness-105 active:translate-y-[1px] transition">
            <input
              type="file"
              accept=".csv,.xls,.xlsx"
              className="hidden"
              onChange={(e) => {
                void onFile(e.currentTarget.files);
                e.currentTarget.value = "";
              }}
            />
            Importer l&apos;export Axilus
          </label>
          {sourceLabel ? (
            <span className="text-xs px-4 py-1.5 rounded-full border border-emerald-200 dark:border-emerald-800 bg-emerald-50/70 dark:bg-emerald-950/40 font-mono text-emerald-800 dark:text-emerald-300">
              {sourceLabel}
            </span>
          ) : null}
          <div className="ml-auto lg:ml-0 flex flex-wrap gap-2">
            <button
              type="button"
              onClick={() => setConfigOpen(true)}
              className="rounded-2xl px-4 py-2 text-xs font-bold bg-slate-700 hover:bg-slate-600 text-white"
            >
              Configuration du rapport
            </button>
          </div>
        </div>
        {importError ? (
          <p
            role="alert"
            className="mt-3 rounded-xl border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 dark:border-red-900 dark:bg-red-950/40 dark:text-red-300"
          >
            {importError}
          </p>
        ) : null}
      </GlassCard>

      {configOpen ? (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-sm p-4 overflow-auto">
          <div className="mx-auto max-w-[1640px]">
            <div className="mb-4 flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
              <label className="flex items-center gap-2 rounded-full border border-slate-200 bg-white/90 px-4 py-2 text-xs font-semibold text-slate-700 dark:border-slate-700 dark:bg-slate-950/90 dark:text-slate-200">
                <input
                  type="checkbox"
                  checked={CRC_CHART_KEYS.every((k) => reportConfig.charts[k])}
                  onChange={(e) =>
                    persistReportConfig({
                      ...reportConfig,
                      charts: Object.fromEntries(
                        CRC_CHART_KEYS.map((k) => [k, e.target.checked]),
                      ) as Record<CrcChartKey, boolean>,
                    })
                  }
                />
                Tous les graphiques
              </label>
              <button
                type="button"
                onClick={() => setConfigOpen(false)}
                className="rounded-full px-4 py-2 text-xs font-semibold border border-slate-300 bg-white text-slate-900 dark:border-slate-600 dark:bg-slate-950 dark:text-slate-50 shadow-sm hover:opacity-90"
              >
                Fermer la configuration
              </button>
            </div>
            <GlassCard
              title="Configuration du rapport"
              subtitle="Personnaliser titres/logo, colonnes grille, briques dashboard et sections exportées (PDF/PPTX/XLSX) — aucune ligne de code requise."
            >
              <div className="grid gap-6 xl:grid-cols-12">
                <div className="space-y-4 xl:col-span-5">
                  <div>
                    <p className="text-xs uppercase font-semibold text-slate-600 dark:text-slate-400 mb-1">
                      Titre (exports structurés)
                    </p>
                    <input
                      className="w-full rounded-2xl border border-slate-200 dark:border-slate-700 bg-white/80 dark:bg-slate-950/60 px-4 py-2 text-sm text-slate-900 dark:text-slate-50"
                      value={reportConfig.reportTitle}
                      placeholder="Laissé vide ⇒ libellés CRC automatiques."
                      onChange={(e) => persistReportConfig({ ...reportConfig, reportTitle: e.target.value })}
                    />
                  </div>
                  <div>
                    <p className="text-xs uppercase font-semibold text-slate-600 dark:text-slate-400 mb-1">
                      Sous-titre / mention légale
                    </p>
                    <input
                      className="w-full rounded-2xl border border-slate-200 dark:border-slate-700 bg-white/80 dark:bg-slate-950/60 px-4 py-2 text-sm text-slate-900 dark:text-slate-50"
                      value={reportConfig.reportSubtitle}
                      placeholder='Exemple : "Agence XYZ — novembre 2025"'
                      onChange={(e) => persistReportConfig({ ...reportConfig, reportSubtitle: e.target.value })}
                    />
                  </div>
                  <div>
                    <p className="text-xs uppercase font-semibold text-slate-600 dark:text-slate-400 mb-2">
                      Logo export (prioritaire sur `/srm-logo.png`)
                    </p>
                    <div className="flex flex-wrap items-center gap-2">
                      <label className="rounded-2xl border border-dashed border-slate-300 dark:border-slate-600 px-4 py-2 text-xs font-semibold cursor-pointer hover:bg-slate-50 dark:hover:bg-slate-800/70">
                        Importer un logo PNG/JPEG
                        <input
                          type="file"
                          accept="image/png,image/jpeg,image/webp"
                          className="hidden"
                          onChange={(ev) => {
                            const file = ev.target.files?.[0];
                            if (!file) return;
                            const rd = new FileReader();
                            rd.onload = () =>
                              persistReportConfig({
                                ...reportConfig,
                                logoDataUrl: String(rd.result || ""),
                              });
                            rd.readAsDataURL(file);
                          }}
                        />
                      </label>
                      <button
                        type="button"
                        className="rounded-2xl border border-slate-300 px-4 py-2 text-xs dark:border-slate-600 disabled:opacity-40"
                        disabled={!reportConfig.logoDataUrl}
                        onClick={() => persistReportConfig({ ...reportConfig, logoDataUrl: null })}
                      >
                        Réinitialiser logo upload
                      </button>
                    </div>
                  </div>
                </div>
                <div className="space-y-5 xl:col-span-7">
                  <div className="rounded-3xl border border-slate-200 bg-slate-50 p-4 dark:border-slate-700 dark:bg-slate-950">
                    <p className="text-xs uppercase font-semibold text-slate-600 dark:text-slate-400 mb-3">
                      Exports
                    </p>
                    <div className="flex flex-wrap items-center gap-3 mb-3">
                      <label className="inline-flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
                        <input
                          type="checkbox"
                          checked={exportUsesFilters}
                          onChange={(e) => setExportUsesFilters(e.target.checked)}
                        />
                        Exports reflètent les filtres actifs
                      </label>
                    </div>
                    <div className="flex flex-wrap gap-2">
                      <button
                        type="button"
                        disabled={!rows.length}
                        onClick={() =>
                          exportCrcExcel(
                            exportDataset,
                            sourceLabel || "crc_export",
                            reportConfig.exportExcelSheets,
                            exportColumnVisibility,
                          )
                        }
                        className="rounded-2xl px-4 py-2 text-xs font-bold bg-emerald-600 hover:bg-emerald-500 disabled:opacity-35 text-white"
                      >
                        Excel
                      </button>
                      <button
                        type="button"
                        disabled={!rows.length}
                        onClick={() => {
                          void (async () => {
                            const widgetChartImages = await collectWidgetChartImages();
                            await exportCrcPdf(exportDataset, exportTitlePdf, exportFileBase, {
                              subtitle: reportConfig.reportSubtitle.trim() || undefined,
                              logoOverride: reportConfig.logoDataUrl,
                              pdf: reportConfig.exportPdf,
                              columnVisibility: exportColumnVisibility,
                              widgetChartImages,
                            });
                          })();
                        }}
                        className="rounded-2xl px-4 py-2 text-xs font-bold bg-sky-600 hover:bg-sky-500 disabled:opacity-35 text-white"
                      >
                        PDF
                      </button>
                      <button
                        type="button"
                        disabled={!rows.length}
                        onClick={() => {
                          void exportCrcPowerPoint(
                            exportDataset,
                            reportConfig.reportTitle.trim() || `CRC — Pilotage (${sourceLabel || "Axilus"})`,
                            `CRC_ppt_${(sourceLabel || "Axilus").replace(/\W+/g, "_")}`,
                            {
                              subtitle: reportConfig.reportSubtitle.trim() || undefined,
                              logoOverride: reportConfig.logoDataUrl,
                              columnVisibility: exportColumnVisibility,
                              dashboard: {
                                charts: reportConfig.charts,
                                tables: reportConfig.tables,
                                kpis: reportConfig.kpis,
                                rawColumns: reportConfig.rawColumns,
                                exportPptx: reportConfig.exportPptx,
                              },
                            },
                          );
                        }}
                        className="rounded-2xl px-4 py-2 text-xs font-bold bg-purple-600 hover:bg-purple-500 disabled:opacity-35 text-white"
                      >
                        PowerPoint
                      </button>
                    </div>
                  </div>
                  <div>
                    <p className="text-xs uppercase font-semibold text-slate-600 dark:text-slate-400 mb-2">
                      Colonnes visibles grille brute
                    </p>
                    <div className="flex flex-wrap gap-2">
                      {RAW_COLUMN_KEYS.map((col) => (
                        <label
                          key={col}
                          className="flex items-center gap-1 px-3 py-1 rounded-full border border-slate-200 dark:border-slate-700 text-[11px]"
                        >
                          <input
                            type="checkbox"
                            checked={reportConfig.rawColumns[col]}
                            onChange={(e) =>
                              persistReportConfig({
                                ...reportConfig,
                                rawColumns: { ...reportConfig.rawColumns, [col]: e.target.checked },
                              })
                            }
                          />
                          {RAW_PREVIEW_COLUMNS.find((c) => c.key === col)?.label ?? col}
                        </label>
                      ))}
                    </div>
                  </div>
                </div>
                <div className="xl:col-span-12 grid lg:grid-cols-3 gap-4 pt-4 border-t border-slate-200/70 dark:border-slate-700/70">
                  <div>
                    <p className="text-xs uppercase font-semibold mb-2 text-orange-700 dark:text-orange-200">
                      Sections PDF export
                    </p>
                    <div className="space-y-2 max-h-48 overflow-y-auto pr-1">
                      {PDF_BLOCK_LABELS.map(({ id, label }) => (
                        <label key={id} className="flex gap-2 text-xs items-start leading-snug">
                          <input
                            type="checkbox"
                            checked={reportConfig.exportPdf[id]}
                            onChange={(e) =>
                              persistReportConfig({
                                ...reportConfig,
                                exportPdf: { ...reportConfig.exportPdf, [id]: e.target.checked },
                              })
                            }
                          />
                          <span>{label}</span>
                        </label>
                      ))}
                    </div>
                  </div>
                  <div>
                    <p className="text-xs uppercase font-semibold mb-2 text-emerald-700 dark:text-emerald-200">
                      Feuilles Excel export
                    </p>
                    <div className="space-y-2 max-h-48 overflow-y-auto pr-1">
                      {EXCEL_SHEET_LABELS.map(({ id, label }) => (
                        <label key={id} className="flex gap-2 text-xs items-start leading-snug">
                          <input
                            type="checkbox"
                            checked={reportConfig.exportExcelSheets[id]}
                            onChange={(e) =>
                              persistReportConfig({
                                ...reportConfig,
                                exportExcelSheets: { ...reportConfig.exportExcelSheets, [id]: e.target.checked },
                              })
                            }
                          />
                          <span>{label}</span>
                        </label>
                      ))}
                    </div>
                  </div>
                  <div className="space-y-2">
                    <p className="text-xs uppercase font-semibold mb-2 text-purple-700 dark:text-purple-200">
                      Diapositives PowerPoint
                    </p>
                    <div className="space-y-2 max-h-48 overflow-y-auto pr-1">
                      {PPTX_BLOCK_LABELS.map(({ id, label }) => (
                        <label key={id} className="flex gap-2 text-xs items-start leading-snug">
                          <input
                            type="checkbox"
                            checked={reportConfig.exportPptx[id]}
                            onChange={(e) =>
                              persistReportConfig({
                                ...reportConfig,
                                exportPptx: { ...reportConfig.exportPptx, [id]: e.target.checked },
                              })
                            }
                          />
                          <span>{label}</span>
                        </label>
                      ))}
                    </div>
                    <button
                      type="button"
                      onClick={() => setReportConfig(resetCrcReportConfig())}
                      className="mt-4 w-full rounded-2xl border border-slate-300 dark:border-slate-600 px-4 py-2 text-xs font-semibold"
                    >
                      Réinitialiser la configuration dashboard
                    </button>
                    <p className="text-[11px] text-slate-500 mt-2">
                      La configuration est stockée sur ce navigateur (`localStorage`). Les exports reflètent
                      immédiatement ces cases cochées.
                    </p>
                  </div>
                </div>
              </div>
            </GlassCard>
          </div>
        </div>
      ) : null}

      {displaySettingsOpen ? (
        <div className="fixed inset-0 z-50 bg-slate-950/60 backdrop-blur-sm p-4 overflow-auto">
          <div className="mx-auto max-w-2xl">
            <div className="mb-4 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
              <h2 className="text-lg font-semibold text-slate-50">Afficher sur le tableau de bord</h2>
              <button
                type="button"
                onClick={() => setDisplaySettingsOpen(false)}
                className="rounded-full px-4 py-2 text-xs font-semibold border border-slate-300 bg-white text-slate-900 dark:border-slate-600 dark:bg-slate-950 dark:text-slate-50 shadow-sm hover:opacity-90"
              >
                Fermer
              </button>
            </div>
            <GlassCard>
              <div className="grid gap-2 max-h-[600px] overflow-y-auto pr-1">
                <label className="flex items-center gap-2 text-xs rounded-xl border border-slate-100 dark:border-slate-700/70 px-3 py-2 bg-slate-50/50 dark:bg-slate-800/30">
                  <input
                    type="checkbox"
                    checked={CRC_CHART_KEYS.every((k) => reportConfig.charts[k])}
                    onChange={(e) =>
                      persistReportConfig({
                        ...reportConfig,
                        charts: Object.fromEntries(
                          CRC_CHART_KEYS.map((k) => [k, e.target.checked]),
                        ) as Record<CrcChartKey, boolean>,
                      })
                    }
                  />
                  <span className="font-semibold">Tous les graphiques</span>
                </label>
                {CRC_CHART_KEYS.map((k) => (
                  <label
                    key={k}
                    className="flex items-start gap-2 text-xs rounded-xl border border-slate-100 dark:border-slate-700/70 px-2 py-2"
                  >
                    <input
                      type="checkbox"
                      checked={reportConfig.charts[k]}
                      onChange={(e) =>
                        persistReportConfig({
                          ...reportConfig,
                          charts: { ...reportConfig.charts, [k]: e.target.checked },
                        })
                      }
                    />
                    <span>{CHART_LABEL_FR[k]}</span>
                  </label>
                ))}
                <div className="mt-3 pt-2 border-t border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-slate-500 uppercase">
                  Tableaux dashboard
                </div>
                {CRC_TABLE_KEYS.map((k) => (
                  <label
                    key={k}
                    className="flex items-start gap-2 text-xs rounded-xl border border-slate-100 dark:border-slate-700/70 px-2 py-2"
                  >
                    <input
                      type="checkbox"
                      checked={reportConfig.tables[k]}
                      onChange={(e) =>
                        persistReportConfig({
                          ...reportConfig,
                          tables: { ...reportConfig.tables, [k]: e.target.checked },
                        })
                      }
                    />
                    <span>{TABLE_LABEL_FR[k]}</span>
                  </label>
                ))}
                <div className="mt-3 pt-2 border-t border-slate-200 dark:border-slate-700 text-[11px] font-semibold text-slate-500 uppercase">
                  Cartes KPI
                </div>
                {CRC_KPI_KEYS.map((k) => (
                  <label
                    key={k}
                    className="flex items-start gap-2 text-xs rounded-xl border border-slate-100 dark:border-slate-700/70 px-2 py-2"
                  >
                    <input
                      type="checkbox"
                      checked={reportConfig.kpis[k]}
                      onChange={(e) =>
                        persistReportConfig({
                          ...reportConfig,
                          kpis: { ...reportConfig.kpis, [k]: e.target.checked },
                        })
                      }
                    />
                    <span>{KPI_LABEL_FR[k]}</span>
                  </label>
                ))}
              </div>
            </GlassCard>
          </div>
        </div>
      ) : null}

      <section className="glass-panel px-6 py-5 rounded-3xl border border-amber-400/35 bg-gradient-to-r from-orange-500/15 via-transparent to-transparent dark:from-orange-950/55">
        <h2 className="text-base font-semibold text-amber-950 dark:text-orange-50 mb-2">
          Interprétation opérationnelle des rubriques Résultat
        </h2>
        <ul className="grid sm:grid-cols-2 gap-3 text-sm text-slate-900 dark:text-slate-50">
          <li>
            <span className="font-semibold text-orange-700 dark:text-orange-200">Appels abandonnés</span>
            {' — '}appel entré mais aucune prise téléconseiller.
          </li>
          <li>
            <span className="font-semibold text-orange-700 dark:text-orange-200">Appels décrochés interrompus</span>
            {' — '}liaison coupée alors que la file était active.
          </li>
          <li>
            <span className="font-semibold text-emerald-700 dark:text-emerald-200">Clients informés</span>
            {' — '}résolution informationnelle constatée.
          </li>
          <li>
            <span className="font-semibold text-purple-700 dark:text-purple-200">Tickets transmis</span>
            {' — '}transfert officiel dans le workflow back-office ou partenaires.
          </li>
        </ul>
      </section>

      {rows.length === 0 && (
        <GlassCard title="Aucun fichier sélectionné" subtitle="Chargez vos colonnes Axilus pour activer tous les graphes enterprise.">
          <p className="text-sm text-slate-600 dark:text-slate-400 leading-relaxed">
            Colonnes attendues parmi autres :{' '}
            <code className="text-[11px] bg-slate-100 dark:bg-slate-800 px-2 py-0.5 rounded">
              Campagne/Nom • Date • Page3/Nature • Téléopérateur • Résultat • Page3/Regions •
              Page3/Metier
            </code>
            . Labels normalisés (sans préfixes Header/ ou Page3/) pour l&apos;ensemble du dashboard.
          </p>
        </GlassCard>
      )}

      {rows.length > 0 && (
        <>
          <GlassCard
            title="Filtres Dashboard"
            subtitle="Segmentation analytique uniquement ; la grille source conserve toutes ses lignes."
            action={
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() => {
                    setFilters(defaultDashboardFilters());
                  }}
                  className="rounded-xl px-3 py-1.5 text-xs font-semibold bg-slate-100 hover:bg-slate-200 dark:bg-slate-800 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-300 transition-colors"
                >
                  Réinitialiser
                </button>
                <button
                  type="button"
                  onClick={() => setDisplaySettingsOpen(true)}
                  className="rounded-xl px-3 py-1.5 text-xs font-semibold bg-indigo-600 hover:bg-indigo-500 dark:bg-indigo-700 dark:hover:bg-indigo-600 text-white transition-colors"
                >
                  Affichage
                </button>
              </div>
            }
          >
            <div className="space-y-6">
              {/* Regions filter */}
              <div>
                <div className="flex items-center gap-2 mb-3">
                  <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50">Region</h3>
                  <span className="text-xs px-2 py-0.5 rounded-full bg-indigo-100 dark:bg-indigo-900/40 text-indigo-700 dark:text-indigo-300 font-medium">
                    {filters.régions.length}
                  </span>
                </div>
                <div className="flex flex-wrap gap-3">
                  {REGION_ORDER.map((rg) => {
                    const isSelected = filters.régions.includes(rg);
                    return (
                      <button
                        key={rg}
                        type="button"
                        aria-pressed={isSelected}
                        onClick={() => {
                          setFilters((prev) => {
                            if (isSelected)
                              return {
                                ...prev,
                                régions: prev.régions.filter((x) => x !== rg),
                              };
                            return { ...prev, régions: [...new Set([...prev.régions, rg])] };
                          });
                        }}
                        style={{
                          borderColor: REGION_COLORS[rg],
                          backgroundColor: isSelected ? REGION_COLORS[rg] : "transparent",
                          color: isSelected ? "#ffffff" : REGION_COLORS[rg],
                        }}
                        className={`inline-flex min-h-10 items-center gap-2 rounded-xl border-2 px-4 py-2 text-sm font-semibold shadow-sm transition-all hover:-translate-y-0.5 hover:shadow-md focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-slate-900 focus-visible:ring-offset-2 dark:focus-visible:ring-slate-100 dark:focus-visible:ring-offset-slate-950 ${
                          isSelected
                            ? "shadow-md"
                            : "bg-white dark:bg-slate-900/80"
                        }`}
                      >
                        <span
                          aria-hidden="true"
                          className={`flex h-4 w-4 items-center justify-center rounded-full border text-[10px] leading-none ${
                            isSelected ? "border-white bg-white/20" : "border-current"
                          }`}
                        >
                          {isSelected ? "✓" : ""}
                        </span>
                        {REGION_SHORT[rg]}
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Date range filter */}
              <div>
                <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50 mb-3">Période d&apos;analyse</h3>
                <div className="flex flex-wrap gap-2">
                  <div className="flex flex-col gap-1">
                    <label className="text-xs font-medium text-slate-600 dark:text-slate-400">Début</label>
                    <input
                      type="date"
                      className="rounded-lg border border-slate-300 dark:border-slate-600 px-3 py-2 text-sm bg-white dark:bg-slate-900/60 text-slate-900 dark:text-slate-50"
                      value={filters.dateFrom ?? ""}
                      min={dateBounds.min ?? undefined}
                      max={dateBounds.max ?? undefined}
                      onChange={(e) => {
                        let v = e.target.value || null;
                        if (v && dateBounds.min && v < dateBounds.min) v = dateBounds.min;
                        if (v && dateBounds.max && v > dateBounds.max) v = dateBounds.max;
                        setFilters((f) => ({
                          ...f,
                          dateFrom: v,
                        }));
                      }}
                    />
                  </div>
                  <div className="flex flex-col gap-1">
                    <label className="text-xs font-medium text-slate-600 dark:text-slate-400">Fin</label>
                    <input
                      type="date"
                      className="rounded-lg border border-slate-300 dark:border-slate-600 px-3 py-2 text-sm bg-white dark:bg-slate-900/60 text-slate-900 dark:text-slate-50"
                      value={filters.dateTo ?? ""}
                      min={dateBounds.min ?? undefined}
                      max={dateBounds.max ?? undefined}
                      onChange={(e) => {
                        let v = e.target.value || null;
                        if (v && dateBounds.min && v < dateBounds.min) v = dateBounds.min;
                        if (v && dateBounds.max && v > dateBounds.max) v = dateBounds.max;
                        setFilters((f) => ({
                          ...f,
                          dateTo: v,
                        }));
                      }}
                    />
                  </div>
                </div>
              </div>

              {/* Multi-select filters grid */}
              <div className="grid md:grid-cols-3 gap-4">
                {/* Téléopérateurs */}
                <div className="flex flex-col gap-2">
                  <div className="flex items-center gap-2">
                    <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50">Téléopérateurs</h3>
                    {filters.téléopérateurs.length > 0 && (
                      <span className="text-xs px-2 py-0.5 rounded-full bg-blue-100 dark:bg-blue-900/40 text-blue-700 dark:text-blue-300 font-medium">
                        {filters.téléopérateurs.length}
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto p-1 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-900/30">
                    {téléOptions.length === 0 ? (
                      <span className="text-xs text-slate-500 dark:text-slate-400 p-2">Aucune option</span>
                    ) : (
                      téléOptions.map((t) => {
                        const isSelected = filters.téléopérateurs.includes(t);
                        return (
                          <button
                            key={t}
                            onClick={() => {
                              setFilters((f) => {
                                if (isSelected)
                                  return {
                                    ...f,
                                    téléopérateurs: f.téléopérateurs.filter((x) => x !== t),
                                  };
                                return { ...f, téléopérateurs: [...f.téléopérateurs, t] };
                              });
                            }}
                            className={`px-2 py-1 rounded text-xs font-medium whitespace-nowrap transition-all ${
                              isSelected
                                ? "bg-blue-600 text-white"
                                : "bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 border border-slate-200 dark:border-slate-600"
                            }`}
                          >
                            {t}
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>

                {/* Résultats */}
                <div className="flex flex-col gap-2">
                  <div className="flex items-center gap-2">
                    <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50">Résultats</h3>
                    {filters.résultats.length > 0 && (
                      <span className="text-xs px-2 py-0.5 rounded-full bg-green-100 dark:bg-green-900/40 text-green-700 dark:text-green-300 font-medium">
                        {filters.résultats.length}
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto p-1 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-900/30">
                    {résOptions.length === 0 ? (
                      <span className="text-xs text-slate-500 dark:text-slate-400 p-2">Aucune option</span>
                    ) : (
                      résOptions.map((r) => {
                        const isSelected = filters.résultats.includes(r);
                        return (
                          <button
                            key={r}
                            onClick={() => {
                              setFilters((f) => {
                                if (isSelected)
                                  return {
                                    ...f,
                                    résultats: f.résultats.filter((x) => x !== r),
                                  };
                                return { ...f, résultats: [...f.résultats, r] };
                              });
                            }}
                            className={`px-2 py-1 rounded text-xs font-medium whitespace-nowrap transition-all ${
                              isSelected
                                ? "bg-green-600 text-white"
                                : "bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 border border-slate-200 dark:border-slate-600"
                            }`}
                          >
                            {r}
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>

                {/* Source de Ligne Téléphonique */}
                <div className="flex flex-col gap-2">
                  <div className="flex items-center gap-2">
                    <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50">Source de Ligne</h3>
                    {filters.phoneLinesSource.length > 0 && (
                      <span className="text-xs px-2 py-0.5 rounded-full bg-purple-100 dark:bg-purple-900/40 text-purple-700 dark:text-purple-300 font-medium">
                        {filters.phoneLinesSource.length}
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto p-1 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-900/30">
                    {phoneLinesSourceOptions.length === 0 ? (
                      <span className="text-xs text-slate-500 dark:text-slate-400 p-2">Aucune option</span>
                    ) : (
                      phoneLinesSourceOptions.map((pls) => {
                        const isSelected = filters.phoneLinesSource.includes(pls);
                        return (
                          <button
                            key={pls}
                            onClick={() => {
                              setFilters((f) => {
                                if (isSelected)
                                  return {
                                    ...f,
                                    phoneLinesSource: f.phoneLinesSource.filter((x) => x !== pls),
                                  };
                                return { ...f, phoneLinesSource: [...f.phoneLinesSource, pls] };
                              });
                            }}
                            className={`px-2 py-1 rounded text-xs font-medium whitespace-nowrap transition-all ${
                              isSelected
                                ? "bg-purple-600 text-white"
                                : "bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 border border-slate-200 dark:border-slate-600"
                            }`}
                          >
                            {pls}
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>
              </div>

              {/* Métier and Province filters */}
              <div className="grid md:grid-cols-2 gap-4">
                {/* Métier */}
                <div className="flex flex-col gap-2">
                  <div className="flex items-center gap-2">
                    <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50">Métier</h3>
                    {filters.metiers.length > 0 && (
                      <span className="text-xs px-2 py-0.5 rounded-full bg-orange-100 dark:bg-orange-900/40 text-orange-700 dark:text-orange-300 font-medium">
                        {filters.metiers.length}
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto p-1 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-900/30">
                    {metierOptions.length === 0 ? (
                      <span className="text-xs text-slate-500 dark:text-slate-400 p-2">Aucune option</span>
                    ) : (
                      metierOptions.map((m) => {
                        const isSelected = filters.metiers.includes(m);
                        return (
                          <button
                            key={m}
                            onClick={() => {
                              setFilters((f) => {
                                if (isSelected)
                                  return {
                                    ...f,
                                    metiers: f.metiers.filter((x) => x !== m),
                                  };
                                return { ...f, metiers: [...f.metiers, m] };
                              });
                            }}
                            className={`px-2 py-1 rounded text-xs font-medium whitespace-nowrap transition-all ${
                              isSelected
                                ? "bg-orange-600 text-white"
                                : "bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 border border-slate-200 dark:border-slate-600"
                            }`}
                          >
                            {m}
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>

                {/* Province */}
                <div className="flex flex-col gap-2">
                  <div className="flex items-center gap-2">
                    <h3 className="text-sm font-semibold text-slate-900 dark:text-slate-50">Province</h3>
                    {filters.provinces.length > 0 && (
                      <span className="text-xs px-2 py-0.5 rounded-full bg-red-100 dark:bg-red-900/40 text-red-700 dark:text-red-300 font-medium">
                        {filters.provinces.length}
                      </span>
                    )}
                  </div>
                  <div className="flex flex-wrap gap-1.5 max-h-32 overflow-y-auto p-1 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-900/30">
                    {provincesOptions.length === 0 ? (
                      <span className="text-xs text-slate-500 dark:text-slate-400 p-2">Aucune option</span>
                    ) : (
                      provincesOptions.map((p) => {
                        const isSelected = filters.provinces.includes(p);
                        return (
                          <button
                            key={p}
                            onClick={() => {
                              setFilters((f) => {
                                if (isSelected)
                                  return {
                                    ...f,
                                    provinces: f.provinces.filter((x) => x !== p),
                                  };
                                return { ...f, provinces: [...f.provinces, p] };
                              });
                            }}
                            className={`px-2 py-1 rounded text-xs font-medium whitespace-nowrap transition-all ${
                              isSelected
                                ? "bg-red-600 text-white"
                                : "bg-white dark:bg-slate-800 text-slate-700 dark:text-slate-300 border border-slate-200 dark:border-slate-600"
                            }`}
                          >
                            {p}
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>
              </div>

              <p className="text-xs text-slate-500 dark:text-slate-400 italic">
                💡 Cliquez sur les éléments pour ajouter/retirer des filtres. Les compteurs indiquent le nombre de filtres actifs par catégorie.
              </p>
            </div>
          </GlassCard>

          {kpiTiles.length ? (
            <div>
              {(filters?.dateFrom || filters?.dateTo || headerDateLabel) ? (
                <p className="text-3xl sm:text-4xl font-semibold text-slate-900 dark:text-white tracking-tight mb-4">
                  Période : {(() => {
                    const formatDisplayDate = (d: any) => {
                      if (!d) return "";
                      try {
                        return new Date(d + "T00:00:00").toLocaleDateString("fr-FR", {
                          day: "2-digit",
                          month: "short",
                          year: "numeric",
                        });
                      } catch {
                        return String(d);
                      }
                    };
                    if (filters?.dateFrom || filters?.dateTo) {
                      const from = filters?.dateFrom ? formatDisplayDate(filters.dateFrom) : "";
                      const to = filters?.dateTo ? formatDisplayDate(filters.dateTo) : "";
                      if (from && to) return `${from} → ${to}`;
                      return from || to;
                    }
                    return headerDateLabel;
                  })()}
                </p>
              ) : null}
              <div className="grid gap-3 sm:grid-cols-2 xl:grid-cols-4">
                {kpiTiles.map((tile) => {
                  const clickable = ["abandons", "decrochesInterrompus", "informes", "tickets"].includes(tile.key);
                  const isAbandonAlert = tile.key === "abandons" && typeof tile.body === "number" && tile.body > 1;
                  return (
                    <GlassCard
                      key={tile.key}
                      title={tile.title}
                      subtitle={tile.subtitle}
                      className={
                        isAbandonAlert
                          ? "border border-red-300/80 bg-red-50/90 shadow-red-100 dark:border-red-700/60 dark:bg-red-950/25 dark:shadow-red-950/20"
                          : undefined
                      }
                      action={
                        clickable ? (
                          <button
                            type="button"
                            onClick={() =>
                              setDetailKpi(
                                tile.key === "abandons"
                                  ? "abandons"
                                  : tile.key === "decrochesInterrompus"
                                  ? "decroches"
                                  : tile.key === "informes"
                                  ? "informes"
                                  : "tickets",
                              )
                            }
                            className="rounded-full px-3 py-1 text-[11px] font-semibold border border-slate-300 dark:border-slate-600"
                          >
                            Détails
                          </button>
                        ) : null
                      }
                    >
                      <div
                        className={`text-4xl font-bold tabular-nums mt-2 ${
                          isAbandonAlert
                            ? "text-red-600 dark:text-red-300"
                            : "text-indigo-600 dark:text-indigo-300"
                        }`}
                      >
                        {tile.body}
                      </div>
                    </GlassCard>
                  );
                })}
              </div>
            </div>
          ) : null}

          <div className="grid xl:grid-cols-3 gap-4 items-stretch">
            {reportConfig.charts.geoBars ? (
              <GlassCard title="Appels par région" subtitle="Colonnes alignées rapport CRC">
                <div className="h-72">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={visibleRegions.map((rg) => ({ lib: REGION_SHORT[rg], v: kpis.appelsParRégion.get(rg) ?? 0 }))}>
                      <CartesianGrid strokeDasharray="3 3" stroke={palette.grid} vertical={false} />
                      <XAxis tick={{ fill: palette.muted, fontSize: 11 }} dataKey="lib" />
                      <YAxis tick={{ fill: palette.muted, fontSize: 11 }} />
                      {chartTooltip}
                      <Bar dataKey="v" radius={[10, 10, 4, 4]}>
                        {visibleRegions.map((rg) => (
                          <Cell key={rg} fill={REGION_COLORS[rg]} opacity={isDark ? 0.94 : 0.92} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </GlassCard>
            ) : null}
            {reportConfig.charts.statusPie ? (
              <GlassCard title="Répartition des résultats des appels" subtitle="Couleurs Résultat figées sur tout le dashboard">
                <div className="h-72">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie data={résultatPieData} dataKey="value" cx="48%" outerRadius={90} stroke="none">
                        {résultatPieData.map((d) => (
                          <Cell key={d.name} fill={d.fill} />
                        ))}
                      </Pie>
                      <Legend formatter={(v) => <span style={{ color: palette.fg }}>{v}</span>} />
                      {chartTooltip}
                    </PieChart>
                  </ResponsiveContainer>
                </div>
              </GlassCard>
            ) : null}
            {reportConfig.charts.soussPhonePie && phoneLinesSourcePieData.length > 0 ? (
              <div className="xl:col-span-3">
                <GlassCard className="w-full" title="Ligne téléphonique" subtitle="Répartition par source de ligne téléphonique">
                  <div className="h-96">
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart>
                        <Pie
                          data={phoneLinesSourcePieData}
                          dataKey="value"
                          nameKey="name"
                          cx="50%"
                          cy="50%"
                          outerRadius={120}
                          stroke="none"
                        >
                          {phoneLinesSourcePieData.map((d, idx) => (
                            <Cell key={d.name} fill={palette.series[idx % palette.series.length]} />
                          ))}
                        </Pie>
                        <Legend formatter={(v) => <span style={{ color: palette.fg }}>{v}</span>} />
                        {chartTooltip}
                      </PieChart>
                    </ResponsiveContainer>
                  </div>
                </GlassCard>
              </div>
            ) : null}
            {reportConfig.charts.soussPhonePie && phoneLinesSourcePieData.length > 0 ? (
              <div className="xl:col-span-3">
                <GlassCard className="w-full" title="Récapitulatif" subtitle="Détail de la répartition par source de ligne téléphonique">
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="border-b border-slate-200 dark:border-slate-700">
                          <th className="text-left py-2 px-3 font-semibold text-slate-700 dark:text-slate-300">Source de Ligne</th>
                          <th className="text-right py-2 px-3 font-semibold text-slate-700 dark:text-slate-300">Nombre d&apos;Appels</th>
                          <th className="text-right py-2 px-3 font-semibold text-slate-700 dark:text-slate-300">Pourcentage</th>
                        </tr>
                      </thead>
                      <tbody>
                        {phoneLinesSourcePieData.map((row) => {
                          const total = phoneLinesSourcePieData.reduce((sum, d) => sum + d.value, 0);
                          const percentage = total > 0 ? ((row.value / total) * 100).toFixed(2) : "0.00";
                          return (
                            <tr key={row.name} className="border-b border-slate-100 dark:border-slate-800 hover:bg-slate-50 dark:hover:bg-slate-900/50">
                              <td className="py-2 px-3 text-slate-900 dark:text-slate-100">{row.name}</td>
                              <td className="text-right py-2 px-3 text-slate-700 dark:text-slate-300 font-medium">{row.value.toLocaleString("fr-FR")}</td>
                              <td className="text-right py-2 px-3 text-slate-700 dark:text-slate-300 font-medium">{percentage}%</td>
                            </tr>
                          );
                        })}
                      </tbody>
                      <tfoot>
                        <tr className="border-t-2 border-slate-300 dark:border-slate-600 bg-slate-50 dark:bg-slate-900/30">
                          <td className="py-2 px-3 font-semibold text-slate-900 dark:text-slate-100">Total</td>
                          <td className="text-right py-2 px-3 font-semibold text-slate-900 dark:text-slate-100">{phoneLinesSourcePieData.reduce((sum, d) => sum + d.value, 0).toLocaleString("fr-FR")}</td>
                          <td className="text-right py-2 px-3 font-semibold text-slate-900 dark:text-slate-100">100.00%</td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                </GlassCard>
              </div>
            ) : null}
          </div>

          {reportConfig.charts.provincesPie ? (
            <CrcProvincesPieWidget rows={filteredRows} palette={palette} />
          ) : null}

          {reportConfig.charts.shiftBars ? (
            <GlassCard title="Répartition shifts horaires" subtitle="Volumes d’appels par tranche horaire">
              <div className="space-y-4">
                <div className="h-[340px]">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={shiftDistribution.data}>
                      <CartesianGrid stroke={palette.grid} strokeDasharray="4 8" vertical={false} />
                      <XAxis dataKey="label" tick={{ fill: palette.muted, fontSize: 12 }} />
                      <YAxis tick={{ fill: palette.muted }} />
                      <Tooltip
                        contentStyle={{
                          backgroundColor: palette.tooltipBg,
                          borderRadius: 12,
                          border: `1px solid ${palette.grid}`,
                        }}
                        labelStyle={{ color: palette.fg }}
                        formatter={(value: number, name: string) => [
                          `${value.toLocaleString("fr-FR")} appels`,
                          name === "count" ? "Total" : name,
                        ]}
                      />
                      {shiftDistribution.resultLabels.map((result) => (
                        <Bar
                          key={result}
                          dataKey={result}
                          stackId="shift"
                          fill={getResultColor(result)}
                          radius={[10, 10, 0, 0]}
                        />
                      ))}
                    </BarChart>
                  </ResponsiveContainer>
                </div>

                <div className="w-full rounded-3xl border border-slate-200 bg-white/90 p-5 shadow-sm dark:border-slate-700 dark:bg-slate-950/90">
                  <div className="w-full">
                    <div className="mb-4 text-base font-semibold text-slate-900 dark:text-slate-100 text-center">
                      Détail par tranche horaire
                    </div>
                    <div className="overflow-x-auto rounded-3xl border border-slate-200 bg-slate-50 dark:border-slate-700 dark:bg-slate-950/95">
                      <table className="min-w-[860px] w-full border-collapse text-left text-sm leading-6 text-slate-700 dark:text-slate-300">
                        <thead className="bg-slate-100 text-slate-900 dark:bg-slate-900 dark:text-slate-100">
                          <tr>
                            <th className="px-4 py-4 font-semibold text-left whitespace-nowrap">Shift</th>
                            {shiftDistribution.resultLabels.map((result) => (
                              <th key={result} className="px-4 py-4 font-semibold text-right whitespace-nowrap">
                                {result}
                              </th>
                            ))}
                            <th className="px-4 py-4 font-semibold text-right whitespace-nowrap">Total</th>
                            <th className="px-4 py-4 font-semibold text-right whitespace-nowrap">File d&apos;attente</th>
                            <th className="px-4 py-4 font-semibold text-right whitespace-nowrap">% en file d&apos;attente</th>
                          </tr>
                        </thead>
                        <tbody>
                          {shiftDistribution.data.map((bucket, index) => {
                            const waitBucket = shiftWaitBuckets.find((w) => w.label === bucket.label);
                            const waited = waitBucket?.count ?? 0;
                            const pctWaited = bucket.count > 0 ? `${((waited / bucket.count) * 100).toFixed(1)} %` : "0.0 %";
                            return (
                              <tr
                                key={bucket.label}
                                className={`${index % 2 === 0 ? "bg-white dark:bg-slate-950" : "bg-slate-50 dark:bg-slate-900"} border-t border-slate-200 dark:border-slate-800`}
                              >
                                <td className="px-4 py-4 font-semibold text-slate-900 dark:text-slate-100">{bucket.label}</td>
                                {shiftDistribution.resultLabels.map((result) => (
                                  <td key={result} className="px-4 py-4 text-right">
                                    {(bucket[result] as number) ?? 0}
                                  </td>
                                ))}
                                <td className="px-4 py-4 text-right font-semibold">{bucket.count}</td>
                                <td className="px-4 py-4 text-right font-semibold">{waited}</td>
                                <td className="px-4 py-4 text-right">{pctWaited}</td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              </div>
            </GlassCard>
          ) : null}

          {reportConfig.charts.waitedResultPie ? (
            <div className="w-full">
              <GlassCard title="Résultats des Appels orientés vers la file d’attente." subtitle="Distribution des résultats et tranches de temps d’attente">
                <div className="grid gap-4 xl:grid-cols-[1.45fr_minmax(280px,340px)]">
                  <div className="h-80">
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart>
                        <Pie data={waitedResultPieData} dataKey="value" cx="48%" outerRadius={100} stroke="none">
                          {waitedResultPieData.map((d) => (
                            <Cell key={d.name} fill={d.fill} />
                          ))}
                        </Pie>
                        <Legend formatter={(v) => <span style={{ color: palette.fg }}>{v}</span>} />
                        {chartTooltip}
                      </PieChart>
                    </ResponsiveContainer>
                  </div>

                  <div className="rounded-3xl border border-slate-200 bg-slate-50 p-4 dark:border-slate-700 dark:bg-slate-950">
                    <div className="text-sm font-semibold text-slate-900 dark:text-slate-100 mb-3">Tranches de temps d’attente</div>
                    <div className="space-y-2 text-sm text-slate-700 dark:text-slate-300">
                      {waitedTimeBuckets.map((bucket) => (
                        <div key={bucket.label} className="flex items-center justify-between rounded-2xl bg-white/80 px-3 py-2 border border-slate-200 dark:bg-slate-900/80 dark:border-slate-700">
                          <span>{bucket.label}</span>
                          <span className="font-semibold tabular-nums">{bucket.count}</span>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </GlassCard>
            </div>
          ) : null}

          {reportConfig.charts.queueAbandonTimeline ? (
            <GlassCard
              title="Évolution des appels en file d’attente et abandonnés"
              subtitle={
                queueAbandonGranularity === "day"
                  ? "Suivi journalier séparé des appels orientés vers la file d’attente et des appels abandonnés."
                  : "Suivi horaire séparé des appels orientés vers la file d’attente et des appels abandonnés."
              }
              action={
                <div className="inline-flex rounded-full border border-slate-300 bg-white/80 p-1 shadow-sm dark:border-slate-700 dark:bg-slate-950/80">
                  {(["day", "hour"] as const).map((value) => (
                    <button
                      key={value}
                      type="button"
                      onClick={() => setQueueAbandonGranularity(value)}
                      className={`rounded-full px-3 py-1 text-[11px] font-semibold transition ${
                        queueAbandonGranularity === value
                          ? "bg-sky-600 text-white shadow-sm"
                          : "text-slate-600 hover:text-slate-900 dark:text-slate-300 dark:hover:text-slate-100"
                      }`}
                    >
                      {value === "day" ? "Par jour" : "Par heure"}
                    </button>
                  ))}
                </div>
              }
            >
              <div className="grid grid-cols-1 gap-6">
                {[
                  {
                    title: "Appels en file d’attente",
                    dataKey: "File d’attente",
                    color: palette.series[1],
                  },
                  {
                    title: "Appels abandonnés",
                    dataKey: "Appels abandonnés",
                    color: getResultColor("Appels abandonnés"),
                  },
                ].map(({ title, dataKey, color }) => (
                  <div key={dataKey}>
                    <h4 className="mb-2 text-sm font-semibold text-slate-800 dark:text-slate-200">
                      {title}
                    </h4>
                    <div className="h-[280px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <LineChart data={queueAbandonSeries}>
                          <CartesianGrid stroke={palette.grid} strokeDasharray="4 8" vertical={false} />
                          <XAxis
                            dataKey={queueAbandonGranularity === "day" ? "jour" : "hour"}
                            tick={{ fill: palette.muted, fontSize: 10 }}
                            interval="preserveStartEnd"
                            minTickGap={6}
                            height={40}
                          />
                          <YAxis tick={{ fill: palette.muted }} />
                          {chartTooltip}
                          <Line
                            type="monotone"
                            dataKey={dataKey}
                            name={dataKey}
                            stroke={color}
                            strokeWidth={3}
                            dot={{ r: 2 }}
                            activeDot={{ r: 5 }}
                          />
                        </LineChart>
                      </ResponsiveContainer>
                    </div>
                  </div>
                ))}
              </div>
            </GlassCard>
          ) : null}

          {reportConfig.charts.peakHours ? (
            <GlassCard title="Heures de pointe d'appels" subtitle="Volume d'appels par heure de la journée">
              <div className="h-[340px]">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={hourlyCallSeries}>
                    <CartesianGrid stroke={palette.grid} strokeDasharray="4 8" vertical={false} />
                    <XAxis dataKey="hour" tick={{ fill: palette.muted, fontSize: 12 }} />
                    <YAxis tick={{ fill: palette.muted }} />
                    <Tooltip
                      contentStyle={{
                        backgroundColor: palette.tooltipBg,
                        borderRadius: 12,
                        border: `1px solid ${palette.grid}`,
                      }}
                      labelStyle={{ color: palette.fg }}
                      formatter={(value: number) => [`${value.toLocaleString("fr-FR")} appels`, "Heure"]}
                    />
                    <Bar dataKey="count" fill={palette.series[1]} radius={[10, 10, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </GlassCard>
          ) : null}

          {reportConfig.charts.callResultsArea ? (
            <GlassCard
              title="Évolution des résultats des appels"
              subtitle={resultTimelineGranularity === "day" ? "Suivi du volume des résultats au fil des jours." : "Suivi du volume des résultats par tranche horaire."}
              action={
                <div className="inline-flex rounded-full border border-slate-300 bg-white/80 p-1 shadow-sm dark:border-slate-700 dark:bg-slate-950/80">
                  {(["day", "hour"] as const).map((value) => (
                    <button
                      key={value}
                      type="button"
                      onClick={() => setResultTimelineGranularity(value)}
                      className={`rounded-full px-3 py-1 text-[11px] font-semibold transition ${
                        resultTimelineGranularity === value
                          ? "bg-sky-600 text-white shadow-sm"
                          : "text-slate-600 hover:text-slate-900 dark:text-slate-300 dark:hover:text-slate-100"
                      }`}
                    >
                      {value === "day" ? "Par jour" : "Par heure"}
                    </button>
                  ))}
                </div>
              }
            >
              <div className="h-[340px]">
                <ResponsiveContainer width="100%" height="100%">
                  <AreaChart data={resultTimelineGranularity === "day" ? résultatSérieJour : résultatSérieHeure}>
                    <CartesianGrid stroke={palette.grid} strokeDasharray="4 8" vertical={false} />
                    <XAxis
                      dataKey={resultTimelineGranularity === "day" ? "jour" : "hour"}
                      tick={{ fill: palette.muted, fontSize: 10 }}
                      interval={0}
                      minTickGap={6}
                      height={40}
                      hide={false}
                    />
                    <YAxis tick={{ fill: palette.muted }} />
                    <Legend formatter={(value) => <span style={{ color: palette.fg }}>{value}</span>} />
                    {chartTooltip}
                    {résultatSeriesKeys.map((resultKey) => (
                      <Area
                        key={resultKey}
                        type="monotone"
                        dataKey={resultKey}
                        stackId="results"
                        stroke={getResultColor(resultKey)}
                        fill={getResultColor(resultKey)}
                        fillOpacity={0.24}
                        strokeWidth={2}
                      />
                    ))}
                  </AreaChart>
                </ResponsiveContainer>
              </div>
            </GlassCard>
          ) : null}

          {reportConfig.tables.pivotResult ? (
            <CrcRegionPivotWidget
              widgetId="pivotResult"
              title="1. Résultat par région"
              subtitle="Colonnes géographiques Drâa • Laâyoune • Souss-Massa• Inconnu · familles depuis le résultat normalisé."
              labelHeader="Résultat"
              rowLabelKey="name"
              rows={pivotResult}
              regionVisibility={columnVisibility.pivotRegions.pivotResult}
              onToggleRegion={(s) => togglePivotRegion("pivotResult", s)}
              isDark={isDark}
              palette={palette}
              exportBasename={exportFileBase}
              exportTableRef={pivotResultTableRef}
              exportChartRef={pivotResultChartRef}
            />
          ) : null}
            {reportConfig.tables.pivotMetier ? (
              <GlassCard
                title="2. Métier × Régions"
                subtitle="Métiers par Régions"
              >
                <div className="mb-4 flex items-center gap-3 flex-wrap">
                  <label className="text-xs font-semibold uppercase text-slate-500">
                    Résultat
                  </label>

                  <select
                    value={metierResultatFilter}
                    onChange={(e) =>
                      setMetierResultatFilter(e.target.value)
                    }
                    className="rounded-xl border border-slate-300 dark:border-slate-600 px-3 py-2 text-sm bg-white dark:bg-slate-900"
                  >
                    <option value="all">Tous</option>

                    {metierResultatOptions.map((r) => (
                      <option key={r} value={r}>
                        {r}
                      </option>
                    ))}
                  </select>

                  <span className="text-xs text-slate-500">
                    {pivotMet.length} métiers
                  </span>
                </div>

                <CrcRegionPivotWidget
                  widgetId="pivotMetier"
                  title=""
                  subtitle=""
                  labelHeader="Métier"
                  rowLabelKey="métier"
                  rows={pivotMet as any[]}
                  regionVisibility={columnVisibility.pivotRegions.pivotMetier}
                  onToggleRegion={(s) =>
                    togglePivotRegion("pivotMetier", s)
                  }
                  isDark={isDark}
                  palette={palette}
                  exportBasename={exportFileBase}
                  exportTableRef={pivotMetierTableRef}
                  exportChartRef={pivotMetierChartRef}
                />
              </GlassCard>
            ) : null}
          {reportConfig.tables.pivotNature ? (
            <CrcRegionPivotWidget
              widgetId="pivotNature"
              title="3. Nature de réclamation par Régions"
              subtitle={`${pivotNat.length} natures différentes · focus qualité dossiers`}
              labelHeader="Nature de Réclamation"
              rowLabelKey="nature"
              rows={pivotNat as any[]}
              regionVisibility={columnVisibility.pivotRegions.pivotNature}
              onToggleRegion={(s) => togglePivotRegion("pivotNature", s)}
              isDark={isDark}
              palette={palette}
              exportBasename={exportFileBase}
              exportTableRef={pivotNatureTableRef}
              exportChartRef={pivotNatureChartRef}
            />
          ) : null}

          {reportConfig.charts.teleopBars ? (
            <GlassCard title="Classement des téléopérateurs" subtitle="Comparez les performances de chaque téléopérateur selon le nombre d'appels traités et les résultats obtenus.">
            <div className="h-[440px]">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart layout="vertical" data={téléBar} margin={{ left: 28, right: 12 }}>
                  <CartesianGrid stroke={palette.grid} horizontal strokeDasharray="3 8" vertical={false} />
                  <XAxis tick={{ fill: palette.muted }} type="number" />
                  <YAxis type="category" dataKey="nom" tick={{ fill: palette.fg, fontSize: 11 }} width={128} />
                  {chartTooltip}
                  <Legend />
                  <Bar
                    dataKey="volume"
                    fill={AGGREGATE_VOLUME_BAR}
                    radius={[0, 4, 4, 0]}
                    maxBarSize={18}
                  />
<Bar
  dataKey="informés"
  fill={getResultColor("Clients informés")}
  name="Clients informés"
  maxBarSize={14}
/>

<Bar
  dataKey="tickets"
  fill={getResultColor("Tickets transmis")}
  name="Tickets transmis"
  maxBarSize={14}
/>

<Bar
  dataKey="appelsDécrochésInterrompus"
  fill={getResultColor("Appels décrochés interrompus")}
  name="Appels décrochés interrompus"
  maxBarSize={14}
/>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </GlassCard>
          ) : null}

          {reportConfig.tables.teleOpStats ? (
            <CrcTeleopStatsWidget
              rows={téléopRanking}
              metricVisibility={columnVisibility.teleOpMetrics}
              onToggleMetric={toggleTeleOpMetric}
              isDark={isDark}
              palette={{ muted: palette.muted, grid: palette.grid, tooltipBg: palette.tooltipBg }}
              exportBasename={exportFileBase}
              exportTableRef={teleTableRef}
              exportChartRef={teleChartRef}
            />
          ) : null}

          {reportConfig.charts.regionCards ? (
            <div className="grid xl:grid-cols-3 gap-4">
              {visibleRegions.map((rg) => (
                <CrcRegionResultCardWidget
                  key={rg}
                  region={rg}
                  rows={filteredRows}
                  palette={palette}
                  exportBasename={exportFileBase}
                />
              ))}
            </div>
          ) : null}

          {reportConfig.tables.rawPreview ? (
            <CrcRawPreviewWidget
              rows={filteredRows}
              rawColumns={reportConfig.rawColumns}
              onToggleColumn={toggleRawColumn}
              columnCells={RAW_PREVIEW_COLUMNS}
              isDark={isDark}
              palette={palette}
              exportBasename={exportFileBase}
            />
          ) : null}
        </>
      )}

      {rows.length > 0 ? (
        <GlassCard
          title="Faux traitements"
          subtitle="Lignes avec Région vide ou Métier vide (investigation opérationnelle)."
          action={
            <div className="flex gap-2">
              <button
                type="button"
                className="rounded-full px-3 py-1 text-[11px] font-semibold border border-slate-300 dark:border-slate-600"
                onClick={() =>
                  exportInvestigationExcel(fauxTraitementsRows, INVESTIGATION_COLS, `${exportFileBase}_faux_traitements`)
                }
              >
                Excel
              </button>
              <button
                type="button"
                className="rounded-full px-3 py-1 text-[11px] font-semibold border border-slate-300 dark:border-slate-600"
                onClick={() =>
                  void exportInvestigationPdf(
                    "Faux traitements",
                    fauxTraitementsRows,
                    INVESTIGATION_COLS,
                    `${exportFileBase}_faux_traitements`,
                  )
                }
              >
                PDF
              </button>
              <button
                type="button"
                className="rounded-full px-3 py-1 text-[11px] font-semibold border border-slate-300 dark:border-slate-600"
                onClick={() =>
                  void exportInvestigationPptx(
                    "Faux traitements",
                    fauxTraitementsRows,
                    INVESTIGATION_COLS,
                    `${exportFileBase}_faux_traitements`,
                  )
                }
              >
                PPTX
              </button>
            </div>
          }
        >
          <div className="mb-4 flex items-center gap-3 flex-wrap">
            <label className="text-xs font-semibold uppercase text-slate-500">
              Résultat
            </label>

            <select
              value={fauxResultatFilter}
              onChange={(e) => {
                setFauxResultatFilter(e.target.value);
                setFauxPage(1);
              }}
              className="rounded-xl border border-slate-300 dark:border-slate-600 px-3 py-2 text-sm bg-white dark:bg-slate-900"
            >
              <option value="all">Tous</option>

              {fauxResultatOptions.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>

            <span className="text-xs text-slate-500">
              {fauxTraitementsRows.length} lignes
            </span>
          </div>
          <div className="overflow-auto rounded-2xl border border-slate-200 dark:border-slate-700">
            <table className="min-w-[980px] w-full text-xs">
              <thead className="bg-slate-900 text-white">
                <tr>
                  {["Date + Heure", "Téléopérateur", "Résultat", "Région", "Métier", "Nature", "Téléphone"].map((h) => (
                    <th key={h} className="px-2 py-2 text-left whitespace-nowrap">
                      {h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {fauxPaged.map((r, i) => (
                  <tr key={`${r.rawIndex}-${i}`} className={i % 2 ? "bg-slate-50 dark:bg-slate-900/50" : ""}>
                    <td className="px-2 py-1">{formatDateTime(r.date)}</td>
                    <td className="px-2 py-1">{r.téléopérateur}</td>
                    <td className="px-2 py-1">{r.résultat}</td>
                    <td className="px-2 py-1">{REGION_SHORT[r.régionCanon]}</td>
                    <td className="px-2 py-1">{r.metier}</td>
                    <td className="px-2 py-1">{r.natureRéclamation}</td>
                    <td className="px-2 py-1 font-mono">{r.téléphone}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="mt-3 flex items-center gap-2">
            <button
              type="button"
              disabled={fauxPage <= 1}
              onClick={() => setFauxPage((p) => Math.max(1, p - 1))}
              className="rounded-full px-3 py-1 text-[11px] border border-slate-300 disabled:opacity-40"
            >
              Précédent
            </button>
            <span className="text-xs text-slate-500">
              Page {fauxPage} / {Math.max(1, Math.ceil(fauxTraitementsRows.length / fauxPerPage))}
            </span>
            <button
              type="button"
              disabled={fauxPage >= Math.ceil(Math.max(1, fauxTraitementsRows.length) / fauxPerPage)}
              onClick={() =>
                setFauxPage((p) => Math.min(Math.max(1, Math.ceil(fauxTraitementsRows.length / fauxPerPage)), p + 1))
              }
              className="rounded-full px-3 py-1 text-[11px] border border-slate-300 disabled:opacity-40"
            >
              Suivant
            </button>
          </div>
        </GlassCard>
      ) : null}

      {detailKpi ? (
        <div className="fixed inset-0 z-50 bg-slate-950/50 backdrop-blur-sm p-4 overflow-auto">
          <div className="max-w-[1400px] mx-auto mt-8 glass-panel p-5">
            <div className="flex items-center justify-between mb-4">
              <h3 className="text-lg font-semibold text-slate-900 dark:text-slate-50">
                Détail KPI — {detailKpi === "abandons" ? "Appels abandonnés" : detailKpi === "decroches" ? "Appels décrochés interrompus" : detailKpi === "informes" ? "Clients informés" : "Tickets transmis"}
              </h3>
              <button type="button" onClick={() => setDetailKpi(null)} className="rounded-full px-3 py-1 border border-slate-300">
                Fermer
              </button>
            </div>
            <div className="flex flex-wrap gap-3 mb-3 items-center">
              {REGION_ORDER.map((rg) => (
                <label key={rg} className="text-xs inline-flex items-center gap-1">
                  <input
                    type="checkbox"
                    checked={detailRegions[rg] !== false}
                    onChange={() => setDetailRegions((s) => ({ ...s, [rg]: !(s[rg] !== false) }))}
                  />
                  <span style={{ color: REGION_COLORS[rg] }}>{REGION_SHORT[rg]}</span>
                </label>
              ))}
              <button
                type="button"
                className="rounded-full px-3 py-1 text-[11px] border border-slate-300"
                onClick={() => exportInvestigationExcel(detailRows, INVESTIGATION_COLS, `${exportFileBase}_detail_${detailKpi}`)}
              >
                Export Excel
              </button>
              <button
                type="button"
                className="rounded-full px-3 py-1 text-[11px] border border-slate-300"
                onClick={() =>
                  void exportInvestigationPdf(
                    `Détail KPI ${detailKpi}`,
                    detailRows,
                    INVESTIGATION_COLS,
                    `${exportFileBase}_detail_${detailKpi}`,
                  )
                }
              >
                Export PDF
              </button>
              <button
                type="button"
                className="rounded-full px-3 py-1 text-[11px] border border-slate-300"
                onClick={() =>
                  void exportInvestigationPptx(
                    `Détail KPI ${detailKpi}`,
                    detailRows,
                    INVESTIGATION_COLS,
                    `${exportFileBase}_detail_${detailKpi}`,
                  )
                }
              >
                Export PPTX
              </button>
            </div>
            <div className="max-h-[65vh] overflow-auto rounded-2xl border border-slate-200 dark:border-slate-700">
              <table className="min-w-[1200px] w-full text-xs">
                <thead className="bg-slate-900 text-white sticky top-0">
                  <tr>
                    {[
                      "Date + Heure",
                      "Téléopérateur",
                      "Résultat brut Excel",
                      ...(detailKpi === "abandons" ? ["File d’attente"] : []),
                      "Métier",
                      "Région",
                      "Téléphone",
                      "Nature de réclamation",
                    ].map((h) => (
                      <th key={h} className="px-2 py-2 text-left whitespace-nowrap">{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {detailRows.map((r, i) => (
                    <tr key={`${r.rawIndex}-${i}`} className={i % 2 ? "bg-slate-50 dark:bg-slate-900/50" : ""}>
                      <td className="px-2 py-1">{formatDateTime(r.date)}</td>
                      <td className="px-2 py-1">{r.téléopérateur}</td>
                      <td className="px-2 py-1">{r.résultat}</td>
                      {detailKpi === "abandons" ? <td className="px-2 py-1">{r.tempsAttenteQueue || "—"}</td> : null}
                      <td className="px-2 py-1">{r.metier}</td>
                      <td className="px-2 py-1">{REGION_SHORT[r.régionCanon]}</td>
                      <td className="px-2 py-1 font-mono">{r.téléphone}</td>
                      <td className="px-2 py-1">{r.natureRéclamation}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      ) : null}

    </div>
  );
}
