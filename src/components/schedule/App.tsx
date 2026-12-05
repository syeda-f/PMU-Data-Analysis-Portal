"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import GradeAnalysis, { createDocxBlob } from "./GradeAnalysis";
import { collegeProfessors } from "./collegeProfessors";
import { CCES_MAJORS, ccesCourseCatalog, collegeCodeRules, type CcesMajor } from "./courseCatalogData";
import { scheduleCourses } from "./scheduleData";
import { canonicalCourseTitle, canonicalScheduleCode, unifiedCourseTitle, countCrossListedMerges, findCrossListedGroups, inferRoomCapacity, mergeCrossListedCourses, normalizeCourseTitle, recalculateConflicts, type Campus, type ConflictType, type ScheduleCourse } from "./scheduleImport";
import { blockConflictRules, electiveCourseCatalog, unmergedCcesCourseCatalog, type BlockConflictRule } from "./scheduleConstraintData";
import { prerequisitePairs, type PrerequisitePair } from "./prerequisiteData";
import {
  initialExams,
  type Exam,
  type ExamConflict,
  EXAM_HOURS,
  EXAM_DAYS,
  EXAM_SEMESTERS,
  calculateExamConflicts,
} from "./examData";

type College = "CCES" | "COBA" | "COE" | "COAD" | "CSHS" | "COL";
type Course = ScheduleCourse;
type ActiveView = "courses" | "grades" | "exams";
type CourseWorkspaceView = "schedule" | "conflicts" | "add";
type ConflictSeverity = "Critical" | "Non-critical";
type ConflictReportPair = {
  key: string;
  first: Course;
  second?: Course;
  types: ConflictType[];
  severity: ConflictSeverity;
};
type ConfigurableCourseOption = {
  code: string;
  title: string;
  hours: number;
  majors: readonly CcesMajor[];
  isElective: boolean;
};
type SectionRecommendation = {
  course: Course;
  campus: Campus;
  instructor: string;
  room: string;
  roomCapacity: number;
  day: string;
  startMinute: number;
  endMinute: number;
  score: number;
};

const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday"];
const initialCourses = scheduleCourses as unknown as ScheduleCourse[];
const TIMES = Array.from({ length: 16 }, (_, index) => {
  const hour = index + 8;
  const displayHour = hour > 12 ? hour - 12 : hour;
  const period = hour < 12 ? "AM" : "PM";
  return `${displayHour}:00 – ${displayHour}:59 ${period}`;
});

const downloadBlob = (blob: Blob, filename: string) => {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);
};

const createSimplePdf = (sourceLines: string[]) => {
  const clean = (value: string) => value.normalize("NFKD").replace(/[^\x20-\x7e]/g, "-").replace(/([\\()])/g, "\\$1");
  const wrappedLines = sourceLines.flatMap((line) => line.match(/.{1,105}(?:\s|$)/g)?.map((part) => part.trim()) ?? [line]);
  const pages = Array.from({ length: Math.max(1, Math.ceil(wrappedLines.length / 48)) }, (_, index) => wrappedLines.slice(index * 48, (index + 1) * 48));
  const fontId = 3 + pages.length * 2;
  const objects: string[] = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${pages.map((_, index) => `${3 + index * 2} 0 R`).join(" ")}] /Count ${pages.length} >>`,
  ];
  pages.forEach((lines, index) => {
    const pageId = 3 + index * 2;
    const stream = `BT /F1 8 Tf 32 810 Td 11 TL ${lines.map((line) => `(${clean(line)}) Tj T*`).join(" ")} ET`;
    objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 842] /Resources << /Font << /F1 ${fontId} 0 R >> >> /Contents ${pageId + 1} 0 R >>`);
    objects.push(`<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`);
  });
  objects.push("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  let pdf = "%PDF-1.4\n";
  const offsets = [0];
  objects.forEach((object, index) => {
    offsets.push(pdf.length);
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.slice(1).map((offset) => `${String(offset).padStart(10, "0")} 00000 n `).join("\n")}\ntrailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF`;
  return new Blob([pdf], { type: "application/pdf" });
};

const collegeNames: Record<College, string> = {
  CCES: "Computing",
  COBA: "Business",
  COE: "Engineering",
  COAD: "Architecture",
  CSHS: "Health Sciences & Core",
  COL: "Law",
};

const DAY_LABELS: Record<string, string> = {
  Sunday: "U",
  Monday: "M",
  Tuesday: "T",
  Wednesday: "W",
  Thursday: "R",
};

const SCHEDULE_API = process.env.NEXT_PUBLIC_API_URL || "https://pmu-data-analysis-portal-dap.onrender.com";
const SCHEDULE_SEMESTER_KEY = "schedule.selectedSemester";
type ScheduleSemesterEntry = { semester: string; campuses: Campus[] };
async function scheduleApi<T>(path: string, options?: RequestInit): Promise<T> {
  const response = await fetch(`${SCHEDULE_API}${path}`, options);
  if (!response.ok) {
    const payload = await response.json().catch(() => ({}));
    throw new Error(typeof payload.detail === "string" ? payload.detail : `Schedule request failed (${response.status})`);
  }
  return response.json() as Promise<T>;
}

const CCES_PREFIX_LEGEND = [
  { prefix: "AINT", label: "AINT" },
  { prefix: "COEN", label: "COEN" },
  { prefix: "SOEN", label: "SOEN" },
  { prefix: "CYSC", label: "CYSC" },
  { prefix: "COSC", label: "COSC" },
  { prefix: "ITAP", label: "ITAP" },
  { prefix: "GEIT", label: "GEIT" },
] as const;

function getCourseParts(code: string) {
  const match = code.trim().match(/^(\S+)\s+(\d+)/);
  return { prefix: match?.[1] ?? "", numeric: match?.[2] ?? "" };
}

// [CREDIT HOURS] Catalog hours when the course is listed there; otherwise the second digit of the course number (GEIT 3331 -> 3).
// One credit hour is 50 minutes of weekly contact time.
const catalogCreditHours = new Map<string, number>();
ccesCourseCatalog.forEach((item) => {
  // The catalog hours of a lab can carry a decimal (3.4); the whole part is the lecture credit hours.
  if (item.hours > 0 && !catalogCreditHours.has(item.code)) catalogCreditHours.set(item.code, Math.floor(item.hours));
});
function creditHoursForCode(code: string): number | null {
  const fromCatalog = catalogCreditHours.get(code) ?? catalogCreditHours.get(canonicalScheduleCode(code));
  if (fromCatalog) return fromCatalog;
  const digits = getCourseParts(code).numeric;
  const credits = digits.length >= 2 ? Number(digits[1]) : NaN;
  return Number.isFinite(credits) && credits > 0 ? credits : null;
}
// Meetings per week that fit the weekly contact time, e.g. 3 credits = 3 x 50 min or 2 x 75 min.
function meetingsPerWeek(credits: number, durationMinutes: number) {
  return Math.min(5, Math.max(1, Math.round((credits * 50) / Math.max(durationMinutes, 1))));
}
const MEETING_DAY_GROUPS = [
  ["Sunday", "Tuesday", "Thursday"],
  ["Monday", "Wednesday"],
  ["Sunday", "Tuesday"],
  ["Tuesday", "Thursday"],
  ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday"],
];

function getCcesColorPrefix(course: Course) {
  const prefix = getCourseParts(course.code).prefix;
  if (prefix !== "ASSE") return prefix === "CSEC" ? "CYSC" : prefix;
  const title = course.name.toUpperCase();
  if (/\b(AI|AINT)\b/.test(title)) return "AINT";
  if (/\b(COE|COEN)\b/.test(title)) return "COEN";
  if (/\b(SE|SOEN)\b/.test(title)) return "SOEN";
  if (/\b(CSEC|CYSC)\b/.test(title)) return "CYSC";
  if (/\b(CS|COSC)\b/.test(title)) return "COSC";
  if (/\b(IT|ITAP)\b/.test(title)) return "ITAP";
  return "GEIT";
}

function courseBelongsToCollege(code: string, college: string, title = "") {
  const { prefix, numeric } = getCourseParts(code);
  if (prefix === "ASSE" && title) {
    const asseCollege = /\bCOBA\b/i.test(title) ? "COBA" : /\bLAW\b/i.test(title) ? "COL" : "CCES";
    return college === asseCollege;
  }
  return (
    collegeCodeRules.some(
      (rule) =>
        rule.college === college &&
        rule.prefix === prefix &&
        (rule.numeric === null || rule.numeric === numeric)
    ) ||
    (college === "CCES" && ccesCourseCatalog.some((item) => item.code === code))
  );
}

function isCcesCatalogCourse(course: Course) {
  const canonicalTitle = normalizeCourseTitle(canonicalCourseTitle(course.code, course.name));
  return unmergedCcesCourseCatalog.some(
    (item) => item.code === course.code && normalizeCourseTitle(unifiedCourseTitle(item.code, item.title)) === canonicalTitle
  );
}

// Department filter = course prefix: ITAP -> only ITAP courses, several departments -> their union.
// For CCES, ASSE courses count under the major named in their title and CSEC counts as CYSC.
function departmentMatchesCourse(course: Course, departments: string[], ccesMode: boolean) {
  if (departments.length === 0) return true;
  if (!ccesMode) return departments.includes(getCourseParts(course.code).prefix);
  const department = getCcesColorPrefix(course);
  return departments.some((selected) => (selected === "CSEC" ? "CYSC" : selected) === department);
}

function keepValidSelections(current: string[], options: readonly string[]) {
  const next = current.filter((item) => options.includes(item));
  return next.length === current.length && next.every((item, index) => item === current[index])
    ? current
    : next;
}

function formatMinutes(minutes: number) {
  const hour = Math.floor(minutes / 60);
  const minute = String(minutes % 60).padStart(2, "0");
  const period = hour < 12 ? "AM" : "PM";
  const displayHour = hour % 12 || 12;
  return `${displayHour}:${minute} ${period}`;
}

function getCourseLevel(code: string) {
  const firstDigit = Number(code.match(/\d/)?.[0]);
  return firstDigit === 0 ? "Prep" : ["Freshman", "Sophomore", "Junior", "Senior"][firstDigit - 1] ?? "";
}

function Icon({
  name,
  size = 18,
}: {
  name:
    | "upload"
    | "plus"
    | "search"
    | "chevron"
    | "warning"
    | "warningTriangle"
    | "calendar"
    | "close"
    | "spark"
    | "sun"
    | "moon"
    | "fileText"
    | "userCheck"
    | "chart";
  size?: number;
}) {
  const paths = {
    upload: (
      <>
        <path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5" />
        <path d="M4 15v4h16v-4" />
      </>
    ),
    plus: <path d="M12 5v14M5 12h14" />,
    search: (
      <>
        <circle cx="11" cy="11" r="7" />
        <path d="m20 20-4-4" />
      </>
    ),
    chevron: <path d="m8 10 4 4 4-4" />,
    warning: (
      <>
        <path d="M12 3 2.5 20h19L12 3Z" />
        <path d="M12 9v5m0 3h.01" />
      </>
    ),
    warningTriangle: (
      <>
        <path
          d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"
          fill="#fef08a"
          stroke="#dc2626"
          strokeWidth="2"
        />
        <line x1="12" y1="9" x2="12" y2="13" stroke="#991b1b" strokeWidth="2.2" strokeLinecap="round" />
        <circle cx="12" cy="17" r="1.1" fill="#991b1b" stroke="none" />
      </>
    ),
    calendar: (
      <>
        <rect x="3" y="5" width="18" height="16" rx="2" />
        <path d="M16 3v4M8 3v4M3 10h18" />
      </>
    ),
    close: <path d="m6 6 12 12M18 6 6 18" />,
    spark: (
      <>
        <path d="m12 3 1.6 4.4L18 9l-4.4 1.6L12 15l-1.6-4.4L6 9l4.4-1.6L12 3Z" />
        <path d="m18 15 .8 2.2L21 18l-2.2.8L18 21l-.8-2.2L15 18l2.2-.8L18 15Z" />
      </>
    ),
    sun: (
      <>
        <circle cx="12" cy="12" r="4" />
        <path d="M12 2v2m0 16v2M4.93 4.93l1.42 1.42m11.3 11.3 1.42 1.42M2 12h2m16 0h2M4.93 19.07l1.42-1.42m11.3-11.3 1.42-1.42" />
      </>
    ),
    moon: <path d="M20.5 15.2A8.5 8.5 0 0 1 8.8 3.5 8.5 8.5 0 1 0 20.5 15.2Z" />,
    fileText: (
      <>
        <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
        <polyline points="14 2 14 8 20 8" />
        <line x1="16" y1="13" x2="8" y2="13" />
        <line x1="16" y1="17" x2="8" y2="17" />
        <polyline points="10 9 9 9 8 9" />
      </>
    ),
    userCheck: (
      <>
        <path d="M16 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2" />
        <circle cx="8.5" cy="7" r="4" />
        <polyline points="17 11 19 13 23 9" />
      </>
    ),
    chart: (
      <>
        <path d="M4 20V10M10 20V4M16 20v-7M22 20V7" />
      </>
    ),
  };
  return (
    <svg
      className="icon"
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.8"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      {paths[name]}
    </svg>
  );
}

function Button({
  children,
  variant = "primary",
  onClick,
  className = "",
  disabled = false,
}: {
  children: React.ReactNode;
  variant?: "primary" | "secondary" | "ghost";
  onClick?: () => void;
  className?: string;
  disabled?: boolean;
}) {
  return (
    <button className={`button button--${variant} ${className}`} onClick={onClick} disabled={disabled}>
      {children}
    </button>
  );
}

function Select({
  label,
  value,
  options,
  onChange,
}: {
  label: string;
  value: string;
  options: string[];
  onChange: (value: string) => void;
}) {
  return (
    <label className="select-control">
      <span>{label}</span>
      <span className="select-wrap">
        <select value={value} onChange={(event) => onChange(event.target.value)}>
          {options.map((option) => (
            <option key={option}>{option}</option>
          ))}
        </select>
        <Icon name="chevron" size={15} />
      </span>
    </label>
  );
}

const FILTER_OPEN_EVENT = "schedule-filter-open";

function useExclusiveFilterMenu() {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);
  const menuId = useRef(Symbol("filter-menu"));

  useEffect(() => {
    const closeOnOutsideClick = (event: MouseEvent) => {
      if (!containerRef.current?.contains(event.target as Node)) setOpen(false);
    };
    const closeWhenAnotherOpens = (event: Event) => {
      if ((event as CustomEvent<symbol>).detail !== menuId.current) setOpen(false);
    };

    document.addEventListener("mousedown", closeOnOutsideClick);
    document.addEventListener(FILTER_OPEN_EVENT, closeWhenAnotherOpens);
    return () => {
      document.removeEventListener("mousedown", closeOnOutsideClick);
      document.removeEventListener(FILTER_OPEN_EVENT, closeWhenAnotherOpens);
    };
  }, []);

  const toggleOpen = () => {
    const nextOpen = !open;
    if (nextOpen) {
      document.dispatchEvent(new CustomEvent(FILTER_OPEN_EVENT, { detail: menuId.current }));
    }
    setOpen(nextOpen);
  };

  return { open, setOpen, toggleOpen, containerRef };
}

function FilterSelect({
  label,
  value,
  options,
  onChange,
}: {
  label: string;
  value: string;
  options: string[];
  onChange: (value: string) => void;
}) {
  const { open, setOpen, toggleOpen, containerRef } = useExclusiveFilterMenu();
  const [query, setQuery] = useState("");
  const filteredOptions = options.filter((option) => option.toLowerCase().includes(query.trim().toLowerCase()));

  return (
    <div className="select-control filter-select" ref={containerRef}>
      <span>{label}</span>
      <button
        type="button"
        className="multi-select__trigger"
        aria-expanded={open}
        onClick={() => {
          toggleOpen();
          setQuery("");
        }}
      >
        <span>{value}</span>
        <Icon name="chevron" size={15} />
      </button>
      {open && (
        <div className="multi-select__menu filter-select__menu">
          <label className="filter-option-search">
            <Icon name="search" size={14} />
            <input
              autoFocus
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder={`Search ${label.toLowerCase()}…`}
            />
          </label>
          <div className="filter-select__options">
            {filteredOptions.map((option) => (
              <button
                type="button"
                className={option === value ? "filter-select__option filter-select__option--active" : "filter-select__option"}
                key={option}
                onClick={() => {
                  onChange(option);
                  setOpen(false);
                  setQuery("");
                }}
              >
                <span>{option}</span>
                {option === value && <span aria-hidden="true">✓</span>}
              </button>
            ))}
            {filteredOptions.length === 0 && <span className="filter-select__empty">No matching options</span>}
          </div>
        </div>
      )}
    </div>
  );
}

function MultiSelect({
  label,
  values,
  options,
  onChange,
}: {
  label: string;
  values: string[];
  options: string[];
  onChange: (values: string[]) => void;
}) {
  const { open, setOpen, toggleOpen, containerRef } = useExclusiveFilterMenu();
  const [query, setQuery] = useState("");
  const toggleValue = (option: string) => {
    onChange(values.includes(option) ? values.filter((value) => value !== option) : [...values, option]);
    setOpen(false);
    setQuery("");
  };
  const filteredOptions = options.filter((option) => option.toLowerCase().includes(query.trim().toLowerCase()));
  return (
    <div className="select-control multi-select" ref={containerRef}>
      <span>{label}</span>
      <button
        type="button"
        className="multi-select__trigger"
        onClick={() => {
          toggleOpen();
          setQuery("");
        }}
      >
        <span>{values.length ? `${values.length} slots selected` : "All time slots"}</span>
        <Icon name="chevron" size={15} />
      </button>
      {open && (
        <div className="multi-select__menu">
          <div className="multi-select__head">
            <strong>Select time slots</strong>
            <button onClick={() => { onChange([]); setOpen(false); }}>Clear</button>
          </div>
          <label className="filter-option-search">
            <Icon name="search" size={14} />
            <input
              autoFocus
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder="Search time slots…"
            />
          </label>
          {filteredOptions.map((option) => (
            <label key={option}>
              <input type="checkbox" checked={values.includes(option)} onChange={() => toggleValue(option)} />
              <span>{option}</span>
            </label>
          ))}
          {filteredOptions.length === 0 && <span className="filter-select__empty">No matching options</span>}
        </div>
      )}
    </div>
  );
}

function SearchableMultiFilter({
  label,
  values,
  options,
  emptyLabel,
  colorSelections = false,
  showSelectedChips = true,
  onChange,
}: {
  label: string;
  values: string[];
  options: string[];
  emptyLabel: string;
  colorSelections?: boolean;
  showSelectedChips?: boolean;
  onChange: (values: string[]) => void;
}) {
  const { open, setOpen, toggleOpen, containerRef } = useExclusiveFilterMenu();
  const [query, setQuery] = useState("");
  const orderedOptions = [
    ...values.filter((value) => options.includes(value)),
    ...options.filter((option) => !values.includes(option)),
  ];
  const filteredOptions = orderedOptions.filter((option) =>
    option.toLowerCase().includes(query.trim().toLowerCase())
  );
  const toggleValue = (option: string) => {
    onChange(values.includes(option) ? values.filter((value) => value !== option) : [...values, option]);
    setOpen(false);
    setQuery("");
  };

  return (
    <div className="select-control multi-select" ref={containerRef}>
      <span>{label}</span>
      <button
        type="button"
        className="multi-select__trigger"
        aria-expanded={open}
        onClick={() => {
          toggleOpen();
          setQuery("");
        }}
      >
        <span>{values.length ? `${values.length} selected` : emptyLabel}</span>
        <Icon name="chevron" size={15} />
      </button>
      {showSelectedChips && values.length > 0 && (
        <div className="selected-filter-chips" aria-label={`Selected ${label.toLowerCase()}`}>
          {values.map((value) => (
            <span
              className={`selected-filter-chip ${colorSelections ? `instructor-track-${values.indexOf(value) % 12}` : ""}`}
              key={value}
            >
              <span title={value}>{value}</span>
              <button
                type="button"
                aria-label={`Remove ${value}`}
                onClick={() => onChange(values.filter((selected) => selected !== value))}
              >
                <Icon name="close" size={10} />
              </button>
            </span>
          ))}
        </div>
      )}
      {open && (
        <div className="multi-select__menu">
          <div className="multi-select__head">
            <strong>Select {label.toLowerCase()}</strong>
            <button type="button" onClick={() => { onChange([]); setOpen(false); }}>Clear</button>
          </div>
          <label className="filter-option-search">
            <Icon name="search" size={14} />
            <input
              autoFocus
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder={`Search ${label.toLowerCase()}…`}
            />
          </label>
          {filteredOptions.map((option) => (
            <label key={option}>
              <input type="checkbox" checked={values.includes(option)} onChange={() => toggleValue(option)} />
              {colorSelections && values.includes(option) && (
                <i className={`instructor-color-dot instructor-track-${values.indexOf(option) % 12}`} />
              )}
              <span>{option}</span>
            </label>
          ))}
          {filteredOptions.length === 0 && <span className="filter-select__empty">No matching options</span>}
        </div>
      )}
    </div>
  );
}

function CheckboxFilter({
  label,
  values,
  options,
  onChange,
}: {
  label: string;
  values: string[];
  options: string[];
  onChange: (values: string[]) => void;
}) {
  return (
    <fieldset className="checkbox-filter">
      <legend>{label}</legend>
      <div>
        {options.map((option) => (
          <label key={option}>
            <input
              type="checkbox"
              checked={values.includes(option)}
              onChange={() =>
                onChange(values.includes(option) ? values.filter((value) => value !== option) : [...values, option])
              }
            />
            <span>{option}</span>
          </label>
        ))}
      </div>
    </fieldset>
  );
}

// [ADDED SECTIONS] Sections added in the app are saved per semester in this browser, so a refresh or
// re-import keeps them and the schedule export includes them unchanged.
const ADDED_SECTIONS_KEY = "schedule.userAddedSections.v1";
function readAddedSections(semester: string): ScheduleCourse[] {
  try {
    const all = JSON.parse(window.localStorage.getItem(ADDED_SECTIONS_KEY) ?? "{}") as Record<string, ScheduleCourse[]>;
    const sections = all[semester || "default"];
    return Array.isArray(sections) ? sections : [];
  } catch { return []; }
}
function writeAddedSections(semester: string, sections: ScheduleCourse[]) {
  try {
    const all = JSON.parse(window.localStorage.getItem(ADDED_SECTIONS_KEY) ?? "{}") as Record<string, ScheduleCourse[]>;
    if (sections.length) all[semester || "default"] = sections;
    else delete all[semester || "default"];
    window.localStorage.setItem(ADDED_SECTIONS_KEY, JSON.stringify(all));
  } catch { /* Storage may be unavailable. */ }
}
function withAddedSections(records: ScheduleCourse[], semester: string) {
  const ids = new Set(records.map((record) => record.id));
  return [...records, ...readAddedSections(semester).filter((section) => !ids.has(section.id))];
}

function FileImport({
  label,
  campus,
  onImport,
}: {
  label: string;
  campus?: Campus;
  onImport: (file: File, campus?: Campus) => Promise<number>;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState("");
  const [status, setStatus] = useState<"idle" | "loading" | "done" | "error">("idle");
  const [message, setMessage] = useState(campus ? `${campus} campus · .xlsx or .csv` : "Male / Female detected from CAMP CODE (M1 / F1) · .xlsx or .csv");
  const handleFile = async (selectedFile?: File) => {
    if (!selectedFile) return;
    setStatus("loading");
    setMessage("Reading workbook…");
    try {
      const count = await onImport(selectedFile, campus);
      setFile(selectedFile.name);
      setMessage(`${count} scheduled sections loaded`);
      setStatus("done");
    } catch (error) {
      setMessage(error instanceof Error ? error.message : "Unable to import workbook");
      setStatus("error");
    }
  };
  return (
    <div className={`import-item import-item--${status}`}>
      <input
        ref={inputRef}
        className="sr-only"
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={(event) => {
          void handleFile(event.target.files?.[0]);
          event.target.value = "";
        }}
      />
      <button className="import-button" onClick={() => inputRef.current?.click()}>
        <span className="import-icon">
          <Icon name="upload" size={17} />
        </span>
        <span>
          <strong>{status === "loading" ? "Importing…" : file || label}</strong>
          <small>{message}</small>
        </span>
      </button>
    </div>
  );
}

function StatCard({ value, label, detail, tone }: { value: string; label: string; detail: string; tone?: string }) {
  return (
    <div className={`stat-card ${tone ? `stat-card--${tone}` : ""}`}>
      <div className="stat-card__top">
        <span className="stat-value">{value}</span>
        <span className="stat-detail">{detail}</span>
      </div>
      <span className="stat-label">{label}</span>
    </div>
  );
}

function CourseCard({
  course,
  showConflicts,
  colorByCcesPrefix,
  instructorTrack,
  onSelect,
}: {
  course: Course;
  showConflicts: boolean;
  colorByCcesPrefix: boolean;
  instructorTrack?: number;
  onSelect: (course: Course) => void;
}) {
  const conflictLabel = course.conflicts.length ? ` · Conflicts: ${course.conflicts.join(", ")}` : "";
  return (
    <button
      className={`course-card ${colorByCcesPrefix ? `prefix-${getCcesColorPrefix(course).toLowerCase()}` : `college-${course.college.toLowerCase()}`} ${
        instructorTrack !== undefined ? `instructor-track-${instructorTrack % 12}` : ""
      } ${showConflicts && course.conflicts.length ? "course-card--conflict" : ""}`}
      title={`${course.name} · Section ${course.section} · ${course.instructor} · ${course.room}${conflictLabel}`}
      onClick={() => onSelect(course)}
    >
      <span className="course-card__line">
        <strong className="course-card__title">{course.name}</strong>
        <span className="course-card__instructor">{course.instructor}</span>
        <i>{course.section}</i>
        <span>{course.code}</span>
        {showConflicts && course.conflicts.length > 0 && (
          <>
            <span className="conflict-badge" title={`Conflict: ${course.conflicts.join(", ")}`}>
              <Icon name="warningTriangle" size={14} />
            </span>
          </>
        )}
      </span>
    </button>
  );
}

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveView>("courses");
  const [courseWorkspaceView, setCourseWorkspaceView] = useState<CourseWorkspaceView>("schedule");
  const [addedSections, setAddedSections] = useState<ScheduleCourse[]>([]);
  const userAddedSections = addedSections.length;
  const [courses, setCourses] = useState<ScheduleCourse[]>(() => recalculateConflicts(initialCourses));
  const [exams, setExams] = useState<Exam[]>(initialExams);
  const [scheduleSemesters, setScheduleSemesters] = useState<ScheduleSemesterEntry[]>([]);
  const [scheduleSemester, setScheduleSemester] = useState<string>("");
  const [scheduleLoadError, setScheduleLoadError] = useState("");
  const scheduleLoadId = useRef(0);
  const [serverMerged, setServerMerged] = useState<ScheduleCourse[] | null>(null);
  const [serverMergedVersion, setServerMergedVersion] = useState(0);
  useEffect(() => {
    try {
      setScheduleSemester(window.localStorage.getItem(SCHEDULE_SEMESTER_KEY) ?? "");
    } catch { /* Storage may be unavailable. */ }
  }, []);
  const selectScheduleSemester = (semester: string) => {
    setScheduleSemester(semester);
    window.localStorage.setItem(SCHEDULE_SEMESTER_KEY, semester);
  };
  useEffect(() => {
    let cancelled = false;
    scheduleApi<{ semesters: ScheduleSemesterEntry[] }>("/api/schedules/semesters")
      .then(({ semesters }) => {
        if (cancelled) return;
        setScheduleSemesters(semesters);
        setScheduleSemester((previous) => {
          const selected = semesters.some((entry) => entry.semester === previous) ? previous : (semesters[0]?.semester ?? "");
          if (selected) window.localStorage.setItem(SCHEDULE_SEMESTER_KEY, selected);
          return selected;
        });
      })
      .catch((error) => { if (!cancelled) setScheduleLoadError(error instanceof Error ? error.message : "Backend unavailable"); });
    return () => { cancelled = true; };
  }, []);
  useEffect(() => {
    if (!scheduleSemester) return;
    const loadId = ++scheduleLoadId.current;
    scheduleApi<{ records: ScheduleCourse[] }>(`/api/schedules?semester=${encodeURIComponent(scheduleSemester)}`)
      .then(({ records }) => {
        if (loadId !== scheduleLoadId.current) return;
        setCourses(recalculateConflicts(withAddedSections(records, scheduleSemester)));
        setAddedSections(readAddedSections(scheduleSemester));
        setScheduleLoadError("");
        setSelectedCourse(null);
      })
      .catch((error) => { if (loadId === scheduleLoadId.current) setScheduleLoadError(error instanceof Error ? error.message : "Unable to load semester"); });
  }, [scheduleSemester]);

  const [theme, setTheme] = useState<"light" | "dark">("light");

  // Course schedule filters
  const [colleges, setColleges] = useState<string[]>(["CCES"]);
  const [campusTab, setCampusTab] = useState<"All" | "Female" | "Male">("All");
  const [types, setTypes] = useState<string[]>(["Lecture", "Lab"]);
  const [departments, setDepartments] = useState<string[]>([]);
  const [levels, setLevels] = useState<string[]>([]);
  const [statuses, setStatuses] = useState<string[]>(["Open", "Closed"]);
  const [instructors, setInstructors] = useState<string[]>([]);
  const [rooms, setRooms] = useState<string[]>([]);
  const [timeSlots, setTimeSlots] = useState<string[]>([]);
  const [courseNames, setCourseNames] = useState<string[]>([]);
  const [prefixes, setPrefixes] = useState<string[]>([]);
  const [numericCodes, setNumericCodes] = useState<string[]>([]);
  const [search, setSearch] = useState("");
  const [showConflicts, setShowConflicts] = useState(true);
  // Keep the first server render and client render identical.
  const [mergeCrossListed, setMergeCrossListed] = useState<boolean>(false);
  const [crossListedPreferenceLoaded, setCrossListedPreferenceLoaded] = useState(false);
  useEffect(() => {
    try {
      setMergeCrossListed(window.localStorage.getItem("gradeAnalysis.crossListedMerged") === "true");
    } catch { /* Storage may be disabled. */ }
    setCrossListedPreferenceLoaded(true);
  }, []);
  useEffect(() => {
    // Do not overwrite the saved preference before reading it on mount.
    if (!crossListedPreferenceLoaded) return;
    try { window.localStorage.setItem("gradeAnalysis.crossListedMerged", String(mergeCrossListed)); }
    catch { /* Storage may be disabled. */ }
  }, [mergeCrossListed, crossListedPreferenceLoaded]);
  // [FILTERS] Toggling merge no longer clears the filters; keepValidSelections below only drops values that stop existing.
  // [CROSS-LISTED] The code mapping now lives in the browser (crossListedData.ts); no backend request is needed.
  const crossListMapVersion = 0;
  const [showFilters, setShowFilters] = useState(true);
  const [showCourseConfig, setShowCourseConfig] = useState(false);
  const [configuredCourses, setConfiguredCourses] = useState<string[]>(() =>
    Array.from(new Set(unmergedCcesCourseCatalog.map((item) => item.code)))
  );
  const [configCategories, setConfigCategories] = useState({ MATH: true, GEIT: true, Electives: true });
  const [conflictReportSnapshot, setConflictReportSnapshot] = useState<ScheduleCourse[] | null>(null);
  const [includedConflictTypes, setIncludedConflictTypes] = useState<ConflictType[]>(["block", "prerequisite"]);
  const [conflictReportColleges, setConflictReportColleges] = useState<string[]>(["CCES"]);
  const [conflictReportDepartments, setConflictReportDepartments] = useState<string[]>([]);
  const [conflictReportGender, setConflictReportGender] = useState<"All" | Campus>("All");
  const [conflictSeverities, setConflictSeverities] = useState<ConflictSeverity[]>(["Critical"]);
  const [showConflictRuleConfig, setShowConflictRuleConfig] = useState(false);
  const [editableBlockRules, setEditableBlockRules] = useState<BlockConflictRule[]>(() => blockConflictRules.map((rule) => ({ ...rule, conflictingTitles: [...rule.conflictingTitles] })));
  const [editablePrerequisiteRules, setEditablePrerequisiteRules] = useState<PrerequisitePair[]>(() => prerequisitePairs.map((pair) => ({ ...pair })));
  const [recommendCollege, setRecommendCollege] = useState<string>("All colleges");
  const [recommendDepartmentsSelected, setRecommendDepartmentsSelected] = useState<string[]>([]);
  const [recommendCourse, setRecommendCourse] = useState<string>("Select a course");
  const [recommendInstructor, setRecommendInstructor] = useState<string>("All instructors");
  const [recommendCampus, setRecommendCampus] = useState<"All campuses" | Campus>("All campuses");
  const [recommendType, setRecommendType] = useState<"Lecture" | "Lab">("Lecture");
  const [selectedRecommendation, setSelectedRecommendation] = useState(0);
  const [visibleDays, setVisibleDays] = useState<string[]>(DAYS);
  const [selectedCourse, setSelectedCourse] = useState<Course | null>(null);

  // Exam schedule filters
  const [examSemester, setExamSemester] = useState<string>("Spring 2026");
  const [examCollege, setExamCollege] = useState<string>("All colleges");
  const [examDepartmentsSelected, setExamDepartmentsSelected] = useState<string[]>([]);
  const [examLevel, setExamLevel] = useState<string>("All levels");
  const [examGender, setExamGender] = useState<"All" | "Female" | "Male">("All");
  const [examInstructorsSelected, setExamInstructorsSelected] = useState<string[]>([]);
  const [examHour, setExamHour] = useState<string>("All hours");
  const [examRoom, setExamRoom] = useState<string>("All rooms");
  const [examSearch, setExamSearch] = useState<string>("");
  const [selectedExam, setSelectedExam] = useState<Exam | null>(null);
  const [examHighlightConflicts, setExamHighlightConflicts] = useState(true);
  const [selectedExamDay, setSelectedExamDay] = useState<string>("All days");
  const [visibleExamDays, setVisibleExamDays] = useState<string[]>([...EXAM_DAYS]);
  const [showExamColumnPicker, setShowExamColumnPicker] = useState(false);

  useEffect(() => {
    const savedTheme = window.localStorage.getItem("schedule-theme");
    if (savedTheme === "light" || savedTheme === "dark") setTheme(savedTheme);
    else if (window.matchMedia("(prefers-color-scheme: dark)").matches) setTheme("dark");
  }, []);

  useEffect(() => {
    window.localStorage.setItem("schedule-theme", theme);
    document.documentElement.style.colorScheme = theme;
  }, [theme]);

  useEffect(() => {
    setServerMerged(null);
    if (!mergeCrossListed || !scheduleSemester) return;
    let cancelled = false;
    scheduleApi<{ records: ScheduleCourse[] }>(`/api/schedules?semester=${encodeURIComponent(scheduleSemester)}&merge=true`)
      .then(({ records }) => { if (!cancelled) setServerMerged(records); })
      .catch(() => { /* keep the in-browser merge */ });
    return () => { cancelled = true; };
  }, [mergeCrossListed, scheduleSemester, serverMergedVersion]);

  // Normalize cross-listed records before applying filters or building dropdown options.
  // The backend does the merge (same rules as before); the in-browser merge is only the fallback
  // while it loads or if the backend is unreachable.
  const scheduleViewCourses = useMemo(() => {
    if (!mergeCrossListed) return courses;
    if (serverMerged) return recalculateConflicts([...serverMerged, ...addedSections.filter((section) => !serverMerged.some((record) => record.id === section.id))]);
    return mergeCrossListedCourses(courses);
  }, [courses, mergeCrossListed, serverMerged, addedSections, crossListMapVersion]);
  const crossListedMergeCount = useMemo(
    () => countCrossListedMerges(courses.filter((course) => campusTab === "All" || course.gender === campusTab)),
    [courses, campusTab, crossListMapVersion]
  );

  const currentMeta = useMemo(
    () => ({
      totalSections: scheduleViewCourses.length,
      femaleSections: scheduleViewCourses.filter((course) => course.gender === "Female").length,
      maleSections: scheduleViewCourses.filter((course) => course.gender === "Male").length,
      openSections: scheduleViewCourses.filter((course) => course.status === "Open").length,
      closedSections: scheduleViewCourses.filter((course) => course.status === "Closed").length,
      conflictSections: scheduleViewCourses.filter((course) => course.conflicts.length > 0).length,
      rooms: new Set(scheduleViewCourses.filter((course) => course.room !== "-").map((course) => course.room)).size,
      enrollment: scheduleViewCourses.reduce((total, course) => total + course.enrolled, 0),
      capacityIssues: scheduleViewCourses.filter((course) => course.conflicts.includes("capacity")).length,
    }),
    [scheduleViewCourses]
  );
  const examMeta = useMemo(() => {
    const total = exams.length;
    const withConflicts = exams.filter((e) => e.conflicts.length > 0).length;
    const femaleCount = exams.filter((e) => e.gender === "Female").length;
    const maleCount = exams.filter((e) => e.gender === "Male").length;
    const uniqueRooms = new Set(exams.map((e) => e.room)).size;
    const totalStudents = exams.reduce((acc, e) => acc + (e.numStudents || 0), 0);
    return { total, withConflicts, femaleCount, maleCount, uniqueRooms, totalStudents };
  }, [exams]);

  const deleteScheduleSemester = async () => {
    if (!scheduleSemester) return;
    if (!window.confirm(`Delete all saved data for semester ${scheduleSemester}? You can import it again afterwards.`)) return;
    await scheduleApi(`/api/schedules?semester=${encodeURIComponent(scheduleSemester)}`, { method: "DELETE" });
    const { semesters } = await scheduleApi<{ semesters: ScheduleSemesterEntry[] }>("/api/schedules/semesters");
    ++scheduleLoadId.current;
    setScheduleSemesters(semesters);
    const next = semesters[0]?.semester ?? "";
    setScheduleSemester(next);
    window.localStorage.setItem(SCHEDULE_SEMESTER_KEY, next);
    if (!next) { setCourses([]); setAddedSections([]); setSelectedCourse(null); }
  };

  const handleImport = async (file: File, campus?: Campus) => {
    // The backend reads the raw CSV/XLSX, unifies titles, types labs, validates and saves it.
    const upload = async (replaceExisting: boolean) => {
      const body = new FormData();
      body.append("file", file);
      body.append("replace_existing", String(replaceExisting));
      return scheduleApi<{ status: "imported" | "exists"; semester: string; campuses: Campus[]; existing?: Campus[]; count: number }>(
        "/api/schedules/process",
        { method: "POST", body }
      );
    };
    let result = await upload(false);
    if (result.status === "exists") {
      const replacing = (result.existing ?? []).join(" and ");
      if (!window.confirm(`Semester ${result.semester} already contains ${replacing} campus data. Replace only ${replacing} for this semester?`)) {
        throw new Error("Import cancelled; existing schedule preserved.");
      }
      result = await upload(true);
    }
    const { semester, campuses } = result;
    const { semesters } = await scheduleApi<{ semesters: ScheduleSemesterEntry[] }>("/api/schedules/semesters");
    setScheduleSemesters(semesters);
    // Update immediately even when the semester was already selected.
    const { records } = await scheduleApi<{ records: ScheduleCourse[] }>(
      `/api/schedules?semester=${encodeURIComponent(semester)}`
    );
    ++scheduleLoadId.current;
    setCourses(recalculateConflicts(withAddedSections(records, semester)));
    setAddedSections(readAddedSections(semester));
    setServerMergedVersion((version) => version + 1);
    selectScheduleSemester(semester);
    setSelectedCourse(null);
    setScheduleLoadError("");
    setCampusTab(campus && campuses.includes(campus) ? campus : campuses.length > 1 ? "All" : campuses[0]);
    return result.count;
  };

  const activeCcesCatalog = mergeCrossListed ? ccesCourseCatalog : unmergedCcesCourseCatalog;
  const selectedCcesMajors = departments.filter((department): department is CcesMajor =>
    CCES_MAJORS.includes(department as CcesMajor)
  );
  const selectedElectiveRows = useMemo(
    () => electiveCourseCatalog.filter((item) => selectedCcesMajors.includes(item.department)),
    [selectedCcesMajors]
  );
  const selectedElectiveCodes = useMemo(
    () => new Set(selectedElectiveRows.map((item) => item.code)),
    [selectedElectiveRows]
  );
  // Same merged list as the Schedule view, so filters, dropdowns and counts always agree
  // (and it re-merges when the backend code map arrives).
  const analysisCourses = scheduleViewCourses;
  const filteredCourses = useMemo(
    () =>
      analysisCourses.filter((course) => {
        const query = search.trim().toLowerCase();
        const { prefix, numeric } = getCourseParts(course.code);
        const ccesRows = ccesCourseCatalog.filter((item) => (mergeCrossListed ? canonicalScheduleCode(item.code, item.title, course.semester) : item.code) === course.code);
        const selectedMajors = departments.filter((department): department is CcesMajor =>
          CCES_MAJORS.includes(department as CcesMajor)
        );
        const ccesSelected = colleges.includes("CCES") || selectedMajors.length > 0;
        const isMajorCourse = departmentMatchesCourse(course, departments, true);
        const isElective =
          selectedMajors.length > 0 &&
          !selectedMajors.includes(prefix as CcesMajor) &&
          prefix !== "MATH" &&
          prefix !== "GEIT";
        const passesConfiguration =
          !ccesSelected ||
          ((configuredCourses.includes(course.code) || (mergeCrossListed && ccesCourseCatalog.some((item) => canonicalScheduleCode(item.code, item.title, course.semester) === course.code && configuredCourses.includes(item.code)))) &&
            (prefix !== "MATH" || configCategories.MATH) &&
            (prefix !== "GEIT" || configCategories.GEIT) &&
            (!isElective || configCategories.Electives));
        return (
          (colleges.length === 0 || colleges.some((college) => courseBelongsToCollege(course.code, college, course.name))) &&
          (!ccesSelected || isCcesCatalogCourse(course) || isElective) &&
          (campusTab === "All" || course.gender === campusTab) &&
          types.includes(course.roomType) &&
          (departments.length === 0 || (ccesSelected ? isMajorCourse : departments.includes(prefix))) &&
          (courseNames.length === 0 || courseNames.includes(colleges.includes("CCES") ? canonicalCourseTitle(course.code, course.name) : course.name)) &&
          (prefixes.length === 0 || prefixes.includes(prefix)) &&
          (numericCodes.length === 0 || numericCodes.includes(numeric)) &&
          passesConfiguration &&
          (levels.length === 0 || levels.includes(getCourseLevel(course.code))) &&
          (statuses.length === 0 || statuses.includes(course.status)) &&
          (instructors.length === 0 || instructors.includes(course.instructor)) &&
          (rooms.length === 0 || rooms.includes(course.room)) &&
          (timeSlots.length === 0 ||
            timeSlots.some(
              (timeSlot) =>
                (TIMES.indexOf(timeSlot) + 8) * 60 < course.endMinute &&
                (TIMES.indexOf(timeSlot) + 9) * 60 > course.startMinute
            )) &&
          (!query || `${course.id} ${course.code} ${course.code.split(" ")[0]} ${course.name} ${course.instructor} ${course.room}`.toLowerCase().includes(query))
        );
      }),
    [activeCcesCatalog, analysisCourses, campusTab, colleges, configuredCourses, configCategories, courseNames, departments, instructors, levels, numericCodes, prefixes, rooms, search, selectedCcesMajors, selectedElectiveCodes, statuses, timeSlots, types]
  );
  const conflictReportDepartmentOptions = useMemo(() => {
    if (conflictReportColleges.length === 0) {
      return Array.from(new Set(courses.map((course) => getCourseParts(course.code).prefix))).sort();
    }
    const options = new Set<string>();
    conflictReportColleges.forEach((college) => {
      if (college === "CCES") CCES_MAJORS.forEach((department) => options.add(department));
      else courses
        .filter((course) => courseBelongsToCollege(course.code, college, course.name))
        .forEach((course) => options.add(getCourseParts(course.code).prefix));
    });
    return [...options].sort();
  }, [conflictReportColleges, courses]);
  const conflictReportSource = useMemo(() => courses.filter((course) => {
    const prefix = getCourseParts(course.code).prefix;
    return (
      (conflictReportColleges.length === 0 || conflictReportColleges.some((college) => courseBelongsToCollege(course.code, college, course.name))) &&
      (conflictReportDepartments.length === 0 || conflictReportDepartments.includes(prefix)) &&
      (conflictReportGender === "All" || course.gender === conflictReportGender)
    );
  }), [conflictReportColleges, conflictReportDepartments, conflictReportGender, courses]);
  const reportScope = conflictReportSnapshot ?? [];
  const crossListedGroups = useMemo(() => findCrossListedGroups(conflictReportSource), [conflictReportSource]);
  const conflictReportRows = useMemo<ConflictReportPair[]>(() => {
    const courseIdentity = (course: Course) => [
      course.gender,
      normalizeCourseTitle(course.name),
      course.section,
      course.instructor,
      [...course.days].sort().join(","),
      course.startMinute,
      course.endMinute,
    ].join("|");
    const sectionCount = (course: Course) => reportScope.filter((item) =>
      item.gender === course.gender && normalizeCourseTitle(item.name) === normalizeCourseTitle(course.name)
    ).length;
    const pairs = new Map<string, { first: Course; second?: Course; types: Set<ConflictType> }>();

    reportScope.forEach((course) => {
      const handledTypes = new Set<ConflictType>();
      (course.conflictDetails ?? []).forEach((detail) => {
        const match = detail.match(/^([a-z]+):\s*(.*?)\s+\((.*?)\)\s+·\s+(.*?)\s+·\s+Section\s+(.+)$/i);
        if (!match) return;
        const type = match[1] as ConflictType;
        if (!includedConflictTypes.includes(type)) return;
        handledTypes.add(type);
        const [, , title, , instructor, section] = match;
        const second = reportScope.find((candidate) =>
          candidate !== course &&
          candidate.gender === course.gender &&
          candidate.section === section.trim() &&
          candidate.instructor === instructor.trim() &&
          normalizeCourseTitle(candidate.name) === normalizeCourseTitle(title)
        );
        if (!second) return;
        const identities = [courseIdentity(course), courseIdentity(second)].sort();
        const key = identities.join("::");
        const existing = pairs.get(key);
        if (existing) existing.types.add(type);
        else {
          const firstIsCourse = courseIdentity(course) === identities[0];
          pairs.set(key, {
            first: firstIsCourse ? course : second,
            second: firstIsCourse ? second : course,
            types: new Set([type]),
          });
        }
      });

      includedConflictTypes.forEach((type) => {
        if (!course.conflicts.includes(type) || handledTypes.has(type)) return;
        const key = `single::${courseIdentity(course)}`;
        const existing = pairs.get(key);
        if (existing) existing.types.add(type);
        else pairs.set(key, { first: course, types: new Set([type]) });
      });
    });

    const priority = (types: ConflictType[]) => {
      const order: ConflictType[] = ["course", "block", "prerequisite", "instructor", "room", "capacity"];
      return Math.min(...types.map((type) => order.indexOf(type)));
    };
    return [...pairs.entries()].map(([key, pair]) => {
      const severity: ConflictSeverity = pair.second && sectionCount(pair.first) === 1 && sectionCount(pair.second) === 1
        ? "Critical"
        : "Non-critical";
      return { key, first: pair.first, second: pair.second, types: [...pair.types], severity };
    })
      .filter((pair) => conflictSeverities.length === 0 || conflictSeverities.includes(pair.severity))
      .sort((a, b) => priority(a.types) - priority(b.types) || a.first.code.localeCompare(b.first.code) || a.first.section.localeCompare(b.first.section));
  }, [conflictSeverities, includedConflictTypes, reportScope]);
  const conflictCounts = useMemo(() => ({
    course: conflictReportRows.filter((pair) => pair.types.includes("course")).length,
    instructor: conflictReportRows.filter((pair) => pair.types.includes("instructor")).length,
    room: conflictReportRows.filter((pair) => pair.types.includes("room")).length,
    capacity: conflictReportRows.filter((pair) => pair.types.includes("capacity")).length,
    prerequisite: conflictReportRows.filter((pair) => pair.types.includes("prerequisite")).length,
    block: conflictReportRows.filter((pair) => pair.types.includes("block")).length,
  }), [conflictReportRows]);
  const displayedCourses = filteredCourses;
  const downloadConflictReport = (format: "csv" | "xlsx" | "docx" | "pdf") => {
    if (!conflictReportSnapshot) return;
    const rows: Array<Array<string | number>> = [
      ["Report Scope", `${conflictReportColleges.length ? conflictReportColleges.join(" / ") : "All colleges"}; ${conflictReportDepartments.length ? conflictReportDepartments.join(" / ") : "All departments"}; ${conflictReportGender === "All" ? "All genders" : conflictReportGender}; ${conflictSeverities.length ? conflictSeverities.join(" / ") : "All severities"}`],
      [],
      ["Status", "Severity", "Conflict Types", "Gender", "Course A", "Course A Title", "Section A", "Instructor A", "Course B", "Course B Title", "Section B", "Instructor B", "Days", "Time"],
      ...conflictReportRows.map((pair) => [
        "Unresolved",
        pair.severity,
        pair.types.join(" / "),
        pair.first.gender,
        pair.first.code,
        pair.first.name,
        pair.first.section,
        pair.first.instructor,
        pair.second?.code ?? "",
        pair.second?.name ?? "",
        pair.second?.section ?? "",
        pair.second?.instructor ?? "",
        pair.first.days.join(" / "),
        `${formatMinutes(pair.first.startMinute)} - ${formatMinutes(pair.first.endMinute)}`,
      ]),
    ];
    const filename = "Fall_2027_Complete_Course_Conflict_Report";
    if (format === "xlsx") {
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), "Conflict Report");
      XLSX.writeFileXLSX(workbook, `${filename}.xlsx`);
      return;
    }
    if (format === "pdf") {
      downloadBlob(createSimplePdf(rows.map((row) => row.join(" | "))), `${filename}.pdf`);
      return;
    }
    if (format === "docx") {
      downloadBlob(createDocxBlob(rows.map((row) => row.join(" | "))), `${filename}.docx`);
      return;
    }
    const escapeCsv = (value: string | number) => `"${String(value).replace(/"/g, "\"\"")}"`;
    downloadBlob(new Blob([rows.map((row) => row.map(escapeCsv).join(",")).join("\n")], { type: "text/csv;charset=utf-8" }), `${filename}.csv`);
  };
  // Exports use the semester that is currently loaded (the bundled sample schedule is term 202710).
  const exportTermCode = scheduleSemester || "202710";
  const createScheduleRows = (source: ScheduleCourse[], campus: Campus) =>
    source.filter((course) => course.gender === campus).map((course) => ({
      "TERM CODE": exportTermCode,
      CRN: course.id,
      "CAMP CODE": campus === "Female" ? "F1" : "M1",
      "COURSE CODE": course.code,
      "SEQUENCE NUMBER": course.section,
      "COURSE Title": course.name,
      MAX_ENRL: course.maxEnrollment,
      ENRL: course.enrolled,
      AVAIL: course.available,
      SESSION_CODE: course.session,
      ATIMING: `${String(Math.floor(course.startMinute / 60)).padStart(2, "0")}${String(course.startMinute % 60).padStart(2, "0")} - ${String(Math.floor(course.endMinute / 60)).padStart(2, "0")}${String(course.endMinute % 60).padStart(2, "0")}`,
      SAT: "",
      SUN: course.days.includes("Sunday") ? "U" : "",
      MON: course.days.includes("Monday") ? "M" : "",
      TUE: course.days.includes("Tuesday") ? "T" : "",
      WED: course.days.includes("Wednesday") ? "W" : "",
      THU: course.days.includes("Thursday") ? "R" : "",
      ROOM: course.room,
      Instructor: course.instructor,
    }));
  const exportCampusSchedule = (campus: Campus) => {
    const rows = createScheduleRows(courses, campus);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(rows), `${campus} Schedule`);
    XLSX.writeFileXLSX(workbook, `Course_${exportTermCode}_${campus === "Female" ? "F1" : "M1"}_updated.xlsx`);
  };
  const exportMergedSchedules = () => {
    const mergedCourses = mergeCrossListedCourses(courses);
    const workbook = XLSX.utils.book_new();
    (["Male", "Female"] as const).forEach((campus) => {
      XLSX.utils.book_append_sheet(
        workbook,
        XLSX.utils.json_to_sheet(createScheduleRows(mergedCourses, campus)),
        `${campus} Merged`
      );
    });
    XLSX.writeFileXLSX(workbook, `Course_${exportTermCode}_Merged_Schedules.xlsx`);
  };

  const slotCourses = (slot: number) =>
    displayedCourses.filter(
      (course) => (slot + 8) * 60 < course.endMinute && (slot + 9) * 60 > course.startMinute
    );
  const dayCourses = (day: string, slot: number) =>
    slotCourses(slot).filter((course) => course.days.includes(day as never));
  const toggleDay = (day: string) => {
    setVisibleDays((current) =>
      current.includes(day)
        ? current.filter((item) => item !== day)
        : DAYS.filter((item) => [...current, day].includes(item))
    );
  };

  // Exam Filtering logic
  const filteredExams = useMemo(() => {
    const q = examSearch.toLowerCase().trim();
    return exams.filter((e) => {
      if (examSemester !== "All semesters" && e.semester !== examSemester) return false;
      if (examCollege !== "All colleges" && e.college !== examCollege) return false;
      if (examDepartmentsSelected.length > 0 && !examDepartmentsSelected.includes(e.department)) return false;
      if (examGender !== "All" && e.gender !== examGender) return false;
      if (
        examInstructorsSelected.length > 0 &&
        !examInstructorsSelected.some((person) => [e.instructor, e.proctor1, e.proctor2].includes(person))
      ) return false;
      if (examHour !== "All hours" && e.hour !== examHour) return false;
      if (examRoom !== "All rooms" && e.room !== examRoom) return false;
      if (selectedExamDay !== "All days" && e.day !== selectedExamDay) return false;

      if (examLevel !== "All levels") {
        const num = Number(e.code.match(/\d/)?.[0]);
        const target = ["Freshman", "Sophomore", "Junior", "Senior"].indexOf(examLevel) + 1;
        if (num !== target) return false;
      }

      if (q) {
        const hay = `${e.code} ${e.name} ${e.instructor} ${e.room} ${e.proctor1} ${e.proctor2} ${e.crn}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [exams, examSemester, examCollege, examDepartmentsSelected, examLevel, examGender, examInstructorsSelected, examHour, examRoom, examSearch, selectedExamDay]);

  const toggleExamDay = (day: string) => {
    setVisibleExamDays((current) =>
      current.includes(day)
        ? current.filter((item) => item !== day)
        : [...current, day]
    );
  };

  const courseOptionPool = useMemo(
    () =>
      analysisCourses.filter(
        (course) =>
          (campusTab === "All" || course.gender === campusTab) &&
          (colleges.length === 0 || colleges.some((college) => courseBelongsToCollege(course.code, college, course.name))) &&
          (!colleges.includes("CCES") || isCcesCatalogCourse(course) || selectedElectiveCodes.has(course.code))
      ),
    [analysisCourses, campusTab, colleges, selectedElectiveCodes]
  );
  // The Department list itself always uses the full pool. Every other dropdown is narrowed
  // to the selected departments, then further to the selected prefixes / codes.
  const departmentScopedPool = useMemo(() => {
    if (departments.length === 0) return courseOptionPool;
    const ccesMode = colleges.includes("CCES") || departments.some((department) => CCES_MAJORS.includes(department as CcesMajor));
    return courseOptionPool.filter((course) => departmentMatchesCourse(course, departments, ccesMode));
  }, [courseOptionPool, departments, colleges]);
  const refinedPool = useMemo(
    () => departmentScopedPool.filter((course) => {
      const { prefix, numeric } = getCourseParts(course.code);
      return (prefixes.length === 0 || prefixes.includes(prefix)) &&
        (numericCodes.length === 0 || numericCodes.includes(numeric));
    }),
    [departmentScopedPool, prefixes, numericCodes]
  );
  const courseDepartments = useMemo(
    () => colleges.includes("CCES")
      ? [...CCES_MAJORS]
      : Array.from(new Set(courseOptionPool.map((course) => getCourseParts(course.code).prefix))).sort(),
    [colleges, courseOptionPool]
  );
  const coursePrefixes = useMemo(
    () => Array.from(new Set(departmentScopedPool.map((course) => getCourseParts(course.code).prefix))).sort(),
    [departmentScopedPool]
  );
  const courseNumericCodes = useMemo(
    () => Array.from(new Set(
      departmentScopedPool
        .filter((course) => prefixes.length === 0 || prefixes.includes(getCourseParts(course.code).prefix))
        .map((course) => getCourseParts(course.code).numeric)
        .filter(Boolean)
    )).sort((a, b) => a.localeCompare(b, undefined, { numeric: true })),
    [departmentScopedPool, prefixes]
  );
  const courseNameOptions = useMemo(() => Array.from(new Set(
    refinedPool.map((course) => colleges.includes("CCES")
      ? canonicalCourseTitle(course.code, course.name)
      : course.name)
  )).sort(), [colleges, refinedPool]);
  const configEnabled = colleges.includes("CCES") || selectedCcesMajors.length > 0;
  const configurableCourseRows = useMemo(
    () => activeCcesCatalog.filter(
      (item) =>
        selectedCcesMajors.length === 0 ||
        selectedCcesMajors.some((major) => item.majors.includes(major))
    ),
    [activeCcesCatalog, selectedCcesMajors]
  );
  const configurableCourseOptions = useMemo(
    () => {
      const options: ConfigurableCourseOption[] = [
        ...configurableCourseRows
          .filter((item) => !selectedElectiveCodes.has(item.code))
          .map((item) => ({ ...item, isElective: false })),
        ...selectedElectiveRows.map((item) => ({
          code: item.code,
          title: item.title,
          hours: 0,
          majors: [item.department] as readonly CcesMajor[],
          isElective: true,
        })),
      ];
      return Array.from(new Map(options.map((item) => [item.code, item])).values())
        .sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
    },
    [configurableCourseRows, selectedElectiveCodes, selectedElectiveRows]
  );
  const configurableCoreOptions = configurableCourseOptions.filter((item) => !item.isElective);
  const configurableElectiveOptions = configurableCourseOptions.filter((item) => item.isElective);
  const courseInstructors = useMemo<string[]>(() => {
    if (departments.length > 0 || prefixes.length > 0 || numericCodes.length > 0) {
      return Array.from(new Set(refinedPool.map((course) => course.instructor)))
        .filter((name) => !["", "Unassigned", "NAME NOT FOUND FOR PIDM:"].includes(name))
        .sort();
    }
    const selectedColleges = colleges.length ? colleges : Object.keys(collegeProfessors);
    return Array.from(new Set(selectedColleges.flatMap((college) =>
      collegeProfessors[college as keyof typeof collegeProfessors] ?? []
    ))).sort();
  }, [colleges, departments, prefixes, numericCodes, refinedPool]);
  const courseRooms = useMemo(
    () => Array.from(new Set(refinedPool.map((course) => course.room))).sort(),
    [refinedPool]
  );
  const courseLevels = useMemo(
    () =>
      ["Prep", "Freshman", "Sophomore", "Junior", "Senior"].filter((level) =>
        refinedPool.some((course) => getCourseLevel(course.code) === level)
      ),
    [refinedPool]
  );
  const courseStatuses = useMemo(
    () => ["Open", "Closed"].filter((option) => refinedPool.some((course) => course.status === option)),
    [refinedPool]
  );
  const availableTypes = useMemo(
    () => ["Lecture", "Lab"].filter((option) => refinedPool.some((course) => course.roomType === option)),
    [refinedPool]
  );
  const availableTimeSlots = useMemo(
    () =>
      TIMES.filter((_, index) =>
        refinedPool.some((course) => (index + 8) * 60 < course.endMinute && (index + 9) * 60 > course.startMinute)
      ),
    [refinedPool]
  );

  const recommendationCollegePool = useMemo(
    () => courses.filter((course) => recommendCollege === "All colleges" || course.college === recommendCollege),
    [courses, recommendCollege]
  );
  const recommendationDepartments = useMemo(
    () => [...new Set(recommendationCollegePool.map((course) => course.code.split(" ")[0]))].sort(),
    [recommendationCollegePool]
  );
  const recommendationDepartmentPool = useMemo(
    () => recommendationCollegePool.filter((course) => recommendDepartmentsSelected.length === 0 || recommendDepartmentsSelected.includes(course.code.split(" ")[0])),
    [recommendationCollegePool, recommendDepartmentsSelected]
  );
  const recommendationCourses = useMemo(
    () => [...new Set(recommendationDepartmentPool.map((course) => `${course.code} · ${course.name}`))].sort(),
    [recommendationDepartmentPool]
  );
  const recommendationCourseCode = recommendCourse === "Select a course" ? "" : recommendCourse.split(" · ")[0];
  const recommendationCourseRecords = useMemo(
    () => recommendationDepartmentPool.filter((course) => course.code === recommendationCourseCode),
    [recommendationDepartmentPool, recommendationCourseCode]
  );
  const recommendationInstructors = useMemo(() => {
    const selectedColleges = recommendCollege === "All colleges"
      ? Object.keys(collegeProfessors)
      : [recommendCollege];
    return [...new Set(selectedColleges.flatMap((college) =>
      collegeProfessors[college as keyof typeof collegeProfessors] ?? []
    ))].sort();
  }, [recommendCollege]);
  const sectionRecommendations = useMemo<SectionRecommendation[]>(() => {
    const templates = recommendationCourseRecords.filter((course) =>
      (recommendCampus === "All campuses" || course.gender === recommendCampus) &&
      course.roomType === recommendType
    );
    if (!templates.length) return [];

    const campuses = [...new Set(templates.map((course) => course.gender))];
    const instructors = recommendInstructor === "All instructors"
      ? [...new Set(templates.map((course) => course.instructor))]
      : [recommendInstructor];
    const patterns = [...new Map(
      courses
        .filter((course) => campuses.includes(course.gender) && course.roomType === recommendType)
        .flatMap((course) => course.days.map((day) => [`${day}:${course.startMinute}:${course.endMinute}`, { day, startMinute: course.startMinute, endMinute: course.endMinute }]))
    ).values()];
    const recommendations: SectionRecommendation[] = [];
    // Prefer meeting slots whose length fits the course's credit hours (e.g. 3 credits -> 50 or 75 minutes).
    const credits = creditHoursForCode(recommendationCourseCode);
    const fitsCredits = (pattern: { startMinute: number; endMinute: number }) =>
      credits === null || [1, 2, 3].some((meetings) => Math.abs(pattern.endMinute - pattern.startMinute - (credits * 50) / meetings) <= 15);
    const creditPatterns = patterns.filter(fitsCredits);
    const activePatterns = creditPatterns.length ? creditPatterns : patterns;

    campuses.forEach((campus) => {
      const rooms = [...new Set(courses.filter((course) => course.gender === campus && course.roomType === recommendType && course.room !== "-").map((course) => course.room))]
        .map((room) => ({
          room,
          capacity: Math.max(...courses.filter((course) => course.gender === campus && course.room === room).map((course) => course.maxEnrollment), 0),
        }))
        .filter((room) => room.capacity > 0);

      activePatterns.forEach((pattern) => {
        rooms.forEach(({ room, capacity }) => {
          instructors.forEach((instructor) => {
            const overlaps = courses.some((course) =>
              course.gender === campus &&
              course.days.includes(pattern.day) &&
              pattern.startMinute < course.endMinute &&
              pattern.endMinute > course.startMinute &&
              (course.room === room || course.instructor === instructor)
            );
            if (overlaps) return;
            const template = templates.find((course) => course.gender === campus && course.instructor === instructor) ?? templates[0];
            const targetCapacity = Math.max(template.maxEnrollment, template.enrolled);
            const instructorLoad = courses.filter((course) => course.instructor === instructor).length;
            recommendations.push({
              course: template,
              campus,
              instructor,
              room,
              roomCapacity: capacity,
              day: pattern.day,
              startMinute: pattern.startMinute,
              endMinute: pattern.endMinute,
              score: Math.abs(capacity - targetCapacity) + instructorLoad,
            });
          });
        });
      });
    });

    return recommendations.sort((a, b) => a.score - b.score || a.startMinute - b.startMinute).slice(0, 5);
  }, [courses, recommendCampus, recommendInstructor, recommendType, recommendationCourseCode, recommendationCourseRecords]);

  const clearAddedSections = () => {
    if (!window.confirm(`Remove ${addedSections.length} added section(s) from this semester?`)) return;
    const removed = new Set(addedSections.map((section) => section.id));
    writeAddedSections(scheduleSemester, []);
    setAddedSections([]);
    setCourses((current) => recalculateConflicts(current.filter((course) => !removed.has(course.id)), "F", { blockRules: editableBlockRules, prerequisiteRules: editablePrerequisiteRules }));
  };

  const createRecommendedSection = () => {
    const recommendation = sectionRecommendations[selectedRecommendation];
    if (!recommendation) return;
    const currentNumbers = courses
      .filter((course) => course.code === recommendation.course.code && course.gender === recommendation.campus)
      .map((course) => Number(course.section))
      .filter(Number.isFinite);
    const nextSection = String(currentNumbers.length ? Math.max(...currentNumbers) + 1 : recommendation.campus === "Female" ? 201 : 101);
    const capacity = Math.max(recommendation.course.maxEnrollment, Math.min(recommendation.roomCapacity, 40));
    // Give the section its full weekly contact time (credit hours x 50 min) on days where the room and instructor are free.
    const credits = creditHoursForCode(recommendation.course.code);
    const meetings = credits === null ? 1 : meetingsPerWeek(credits, recommendation.endMinute - recommendation.startMinute);
    const dayIsFree = (day: string) => !courses.some((course) =>
      course.gender === recommendation.campus &&
      course.days.includes(day as never) &&
      recommendation.startMinute < course.endMinute &&
      recommendation.endMinute > course.startMinute &&
      (course.room === recommendation.room || course.instructor === recommendation.instructor)
    );
    const dayGroup = meetings > 1
      ? MEETING_DAY_GROUPS.find((group) => group.length === meetings && group.includes(recommendation.day) && group.every(dayIsFree))
      : undefined;
    const sectionDays = dayGroup ?? [recommendation.day];
    const newCourse: ScheduleCourse = {
      ...recommendation.course,
      id: `NEW-${Date.now()}`,
      section: nextSection,
      instructor: recommendation.instructor,
      room: recommendation.room,
      gender: recommendation.campus,
      days: sectionDays,
      startMinute: recommendation.startMinute,
      endMinute: recommendation.endMinute,
      maxEnrollment: capacity,
      enrolled: 0,
      available: capacity,
      status: "Open",
      conflicts: [],
    };
    setCourses((current) => recalculateConflicts([...current, newCourse], "F", { blockRules: editableBlockRules, prerequisiteRules: editablePrerequisiteRules }));
    const nextAdded = [...addedSections, newCourse];
    setAddedSections(nextAdded);
    writeAddedSections(scheduleSemester, nextAdded);
    setCourseWorkspaceView("schedule");
  };

  const examOptionPool = useMemo(
    () =>
      exams.filter(
        (exam) =>
          (examGender === "All" || exam.gender === examGender) &&
          (examCollege === "All colleges" || exam.college === examCollege)
      ),
    [examCollege, examGender, exams]
  );
  const examDepartments = useMemo(
    () => Array.from(new Set(examOptionPool.map((e) => e.department))).sort(),
    [examOptionPool]
  );
  const examInstructors = useMemo(
    () =>
      Array.from(
        new Set(examOptionPool.flatMap((e) => [e.instructor, e.proctor1, e.proctor2]).filter(Boolean))
      ).sort(),
    [examOptionPool]
  );
  const examRooms = useMemo(
    () => Array.from(new Set(examOptionPool.map((e) => e.room).filter(Boolean))).sort(),
    [examOptionPool]
  );

  useEffect(() => {
    setDepartments((current) => keepValidSelections(current, courseDepartments));
    setInstructors((current) => keepValidSelections(current, courseInstructors));
    setRooms((current) => keepValidSelections(current, courseRooms));
    setLevels((current) => keepValidSelections(current, courseLevels));
    setStatuses((current) => {
      const validStatuses = current.filter((item) => courseStatuses.includes(item));
      const next = validStatuses.length > 0 ? validStatuses : courseStatuses;
      return next.length === current.length && next.every((item, index) => item === current[index])
        ? current
        : next;
    });
    setTypes((current) => {
      const validTypes = current.filter((option) => availableTypes.includes(option));
      const next = validTypes.length > 0 ? validTypes : availableTypes;
      return next.length === current.length && next.every((item, index) => item === current[index])
        ? current
        : next;
    });
    setTimeSlots((current) => keepValidSelections(current, availableTimeSlots));
    setPrefixes((current) => keepValidSelections(current, coursePrefixes));
    setNumericCodes((current) => keepValidSelections(current, courseNumericCodes));
    setCourseNames((current) => keepValidSelections(current, courseNameOptions));
  }, [
    availableTimeSlots,
    availableTypes,
    courseDepartments,
    courseInstructors,
    courseLevels,
    courseNameOptions,
    courseNumericCodes,
    coursePrefixes,
    courseRooms,
    courseStatuses,
  ]);
  const activeCourseFilterCount =
    (colleges.length ? 1 : 0) +
    (departments.length ? 1 : 0) +
    (levels.length ? 1 : 0) +
    (types.length < availableTypes.length ? 1 : 0) +
    (statuses.length < courseStatuses.length ? 1 : 0) +
    (instructors.length ? 1 : 0) +
    (timeSlots.length ? 1 : 0) +
    (rooms.length ? 1 : 0) +
    (courseNames.length ? 1 : 0) +
    (prefixes.length ? 1 : 0) +
    (numericCodes.length ? 1 : 0) +
    (visibleDays.length < DAYS.length ? 1 : 0);

  useEffect(() => {
    setExamDepartmentsSelected((current) => current.filter((item) => examDepartments.includes(item)));
    setExamInstructorsSelected((current) => current.filter((item) => examInstructors.includes(item)));
    if (examRoom !== "All rooms" && !examRooms.includes(examRoom)) setExamRoom("All rooms");
  }, [examDepartments, examInstructors, examRoom, examRooms]);

  return (
    <div className={`app-shell theme-${theme}`}>
      <header className="topbar">
        <div className="brand">
          <span className="brand-mark">
            <span></span>
            <span></span>
            <span></span>
          </span>
          <span className="brand-copy">
            <strong>Schedule Intelligence</strong>
            <small>University Academic Data Warehouse</small>
          </span>
        </div>
        <div className="topbar-actions">
          <span className="live-indicator">
            <i></i> Live schedule system
          </span>
          <Button variant="secondary" onClick={() => setTheme(theme === "light" ? "dark" : "light")}>
            <Icon name={theme === "light" ? "moon" : "sun"} />
            {theme === "light" ? "Dark mode" : "Light mode"}
          </Button>
        </div>
      </header>

      <main>
        {/* Primary workspace navigation */}
        <nav className="main-nav-tabs" role="tablist" aria-label="Schedule Views">
          <button
            className={`main-nav-tab ${activeTab === "courses" ? "main-nav-tab--active" : ""}`}
            onClick={() => setActiveTab("courses")}
            role="tab"
            aria-selected={activeTab === "courses"}
          >
            <Icon name="calendar" size={16} />
            <span>Course Schedule</span>
            <b>{scheduleViewCourses.length} sections</b>
          </button>
          <button
            className={`main-nav-tab ${activeTab === "grades" ? "main-nav-tab--active" : ""}`}
            onClick={() => setActiveTab("grades")}
            role="tab"
            aria-selected={activeTab === "grades"}
          >
            <Icon name="chart" size={16} />
            <span>Grade Analysis</span>
            <b>46 courses</b>
          </button>
          <button
            className={`main-nav-tab ${activeTab === "exams" ? "main-nav-tab--active" : ""}`}
            onClick={() => setActiveTab("exams")}
            role="tab"
            aria-selected={activeTab === "exams"}
          >
            <Icon name="fileText" size={16} />
            <span>Exam Schedule</span>
            <b>{exams.length} exams</b>
          </button>
        </nav>
        {activeTab === "courses" && (
          <nav className="course-workspace-tabs" role="tablist" aria-label="Course schedule tools">
            <button className={courseWorkspaceView === "schedule" ? "active" : ""} onClick={() => setCourseWorkspaceView("schedule")}><Icon name="calendar" size={15} /> Schedule</button>
            <button className={courseWorkspaceView === "conflicts" ? "active" : ""} onClick={() => { setConflictReportSnapshot(null); setCourseWorkspaceView("conflicts"); }}><Icon name="fileText" size={15} /> Conflict Report</button>
            <button className={courseWorkspaceView === "add" ? "active" : ""} onClick={() => setCourseWorkspaceView("add")}><Icon name="plus" size={15} /> Add Section</button>
          </nav>
        )}

        {activeTab === "courses" ? (
          <div className={courseWorkspaceView === "schedule" ? "" : "is-hidden"}>
            <section className="page-intro">
              <div>
                <div className="eyebrow">
                  <Icon name="calendar" size={14} /> Academic timetable
                </div>
                <h1>Weekly course schedule</h1>
                <p>Review campus-wide utilization, identify conflicts, and inspect section details.</p>
              </div>
              <div className="semester-block">
                <span>Viewing semester</span>
                <select
                  aria-label="Schedule semester"
                  value={scheduleSemester}
                  onChange={(event) => selectScheduleSemester(event.target.value)}
                  style={{ padding: "9px 12px", borderRadius: 8, minWidth: 155 }}
                >
                  {!scheduleSemester && <option value="">Sample schedule (not imported)</option>}
                  {scheduleSemesters.map(({ semester }) => <option key={semester} value={semester}>{semester}</option>)}
                </select>
              </div>
            </section>

            <section className="workspace-card import-strip">
              <div className="import-copy">
                <span className="step-number">✓</span>
                <div>
                  <strong>{scheduleSemester ? `Semester ${scheduleSemester} schedules` : "Sample schedule (not stored)"}</strong>
                  <small>
                    {currentMeta.femaleSections} female and {currentMeta.maleSections} male scheduled sections.
                    Combined or separate campus files are supported. Existing data requires confirmation.
                  </small>
                </div>
              </div>
              {scheduleLoadError && <p role="alert" style={{ color: "#b45309", margin: "6px 0" }}>Schedule storage: {scheduleLoadError}</p>}
              <div className="import-actions">
                <FileImport label="Import schedule" onImport={handleImport} />
                <button className="import-button export-schedule-button" disabled={!scheduleSemester} onClick={() => { deleteScheduleSemester().catch((error) => setScheduleLoadError(error instanceof Error ? error.message : "Unable to delete semester")); }}><span className="import-icon"><Icon name="fileText" size={15} /></span><span><strong>Delete semester</strong><small>{scheduleSemester ? `Remove saved ${scheduleSemester}` : "Nothing saved"}</small></span></button>
                <button className="import-button export-schedule-button" disabled={!userAddedSections} onClick={clearAddedSections}><span className="import-icon"><Icon name="fileText" size={15} /></span><span><strong>Clear added sections</strong><small>{userAddedSections ? `${userAddedSections} saved in this browser` : "No added sections"}</small></span></button>
                <button className="import-button export-schedule-button" disabled={!userAddedSections} onClick={() => exportCampusSchedule("Male")}><span className="import-icon"><Icon name="fileText" size={15} /></span><span><strong>Export male schedule</strong><small>{userAddedSections ? "Includes user-added sections" : "Add a section to enable"}</small></span></button>
                <button className="import-button export-schedule-button" disabled={!userAddedSections} onClick={() => exportCampusSchedule("Female")}><span className="import-icon"><Icon name="fileText" size={15} /></span><span><strong>Export female schedule</strong><small>{userAddedSections ? "Includes user-added sections" : "Add a section to enable"}</small></span></button>
                <button className="import-button export-schedule-button" onClick={exportMergedSchedules}><span className="import-icon"><Icon name="fileText" size={15} /></span><span><strong>Export merged schedules</strong><small>Male and female merged sheets</small></span></button>
              </div>
            </section>

            <section className="stats-grid">
              <StatCard value={currentMeta.totalSections.toLocaleString()} label="Scheduled sections" detail="Excel data" />
              <StatCard value={currentMeta.enrollment.toLocaleString()} label="Total enrollment" detail={`${currentMeta.rooms} rooms`} />
              <StatCard value={currentMeta.openSections.toLocaleString()} label="Open sections" detail={`${currentMeta.closedSections} closed`} />
              <StatCard
                value={currentMeta.conflictSections.toLocaleString()}
                label="Sections with conflicts"
                detail={`${currentMeta.capacityIssues} capacity`}
                tone="warning"
              />
            </section>

            <section className="workspace-card schedule-card">
              <div className="schedule-toolbar">
                <div className="toolbar-title">
                  <h2>Schedule overview</h2>
                  <span>
                    {filteredCourses.length} sections · {timeSlots.length || TIMES.length} time slots · 08:00–23:59
                  </span>
                </div>
                <div className="toolbar-actions">
                  <label className="search-control">
                    <Icon name="search" size={17} />
                    <input
                      value={search}
                      onChange={(event) => setSearch(event.target.value)}
                      placeholder="Search CRN, course code, prefix, or name…"
                    />
                  </label>
                  <Button
                    variant={showFilters ? "primary" : "secondary"}
                    onClick={() => setShowFilters(!showFilters)}
                  >
                    Filters{" "}
                    {activeCourseFilterCount > 0 ? <b className="filter-count">{activeCourseFilterCount}</b> : null}
                  </Button>
                  <Button
                    variant="secondary"
                    disabled={!configEnabled}
                    onClick={() => setShowCourseConfig(true)}
                  >
                    Configure
                  </Button>
                </div>
              </div>

              <div className={`schedule-body ${showFilters ? "schedule-body--filtered" : ""}`}>
                {showFilters && (
                  <aside className="filters" aria-label="Schedule filters">
                    <SearchableMultiFilter
                      label="College"
                      values={colleges}
                      options={Object.keys(collegeNames)}
                      emptyLabel="All colleges"
                      onChange={(values) => {
                        setColleges(values);
                        setDepartments([]);
                        setCourseNames([]);
                        setPrefixes([]);
                        setNumericCodes([]);
                        setConfiguredCourses(Array.from(new Set(activeCcesCatalog.map((item) => item.code))));
                        setConfigCategories({ MATH: true, GEIT: true, Electives: true });
                      }}
                    />
                    <SearchableMultiFilter
                      label="Department"
                      values={departments}
                      options={courseDepartments}
                      emptyLabel="All departments"
                      onChange={(values) => {
                        setDepartments(values);
                        const selectedMajorValues = values.filter((value): value is CcesMajor => CCES_MAJORS.includes(value as CcesMajor));
                        setConfiguredCourses(Array.from(new Set([
                          ...activeCcesCatalog
                            .filter((item) => selectedMajorValues.length === 0 || selectedMajorValues.some((major) => item.majors.includes(major)))
                            .map((item) => item.code),
                          ...electiveCourseCatalog
                            .filter((item) => selectedMajorValues.includes(item.department))
                            .map((item) => item.code),
                        ])));
                        setConfigCategories({ MATH: true, GEIT: true, Electives: true });
                      }}
                    />
                    <fieldset className="day-filter">
                      <legend>Days</legend>
                      <div>
                        {DAYS.map((day) => (
                          <label key={day} title={day}>
                            <input
                              type="checkbox"
                              checked={visibleDays.includes(day)}
                              onChange={() => toggleDay(day)}
                            />
                            <span>{DAY_LABELS[day]}</span>
                          </label>
                        ))}
                      </div>
                    </fieldset>
                    <SearchableMultiFilter
                      label="Course name"
                      values={courseNames}
                      options={courseNameOptions}
                      emptyLabel="All course names"
                      onChange={setCourseNames}
                    />
                    <fieldset className="prefix-code-filter">
                      <legend>Prefix and code</legend>
                      <div>
                        <SearchableMultiFilter
                          label="Prefix"
                          values={prefixes}
                          options={coursePrefixes}
                          emptyLabel="All"
                          onChange={(values) => {
                            setPrefixes(values);
                            const validCodes = Array.from(new Set(
                              departmentScopedPool
                                .filter((course) => values.length === 0 || values.includes(getCourseParts(course.code).prefix))
                                .map((course) => getCourseParts(course.code).numeric)
                                .filter(Boolean)
                            ));
                            setNumericCodes((current) => keepValidSelections(current, validCodes));
                          }}
                        />
                        <SearchableMultiFilter
                          label="Code"
                          values={numericCodes}
                          options={courseNumericCodes}
                          emptyLabel="All"
                          onChange={setNumericCodes}
                        />
                      </div>
                    </fieldset>
                    <SearchableMultiFilter
                      label="Course level"
                      values={levels}
                      options={courseLevels}
                      emptyLabel="All levels"
                      onChange={setLevels}
                    />
                    <CheckboxFilter label="Type" values={types} options={availableTypes} onChange={setTypes} />
                    <CheckboxFilter label="Status" values={statuses} options={courseStatuses} onChange={setStatuses} />
                    <SearchableMultiFilter
                      label="Instructor"
                      values={instructors}
                      options={courseInstructors}
                      emptyLabel="All instructors"
                      colorSelections
                      onChange={setInstructors}
                    />
                    <MultiSelect label="Time slots" values={timeSlots} options={availableTimeSlots} onChange={setTimeSlots} />
                    <SearchableMultiFilter
                      label="Room number"
                      values={rooms}
                      options={courseRooms}
                      emptyLabel="All rooms"
                      onChange={setRooms}
                    />
                    <button
                      className="reset-button"
                      onClick={() => {
                        setColleges(["CCES"]);
                        setDepartments([]);
                        setInstructors([]);
                        setLevels([]);
                        setRooms([]);
                        setStatuses(["Open", "Closed"]);
                        setTimeSlots([]);
                        setTypes(["Lecture", "Lab"]);
                        setCourseNames([]);
                        setPrefixes([]);
                        setNumericCodes([]);
                        setVisibleDays(DAYS);
                        setSearch("");
                      }}
                    >
                      Reset all
                    </button>
                  </aside>
                )}

                <div className="schedule-main">
                  <div className="campus-tabs" role="tablist" aria-label="Campus schedule">
                {(["All", "Female", "Male"] as const).map((campus) => {
                  const count = campus === "All" ? scheduleViewCourses.length : scheduleViewCourses.filter((course) => course.gender === campus).length;
                  return (
                    <button
                      key={campus}
                      role="tab"
                      aria-selected={campusTab === campus}
                      className={campusTab === campus ? "campus-tab campus-tab--active" : "campus-tab"}
                      onClick={() => setCampusTab(campus)}
                    >
                      <span>{campus === "All" ? "All Campuses" : `${campus} campus`}</span>
                      <b>{count}</b>
                    </button>
                  );
                })}
                  </div>

                  <div className="schedule-meta">
                <div className="legend">
                  {instructors.length > 1
                    ? instructors.map((instructor, index) => (
                      <span key={instructor}>
                        <i className={`legend-dot instructor-color-dot instructor-track-${index % 12}`}></i>
                        {instructor}
                      </span>
                    ))
                    : colleges.length === 1 && colleges[0] === "CCES"
                    ? CCES_PREFIX_LEGEND.map((item) => (
                      <span key={item.prefix}>
                        <i className={`legend-dot prefix-${item.prefix.toLowerCase()}`}></i>
                        {item.label}
                      </span>
                    ))
                    : (Object.keys(collegeNames) as College[]).map((key) => (
                      <span key={key}>
                        <i className={`legend-dot college-${key.toLowerCase()}`}></i>
                        {key}
                      </span>
                    ))}
                </div>
                <label className="conflict-toggle">
                  <input
                    type="checkbox"
                    checked={showConflicts}
                    onChange={(event) => setShowConflicts(event.target.checked)}
                  />
                  <span className="toggle-track">
                    <i></i>
                  </span>
                  Highlight conflicts
                  <b>{filteredCourses.filter((course) => course.conflicts.length > 0).length}</b>
                </label>
                <label className="conflict-toggle">
                  <input type="checkbox" checked={mergeCrossListed} onChange={(event) => {
                    const turningOn = event.target.checked;
                    // Carry the prefix / code filters across: a selected original code also selects its merged code (and back).
                    const carry = (selected: string[], pick: "prefix" | "numeric") => {
                      if (!selected.length) return selected;
                      const next = new Set(selected);
                      courses.forEach((course) => {
                        const original = getCourseParts(course.code)[pick];
                        const merged = getCourseParts(canonicalScheduleCode(course.code, course.name, course.semester))[pick];
                        if (turningOn && selected.includes(original)) next.add(merged);
                        if (!turningOn && selected.includes(merged)) next.add(original);
                      });
                      return [...next];
                    };
                    setPrefixes((current) => carry(current, "prefix"));
                    setNumericCodes((current) => carry(current, "numeric"));
                    setMergeCrossListed(turningOn);
                  }} />
                  <span className="toggle-track"><i></i></span>
                  Merge cross-listed
                  <b>{crossListedMergeCount}</b>
                </label>
                  </div>

                  <div className="table-scroll">
                    <div className={`schedule-table days-${Math.max(visibleDays.length, 1)}`}>
                  <div className="table-header">
                    <div className="table-head table-time">Time</div>
                    {visibleDays.map((day) => (
                      <div className="table-head table-day" key={day}>
                        <strong>{day}</strong>
                        <span>Fall 2027</span>
                      </div>
                    ))}
                    {visibleDays.length === 0 && (
                      <div className="table-head table-day">
                        <strong>No days selected</strong>
                        <span>Use the Days filter to choose</span>
                      </div>
                    )}
                  </div>

                  {TIMES.map((time, slot) => {
                    if (timeSlots.length > 0 && !timeSlots.includes(time)) return null;
                    return (
                      <div className="table-row" key={time}>
                        <div className="time-cell">
                          <strong>{time.split(" – ")[0]}</strong>
                          <span>to {time.split(" – ")[1]}</span>
                        </div>
                        {visibleDays.map((day) => (
                          <div className="day-cell" key={day}>
                            {dayCourses(day, slot).map((course, courseIndex) => (
                              <CourseCard
                                key={`${course.id}-${day}-${course.startMinute}-${course.endMinute}-${course.room}-${course.instructor}-${courseIndex}`}
                                course={course}
                                showConflicts={showConflicts}
                                colorByCcesPrefix={colleges.length === 1 && colleges[0] === "CCES"}
                                instructorTrack={
                                  instructors.length > 1 && instructors.includes(course.instructor)
                                    ? instructors.indexOf(course.instructor)
                                    : undefined
                                }
                                onSelect={setSelectedCourse}
                              />
                            ))}
                          </div>
                        ))}
                        {visibleDays.length === 0 && <div className="day-cell day-cell--empty">Select days in Filters</div>}
                      </div>
                    );
                  })}
                    </div>
                  </div>
                </div>
              </div>
            </section>
          </div>
        ) : activeTab === "grades" ? (
          <GradeAnalysis />
        ) : (
          /* ========================================================= */
          /* EXAM SCHEDULE VIEW                                        */
          /* ========================================================= */
          <>
            <section className="page-intro">
              <div>
                <div className="eyebrow">
                  <Icon name="fileText" size={14} /> Exam Schedule Visualization & Conflict Analysis
                </div>
                <h1>Weekly Final Exam & Proctoring Schedule</h1>
                <p>
                  Comprehensive final exam timetable. Each exam is indicated with color-coded college dots
                  (Pink: COAD, Green: CSHS, Blue: CCES, Yellow: COBA, Orange: COE, Purple: COL) with automated conflict detection.
                </p>
              </div>
              <div className="semester-block">
                <span>Finalized Schedule</span>
                <button>
                  {examSemester} <Icon name="chevron" size={15} />
                </button>
              </div>
            </section>

            {/* Exam Conflict summary callout if conflicts detected */}
            {exams.some((e) => e.conflicts.length > 0) && (
              <section className="exam-conflict-banner">
                <div className="exam-conflict-banner__head">
                  <strong>
                    <Icon name="warningTriangle" size={18} />
                    <span>Exam Scheduling & Proctoring Conflicts Detected ({examMeta.withConflicts} exams affected)</span>
                  </strong>
                  <span className="text-xs font-semibold text-rose-700">Strict constraint violation rules active</span>
                </div>
                <div className="exam-conflict-list">
                  <div className="exam-conflict-chip">
                    <Icon name="warningTriangle" size={14} />
                    <div>
                      <strong>Room double-booking constraint</strong>
                      A room cannot host two exams at the same time.
                    </div>
                  </div>
                  <div className="exam-conflict-chip">
                    <Icon name="warningTriangle" size={14} />
                    <div>
                      <strong>Proctor concurrent overlap</strong>
                      An instructor/proctor cannot be assigned to two exams at the same time.
                    </div>
                  </div>
                  <div className="exam-conflict-chip">
                    <Icon name="warningTriangle" size={14} />
                    <div>
                      <strong>Proctor daily ceiling (&gt;2 exams)</strong>
                      An instructor can proctor a maximum of two exams per day.
                    </div>
                  </div>
                  <div className="exam-conflict-chip">
                    <Icon name="warningTriangle" size={14} />
                    <div>
                      <strong>Student cohort overload (&gt;2 exams/day)</strong>
                      Students should not have more than two exams on the same day.
                    </div>
                  </div>
                  <div className="exam-conflict-chip">
                    <Icon name="warningTriangle" size={14} />
                    <div>
                      <strong>Dual proctor requirement (&gt;20 students)</strong>
                      Exams with more than 20 students need at least two proctors.
                    </div>
                  </div>
                  <div className="exam-conflict-chip">
                    <Icon name="warningTriangle" size={14} />
                    <div>
                      <strong>Campus gender policy</strong>
                      Female instructors can only proctor exams on the female campus.
                    </div>
                  </div>
                </div>
              </section>
            )}

            <section className="stats-grid">
              <StatCard value={examMeta.total.toLocaleString()} label="Total Scheduled Exams" detail={`${examMeta.totalStudents.toLocaleString()} students`} />
              <StatCard value={examMeta.uniqueRooms.toLocaleString()} label="Assigned Exam Rooms" detail="CCES, GZONE, CORE, COBA" />
              <StatCard value={`${examMeta.femaleCount} F / ${examMeta.maleCount} M`} label="Campus Distribution" detail="Section 2xx / 1xx" />
              <StatCard
                value={examMeta.withConflicts.toLocaleString()}
                label="Exams with Rule Warnings"
                detail="Proctoring & room checks"
                tone={examMeta.withConflicts > 0 ? "warning" : undefined}
              />
            </section>

            <section className="workspace-card schedule-card">
              <div className="schedule-toolbar">
                <div className="toolbar-title">
                  <h2>Weekly Exam Timetable</h2>
                  <span>
                    {filteredExams.length} matching exams · 4 exam sessions daily (9:00AM, 12:00PM, 3:00PM, 6:00PM)
                  </span>
                </div>
                <div className="toolbar-actions">
                  <label className="search-control">
                    <Icon name="search" size={17} />
                    <input
                      value={examSearch}
                      onChange={(e) => setExamSearch(e.target.value)}
                      placeholder="Search exam code, name, instructor, proctor, room…"
                    />
                  </label>
                  <div className="column-picker">
                    <Button variant="secondary" onClick={() => setShowExamColumnPicker(!showExamColumnPicker)}>
                      <Icon name="calendar" size={15} /> Columns <b className="filter-count">{visibleExamDays.length}</b>
                    </Button>
                    {showExamColumnPicker && (
                      <div className="column-menu">
                        <div className="column-menu__head">
                          <strong>Visible exam days</strong>
                          <button onClick={() => setVisibleExamDays([...EXAM_DAYS])}>Show all</button>
                        </div>
                        {EXAM_DAYS.map((day) => (
                          <label key={day}>
                            <input
                              type="checkbox"
                              checked={visibleExamDays.includes(day)}
                              onChange={() => toggleExamDay(day)}
                            />
                            <span>{day}</span>
                          </label>
                        ))}
                        {visibleExamDays.length === 0 && <small>Select at least one day to display.</small>}
                      </div>
                    )}
                  </div>
                  <Button
                    variant={examHighlightConflicts ? "primary" : "secondary"}
                    onClick={() => setExamHighlightConflicts(!examHighlightConflicts)}
                  >
                    <Icon name="warningTriangle" size={14} />
                    <span>Highlight Conflicts ({filteredExams.filter((e) => e.conflicts.length > 0).length})</span>
                  </Button>
                </div>
              </div>

              {/* Comprehensive Exam Filters */}
              <div className="filters">
                <FilterSelect
                  label="Semester"
                  value={examSemester}
                  options={["All semesters", ...EXAM_SEMESTERS]}
                  onChange={setExamSemester}
                />
                <FilterSelect
                  label="College"
                  value={examCollege}
                  options={["All colleges", ...Object.keys(collegeNames)]}
                  onChange={setExamCollege}
                />
                <SearchableMultiFilter
                  label="Department"
                  values={examDepartmentsSelected}
                  options={examDepartments}
                  emptyLabel="All departments"
                  onChange={setExamDepartmentsSelected}
                />
                <FilterSelect
                  label="Course Level"
                  value={examLevel}
                  options={["All levels", "Freshman", "Sophomore", "Junior", "Senior"]}
                  onChange={setExamLevel}
                />
                <FilterSelect
                  label="Time Slot (Hour)"
                  value={examHour}
                  options={["All hours", ...EXAM_HOURS]}
                  onChange={setExamHour}
                />
                <SearchableMultiFilter
                  label="Instructor / Proctor"
                  values={examInstructorsSelected}
                  options={examInstructors}
                  emptyLabel="All instructors"
                  colorSelections
                  onChange={setExamInstructorsSelected}
                />
                <FilterSelect
                  label="Room Number"
                  value={examRoom}
                  options={["All rooms", ...examRooms]}
                  onChange={setExamRoom}
                />
                <button
                  className="reset-button"
                  onClick={() => {
                    setExamSemester("Spring 2026");
                    setExamCollege("All colleges");
                    setExamDepartmentsSelected([]);
                    setExamLevel("All levels");
                    setExamGender("All");
                    setExamHour("All hours");
                    setExamInstructorsSelected([]);
                    setExamRoom("All rooms");
                    setExamSearch("");
                    setSelectedExamDay("All days");
                  }}
                >
                  Reset Exam Filters
                </button>
              </div>

              {/* Campus Tabs: Female, Male, All campuses */}
              <div className="campus-tabs" role="tablist" aria-label="Exam Campus schedule">
                {(["All", "Female", "Male"] as const).map((campus) => {
                  const count = campus === "All" ? exams.length : exams.filter((e) => e.gender === campus).length;
                  return (
                    <button
                      key={campus}
                      role="tab"
                      aria-selected={examGender === campus}
                      className={examGender === campus ? "campus-tab campus-tab--active" : "campus-tab"}
                      onClick={() => setExamGender(campus)}
                    >
                      <span>{campus === "All" ? "All Campuses" : `${campus} campus`}</span>
                      <b>{count}</b>
                    </button>
                  );
                })}
              </div>

              {/* Quick Day Selector Pills */}
              <div className="day-pills-bar">
                <span className="day-pills-label">Exam Day:</span>
                <button
                  className={`day-pill-btn ${selectedExamDay === "All days" ? "day-pill-btn--active" : ""}`}
                  onClick={() => setSelectedExamDay("All days")}
                >
                  All days <b>{exams.length}</b>
                </button>
                {EXAM_DAYS.map((day) => {
                  const dayCount = exams.filter((e) => e.day === day).length;
                  const isSelected = selectedExamDay === day;
                  return (
                    <button
                      key={day}
                      className={`day-pill-btn ${isSelected ? "day-pill-btn--active" : ""}`}
                      onClick={() => setSelectedExamDay(isSelected ? "All days" : day)}
                    >
                      <span>{day}</span>
                      <b>{dayCount}</b>
                    </button>
                  );
                })}
              </div>

              {/* Legend with Color-Coded Dots */}
              <div className="schedule-meta">
                <div className="legend">
                  {(Object.keys(collegeNames) as College[]).map((key) => (
                    <span key={key}>
                      <i className={`exam-color-dot college-${key.toLowerCase()}`}></i>
                      <strong>{key}</strong> ({collegeNames[key]})
                    </span>
                  ))}
                </div>
                <div className="live-indicator">
                  <i></i> Displaying {filteredExams.length} of {exams.length} exams
                  {selectedExamDay !== "All days" && <strong> · Filtered by {selectedExamDay}</strong>}
                </div>
              </div>

              {/* Weekly Exam Table View */}
              <div className="table-scroll">
                <div
                  className={`schedule-table days-${Math.max(
                    (selectedExamDay !== "All days" ? [selectedExamDay] : visibleExamDays).length,
                    1
                  )}`}
                >
                  <div className="table-header">
                    <div className="table-head table-time">Exam Time</div>
                    {(selectedExamDay !== "All days" ? [selectedExamDay] : visibleExamDays).map((day) => {
                      const isSelected = selectedExamDay === day;
                      return (
                        <div
                          className={`table-head table-day table-day--clickable ${
                            isSelected ? "table-day--selected" : ""
                          }`}
                          key={day}
                          onClick={() => setSelectedExamDay(isSelected ? "All days" : day)}
                          title="Click to isolate this day or reset to all days"
                          role="button"
                          tabIndex={0}
                        >
                          <strong>{day}</strong>
                          <span>Final Exam Week</span>
                          <span className="day-click-hint">
                            {isSelected ? "✓ Click to show all" : "Click to isolate"}
                          </span>
                        </div>
                      );
                    })}
                    {(selectedExamDay !== "All days" ? [selectedExamDay] : visibleExamDays).length === 0 && (
                      <div className="table-head table-day">
                        <strong>No days selected</strong>
                        <span>Use Columns picker to choose</span>
                      </div>
                    )}
                  </div>

                  {EXAM_HOURS.map((hour) => {
                    if (examHour !== "All hours" && examHour !== hour) return null;
                    const activeDays = selectedExamDay !== "All days" ? [selectedExamDay] : visibleExamDays;
                    return (
                      <div className="table-row" key={hour}>
                        <div className="time-cell">
                          <strong>{hour}</strong>
                          <span>Final Exam Slot</span>
                        </div>
                        {activeDays.map((day) => {
                          const cellExams = filteredExams.filter((e) => e.day === day && e.hour === hour);
                          return (
                            <div className="day-cell exam-day-cell" key={day}>
                              {cellExams.length > 0 ? (
                                cellExams.map((exam) => {
                                  const hasConflicts = exam.conflicts.length > 0;
                                  const trackedInstructorIndex = examInstructorsSelected.findIndex((person) =>
                                    [exam.instructor, exam.proctor1, exam.proctor2].includes(person)
                                  );
                                  return (
                                    <button
                                      key={exam.id}
                                      className={`exam-item-pill ${
                                        trackedInstructorIndex >= 0
                                          ? `instructor-track-${trackedInstructorIndex % 6}`
                                          : ""
                                      } ${
                                        examHighlightConflicts && hasConflicts ? "exam-item-pill--conflict" : ""
                                      }`}
                                      onClick={() => setSelectedExam(exam)}
                                      title={`${exam.code} (${exam.name}) - ${exam.room} - Proctor: ${exam.proctor1 || "None"}`}
                                    >
                                      {/* Color-coded dot by college */}
                                      <span
                                        className={`exam-color-dot college-${exam.college.toLowerCase()}`}
                                        title={`College: ${exam.college}`}
                                      />
                                      <div className="exam-item-info">
                                        <div className="exam-item-title-row">
                                          <strong className="exam-item-code">{exam.code}</strong>
                                          <span className="exam-item-sec">Sec {exam.section} ({exam.gender[0]})</span>
                                          {examHighlightConflicts && hasConflicts && (
                                            <span className="conflict-warning-tag" title={exam.conflicts.map((c) => c.label).join(", ")}>
                                              <Icon name="warningTriangle" size={11} />
                                              {exam.conflicts.length}
                                            </span>
                                          )}
                                        </div>
                                        <div className="exam-item-name">{exam.name}</div>
                                        <div className="exam-item-meta">
                                          <span>{exam.room}</span>
                                          <span>·</span>
                                          <span>{exam.numStudents} sts</span>
                                          <span>·</span>
                                          <span className="exam-item-proctors" title="Proctors assigned">
                                            P: {[exam.proctor1, exam.proctor2].filter(Boolean).join(", ") || "Unassigned"}
                                          </span>
                                        </div>
                                      </div>
                                    </button>
                                  );
                                })
                              ) : (
                                <div className="day-cell--empty">No exams</div>
                              )}
                            </div>
                          );
                        })}
                        {activeDays.length === 0 && <div className="day-cell day-cell--empty">Select columns above</div>}
                      </div>
                    );
                  })}
                </div>
              </div>
            </section>
          </>
        )}
      </main>

      {/* Course Detail Drawer */}
      {selectedCourse && (
        <div className="drawer-backdrop" onMouseDown={() => setSelectedCourse(null)}>
          <aside className="course-detail-drawer" onMouseDown={(event) => event.stopPropagation()}>
            <div className="drawer-head">
              <div>
                <span className="eyebrow">
                  <Icon name="calendar" size={14} /> Course details
                </span>
                <h2>{selectedCourse.code}</h2>
                <p>
                  Section {selectedCourse.section} · CRN {selectedCourse.id}
                </p>
              </div>
              <button className="close-button" onClick={() => setSelectedCourse(null)} aria-label="Close">
                <Icon name="close" />
              </button>
            </div>
            <div className={`detail-course-banner college-${selectedCourse.college.toLowerCase()}`}>
              <strong>{selectedCourse.name}</strong>
              <span>
                {selectedCourse.college} · {selectedCourse.roomType}
              </span>
            </div>
            <dl className="course-details">
              <div>
                <dt>Instructor</dt>
                <dd>{selectedCourse.instructor}</dd>
              </div>
              <div>
                <dt>Meeting days</dt>
                <dd>{selectedCourse.days.join(", ")}</dd>
              </div>
              <div>
                <dt>Meeting time</dt>
                <dd>
                  {formatMinutes(selectedCourse.startMinute)} – {formatMinutes(selectedCourse.endMinute)}
                </dd>
              </div>
              <div>
                <dt>Room</dt>
                <dd>{selectedCourse.room}</dd>
              </div>
              <div>
                <dt>Campus</dt>
                <dd>{selectedCourse.gender}</dd>
              </div>
              <div>
                <dt>Status</dt>
                <dd>
                  <span className={`status-pill status-pill--${selectedCourse.status.toLowerCase()}`}>
                    {selectedCourse.status}
                  </span>
                </dd>
              </div>
              <div>
                <dt>Enrollment</dt>
                <dd>
                  {selectedCourse.enrolled} / {selectedCourse.maxEnrollment}
                </dd>
              </div>
              <div>
                <dt>Available seats</dt>
                <dd>{selectedCourse.available}</dd>
              </div>
            </dl>
            <div className="detail-conflicts">
              <strong>Conflict analysis</strong>
              {selectedCourse.conflicts.length > 0 ? (
                <div>
                  {selectedCourse.conflicts.map((conflict) => (
                    <span key={conflict}>
                      <Icon name="warningTriangle" size={13} />
                      {conflict}
                    </span>
                  ))}
                  {(selectedCourse.conflictDetails ?? []).map((detail) => (
                    <span key={detail}>
                      <Icon name="warningTriangle" size={13} />
                      {detail}
                    </span>
                  ))}
                </div>
              ) : (
                <p>No conflicts detected for this section.</p>
              )}
            </div>
          </aside>
        </div>
      )}

      {/* Exam Detail Drawer */}
      {selectedExam && (
        <div className="drawer-backdrop" onMouseDown={() => setSelectedExam(null)}>
          <aside className="course-detail-drawer" onMouseDown={(event) => event.stopPropagation()}>
            <div className="drawer-head">
              <div>
                <span className="eyebrow">
                  <Icon name="fileText" size={14} /> Exam & Proctoring Details
                </span>
                <h2>{selectedExam.code}</h2>
                <p>
                  Section {selectedExam.section} · CRN {selectedExam.crn} · {selectedExam.semester}
                </p>
              </div>
              <button className="close-button" onClick={() => setSelectedExam(null)} aria-label="Close">
                <Icon name="close" />
              </button>
            </div>
            <div className={`detail-course-banner college-${selectedExam.college.toLowerCase()}`}>
              <strong>{selectedExam.name}</strong>
              <span>
                {selectedExam.college} · {selectedExam.department} Dept · {selectedExam.gender} Campus
              </span>
            </div>

            <dl className="course-details">
              <div>
                <dt>Course Instructor</dt>
                <dd>{selectedExam.instructor || "Unassigned"}</dd>
              </div>
              <div>
                <dt>Exam Day & Date</dt>
                <dd>
                  {selectedExam.day}, {selectedExam.date}
                </dd>
              </div>
              <div>
                <dt>Exam Time Slot</dt>
                <dd>{selectedExam.hour}</dd>
              </div>
              <div>
                <dt>Room / Building</dt>
                <dd>{selectedExam.room}</dd>
              </div>
              <div>
                <dt>Number of Students</dt>
                <dd>
                  <strong>{selectedExam.numStudents}</strong> registered students
                </dd>
              </div>
              <div>
                <dt>Primary Proctor (1)</dt>
                <dd>{selectedExam.proctor1 || "None assigned"}</dd>
              </div>
              <div>
                <dt>Secondary Proctor (2)</dt>
                <dd>
                  {selectedExam.proctor2 ? (
                    selectedExam.proctor2
                  ) : (
                    <span className={selectedExam.numStudents > 20 ? "text-amber-600 font-semibold" : "text-gray-500"}>
                      {selectedExam.numStudents > 20 ? "Required (>20 students) - Missing" : "Not required (≤20)"}
                    </span>
                  )}
                </dd>
              </div>
              <div>
                <dt>Campus Location</dt>
                <dd>{selectedExam.gender} Campus</dd>
              </div>
            </dl>

            <div className="detail-conflicts">
              <strong>Constraint Violations & Warnings ({selectedExam.conflicts.length})</strong>
              {selectedExam.conflicts.length > 0 ? (
                <div style={{ display: "flex", flexDirection: "column", gap: "8px", marginTop: "10px" }}>
                  {selectedExam.conflicts.map((conflict, i) => (
                    <div
                      key={i}
                      style={{
                        padding: "8px 10px",
                        borderRadius: "6px",
                        background: conflict.severity === "critical" ? "#fee2e2" : "#fef3c7",
                        color: conflict.severity === "critical" ? "#991b1b" : "#854d0e",
                        fontSize: "11px",
                        border: `1px solid ${conflict.severity === "critical" ? "#fca5a5" : "#fde68a"}`,
                      }}
                    >
                      <div style={{ display: "flex", alignItems: "center", gap: "6px", fontWeight: "bold" }}>
                        <Icon name="warningTriangle" size={13} />
                        {conflict.label}
                      </div>
                      <div style={{ marginTop: "4px", fontSize: "10px", opacity: 0.9 }}>{conflict.detail}</div>
                    </div>
                  ))}
                </div>
              ) : (
                <p style={{ color: "#15803d", fontSize: "11px", marginTop: "8px" }}>
                  ✓ All exam scheduling, room, proctor assignment, and student cohort constraints satisfied.
                </p>
              )}
            </div>
          </aside>
        </div>
      )}

      {/* Add Section Drawer */}
      {activeTab === "courses" && courseWorkspaceView === "add" && (
        <div className="course-workspace-panel">
          <aside className="recommendation-drawer course-tab-surface">
            <div className="drawer-head">
              <div>
                <span className="eyebrow">
                  <Icon name="spark" size={14} /> Section planner
                </span>
                <h2>Add a new section</h2>
              </div>
              <button className="close-button" onClick={() => setCourseWorkspaceView("schedule")} aria-label="Close">
                <Icon name="close" />
              </button>
            </div>
            <p className="drawer-intro">Filter the schedule, select a course, and choose a conflict-free recommendation based on room, instructor, campus, and capacity.</p>
            <div className="drawer-grid">
              <Select label="College" value={recommendCollege} options={["All colleges", ...Object.keys(collegeNames)]} onChange={(value) => { setRecommendCollege(value); setRecommendDepartmentsSelected([]); setRecommendCourse("Select a course"); setRecommendInstructor("All instructors"); setSelectedRecommendation(0); }} />
              <SearchableMultiFilter label="Departments" values={recommendDepartmentsSelected} options={recommendationDepartments} emptyLabel="All departments" onChange={(values) => { setRecommendDepartmentsSelected(values); setRecommendCourse("Select a course"); setRecommendInstructor("All instructors"); setSelectedRecommendation(0); }} />
            </div>
            <Select label="Course" value={recommendCourse} options={["Select a course", ...recommendationCourses]} onChange={(value) => { setRecommendCourse(value); setRecommendInstructor("All instructors"); setSelectedRecommendation(0); }} />
            <Select label="Instructor" value={recommendInstructor} options={["All instructors", ...recommendationInstructors]} onChange={(value) => { setRecommendInstructor(value); setSelectedRecommendation(0); }} />
            <div className="drawer-grid">
              <Select label="Campus" value={recommendCampus} options={["All campuses", "Female", "Male"]} onChange={(value) => { setRecommendCampus(value as "All campuses" | Campus); setSelectedRecommendation(0); }} />
              <Select label="Section type" value={recommendType} options={["Lecture", "Lab"]} onChange={(value) => { setRecommendType(value as "Lecture" | "Lab"); setSelectedRecommendation(0); }} />
            </div>
            <div className="recommendation-title">
              <strong>Recommended sections</strong>
              <span>{creditHoursForCode(recommendationCourseCode) ? `${creditHoursForCode(recommendationCourseCode)} credit hours · ` : ""}{sectionRecommendations.length} conflict-free {sectionRecommendations.length === 1 ? "match" : "matches"}</span>
            </div>
            {!recommendationCourseCode && <div className="recommendation-empty"><Icon name="spark" size={17} /><strong>Select a course</strong><span>Recommendations will appear here automatically.</span></div>}
            {recommendationCourseCode && sectionRecommendations.length === 0 && <div className="recommendation-empty"><Icon name="warning" size={17} /><strong>No conflict-free matches</strong><span>Try another campus, instructor, or section type.</span></div>}
            {sectionRecommendations.map((item, index) => (
              <button className={`recommendation ${index === 0 ? "recommendation--best" : ""} ${selectedRecommendation === index ? "recommendation--selected" : ""}`} onClick={() => setSelectedRecommendation(index)} key={`${item.campus}-${item.day}-${item.startMinute}-${item.room}-${item.instructor}`}>
                <span className="recommendation-rank">{index + 1}</span>
                <span>
                  <strong>{item.day} · {formatMinutes(item.startMinute)} – {formatMinutes(item.endMinute)}</strong>
                  <small>
                    {item.campus} · {item.room} · {item.roomCapacity} seats
                  </small>
                  <small>{item.instructor}</small>
                </span>
                {index === 0 && <i>Best match</i>}
              </button>
            ))}
            <div className="constraint-note">
              <Icon name="warning" size={17} />
              <span>
                <strong>All constraints checked</strong>Room and instructor availability, capacity, course overlap, campus, room type, and approved schedule patterns.
              </span>
            </div>
            <Button className="drawer-action" onClick={createRecommendedSection} disabled={!sectionRecommendations.length}>Create section from recommendation</Button>
          </aside>
        </div>
      )}

      {showCourseConfig && configEnabled && (
        <div className="drawer-backdrop" onMouseDown={() => setShowCourseConfig(false)}>
          <aside className="course-config-drawer" onMouseDown={(event) => event.stopPropagation()}>
            <div className="drawer-head">
              <div>
                <span className="eyebrow"><Icon name="calendar" size={14} /> CCES schedule</span>
                <h2>Configure courses</h2>
                <p>
                  {selectedCcesMajors.length
                    ? `${selectedCcesMajors.join(", ")} curriculum courses from the ${mergeCrossListed ? "merged CCES_Course" : "unmerged_CCES_Courses"} dataset`
                    : `All courses from the ${mergeCrossListed ? "merged CCES_Course" : "unmerged_CCES_Courses"} dataset`}
                </p>
              </div>
              <button className="close-button" onClick={() => setShowCourseConfig(false)} aria-label="Close">
                <Icon name="close" />
              </button>
            </div>
            <label className="course-config-all">
              <input
                type="checkbox"
                checked={
                  configurableCourseOptions.length > 0 &&
                  configurableCourseOptions.every((item) => configuredCourses.includes(item.code))
                }
                onChange={(event) =>
                  setConfiguredCourses(event.target.checked ? configurableCourseOptions.map((item) => item.code) : [])
                }
              />
              <span>
                <strong>Select all courses</strong>
                <small>{configurableCourseOptions.length} course codes</small>
              </span>
            </label>
            <div className="course-config-list">
              {configurableCoreOptions.map((item) => (
                <label key={item.code}>
                  <input
                    type="checkbox"
                    checked={configuredCourses.includes(item.code)}
                    onChange={() =>
                      setConfiguredCourses((current) =>
                        current.includes(item.code)
                          ? current.filter((code) => code !== item.code)
                          : [...current, item.code]
                      )
                    }
                  />
                  <span><strong>{item.code}</strong><small>{item.title}</small></span>
                </label>
              ))}
              {selectedCcesMajors.length > 0 && (
                <div className="course-config-list__group">
                  <strong>{selectedCcesMajors.join(" / ")} electives</strong>
                  <small>From Electives.xlsx; semester values are intentionally ignored.</small>
                </div>
              )}
              {configurableElectiveOptions.map((item) => (
                <label className="course-config-elective" key={`elective-${item.code}`}>
                  <input
                    type="checkbox"
                    checked={configuredCourses.includes(item.code)}
                    onChange={() =>
                      setConfiguredCourses((current) =>
                        current.includes(item.code)
                          ? current.filter((code) => code !== item.code)
                          : [...current, item.code]
                      )
                    }
                  />
                  <span><strong>{item.code}</strong><small>{item.title}</small></span>
                </label>
              ))}
            </div>
            <div className="course-config-categories">
              <strong>General categories</strong>
              <div>
                {(["MATH", "GEIT", "Electives"] as const).map((category) => (
                  <label key={category} className={category === "Electives" && selectedCcesMajors.length === 0 ? "is-disabled" : ""}>
                    <input
                      type="checkbox"
                      checked={configCategories[category]}
                      disabled={category === "Electives" && selectedCcesMajors.length === 0}
                      onChange={(event) => {
                        const checked = event.target.checked;
                        setConfigCategories((current) => ({ ...current, [category]: checked }));
                        if (!checked && (category === "MATH" || category === "GEIT")) {
                          setConfiguredCourses((current) => current.filter((code) => !code.startsWith(`${category} `)));
                        }
                        if (!checked && category === "Electives") {
                          const electiveCodes = new Set(configurableElectiveOptions.map((item) => item.code));
                          setConfiguredCourses((current) => current.filter((code) => !electiveCodes.has(code)));
                        }
                        if (checked) {
                          const categoryCodes = configurableCourseOptions
                            .filter((item) => {
                              const prefix = getCourseParts(item.code).prefix;
                              if (category === "MATH" || category === "GEIT") return prefix === category;
                              return item.isElective;
                            })
                            .map((item) => item.code);
                          setConfiguredCourses((current) => [...new Set([...current, ...categoryCodes])]);
                        }
                      }}
                    />
                    <span>{category}</span>
                  </label>
                ))}
              </div>
              <small>Electives are determined by the department rows in Electives.xlsx for the selected major.</small>
            </div>
            <Button className="drawer-action" onClick={() => setShowCourseConfig(false)}>Apply configuration</Button>
          </aside>
        </div>
      )}

      {showConflictRuleConfig && activeTab === "courses" && courseWorkspaceView === "conflicts" && (
        <div className="drawer-backdrop" onMouseDown={() => setShowConflictRuleConfig(false)}>
          <aside className="conflict-rule-drawer" onMouseDown={(event) => event.stopPropagation()}>
            <div className="drawer-head">
              <div>
                <span className="eyebrow"><Icon name="calendar" size={14} /> Conflict rules</span>
                <h2>Configure conflict datasets</h2>
                <p>Edit the active Block Conflict and Prerequisite Conflict rules for this schedule.</p>
              </div>
              <button className="close-button" onClick={() => setShowConflictRuleConfig(false)} aria-label="Close">
                <Icon name="close" />
              </button>
            </div>
            <section className="conflict-rule-section">
              <div className="conflict-rule-section__head">
                <div><strong>Block conflicts</strong><span>{editableBlockRules.length} rules</span></div>
                <button type="button" onClick={() => setEditableBlockRules((current) => [...current, { courseCode: "", courseTitle: "", conflictingTitles: [], semester: "F" }])}>Add rule</button>
              </div>
              <div className="conflict-rule-list">
                {editableBlockRules.map((rule, index) => (
                  <article key={`block-rule-${index}`}>
                    <div className="conflict-rule-grid">
                      <label>Course code<input value={rule.courseCode} onChange={(event) => setEditableBlockRules((current) => current.map((item, itemIndex) => itemIndex === index ? { ...item, courseCode: event.target.value } : item))} /></label>
                      <label>Course title<input value={rule.courseTitle} onChange={(event) => setEditableBlockRules((current) => current.map((item, itemIndex) => itemIndex === index ? { ...item, courseTitle: event.target.value } : item))} /></label>
                      <label>Semester<select value={rule.semester} onChange={(event) => setEditableBlockRules((current) => current.map((item, itemIndex) => itemIndex === index ? { ...item, semester: event.target.value as "F" | "S" } : item))}><option value="F">Fall</option><option value="S">Spring</option></select></label>
                      <label className="conflict-rule-wide">Must not overlap with<textarea rows={2} value={rule.conflictingTitles.join(", ")} onChange={(event) => setEditableBlockRules((current) => current.map((item, itemIndex) => itemIndex === index ? { ...item, conflictingTitles: event.target.value.split(",").map((value) => value.trim()).filter(Boolean) } : item))} /></label>
                    </div>
                    <button type="button" className="conflict-rule-delete" onClick={() => setEditableBlockRules((current) => current.filter((_, itemIndex) => itemIndex !== index))}>Remove</button>
                  </article>
                ))}
              </div>
            </section>
            <section className="conflict-rule-section">
              <div className="conflict-rule-section__head">
                <div><strong>Prerequisite conflicts</strong><span>{editablePrerequisiteRules.length} rules</span></div>
                <button type="button" onClick={() => setEditablePrerequisiteRules((current) => [...current, { course: "", prerequisite: "" }])}>Add rule</button>
              </div>
              <div className="conflict-rule-list conflict-rule-list--prerequisites">
                {editablePrerequisiteRules.map((rule, index) => (
                  <article key={`prerequisite-rule-${index}`}>
                    <div className="conflict-rule-grid">
                      <label>Course<input value={rule.course} onChange={(event) => setEditablePrerequisiteRules((current) => current.map((item, itemIndex) => itemIndex === index ? { ...item, course: event.target.value } : item))} /></label>
                      <label>Prerequisite<input value={rule.prerequisite} onChange={(event) => setEditablePrerequisiteRules((current) => current.map((item, itemIndex) => itemIndex === index ? { ...item, prerequisite: event.target.value } : item))} /></label>
                    </div>
                    <button type="button" className="conflict-rule-delete" onClick={() => setEditablePrerequisiteRules((current) => current.filter((_, itemIndex) => itemIndex !== index))}>Remove</button>
                  </article>
                ))}
              </div>
            </section>
            <div className="conflict-rule-actions">
              <Button variant="secondary" onClick={() => {
                setEditableBlockRules(blockConflictRules.map((rule) => ({ ...rule, conflictingTitles: [...rule.conflictingTitles] })));
                setEditablePrerequisiteRules(prerequisitePairs.map((pair) => ({ ...pair })));
              }}>Restore workbook defaults</Button>
              <Button onClick={() => {
                setCourses((current) => recalculateConflicts(current, "F", { blockRules: editableBlockRules, prerequisiteRules: editablePrerequisiteRules }));
                setConflictReportSnapshot(null);
                setShowConflictRuleConfig(false);
              }}>Apply rules</Button>
            </div>
          </aside>
        </div>
      )}

      {/* Course Conflict Report Drawer */}
      {activeTab === "courses" && courseWorkspaceView === "conflicts" && (
        <div className="course-workspace-panel">
          <aside className="conflict-report-drawer course-tab-surface">
            <div className="drawer-head">
              <div>
                <span className="eyebrow"><Icon name="fileText" size={14} /> Schedule audit</span>
                <h2>Course conflict report</h2>
                <p>Fall 2027 · Complete Course Schedule conflict analysis</p>
              </div>
              <button className="close-button" onClick={() => setCourseWorkspaceView("schedule")} aria-label="Close">
                <Icon name="close" />
              </button>
            </div>

            <section className="conflict-report-criteria">
              <div>
                <strong>Report scope</strong>
                <span>{conflictReportSource.length} matching Course Schedule sections.</span>
              </div>
              <div className="conflict-report-filter-line">
                <SearchableMultiFilter
                  label="College"
                  values={conflictReportColleges}
                  options={Object.keys(collegeNames)}
                  emptyLabel="All colleges"
                  showSelectedChips={false}
                  onChange={(values) => {
                    setConflictReportColleges(values);
                    setConflictReportDepartments([]);
                    setConflictReportSnapshot(null);
                  }}
                />
                <SearchableMultiFilter
                  label="Department"
                  values={conflictReportDepartments}
                  options={conflictReportDepartmentOptions}
                  emptyLabel="All departments"
                  showSelectedChips={false}
                  onChange={(values) => {
                    setConflictReportDepartments(values);
                    setConflictReportSnapshot(null);
                  }}
                />
                <div className="conflict-gender-tabs">
                  <span>Gender</span>
                  <div role="tablist" aria-label="Conflict report gender">
                    {(["Female", "Male", "All"] as const).map((gender) => <button type="button" role="tab" aria-selected={conflictReportGender === gender} className={conflictReportGender === gender ? "active" : ""} onClick={() => {
                      setConflictReportGender(gender);
                      setConflictReportSnapshot(null);
                    }} key={gender}>{gender}</button>)}
                  </div>
                </div>
                <div className="conflict-severity-tabs">
                  <span>Severity</span>
                  <div role="tablist" aria-label="Conflict severity">
                    {(["Critical", "Non-critical"] as const).map((severity) => <button type="button" role="tab" aria-selected={conflictSeverities.includes(severity)} className={conflictSeverities.includes(severity) ? "active" : ""} onClick={() => {
                      setConflictSeverities([severity]);
                      setConflictReportSnapshot(null);
                    }} key={severity}>{severity}</button>)}
                  </div>
                </div>
                <fieldset className="conflict-type-filters">
                  <legend>Conflict types</legend>
                  {(["course", "block", "instructor", "room", "capacity", "prerequisite"] as ConflictType[]).map((type) => (
                    <label key={type}>
                      <input
                        type="checkbox"
                        checked={includedConflictTypes.includes(type)}
                        onChange={() => setIncludedConflictTypes((current) =>
                          current.includes(type) ? current.filter((item) => item !== type) : [...current, type]
                        )}
                      />
                      <span>{type}</span>
                    </label>
                  ))}
                </fieldset>
              </div>
              <div className="conflict-report-actions">
                <button type="button" className="conflict-filter-reset" onClick={() => {
                  setConflictReportColleges(["CCES"]);
                  setConflictReportDepartments([]);
                  setConflictReportGender("All");
                  setConflictSeverities(["Critical"]);
                  setIncludedConflictTypes(["block", "prerequisite"]);
                  setConflictReportSnapshot(null);
                }}>Reset</button>
                <Button variant="secondary" onClick={() => setShowConflictRuleConfig(true)}><Icon name="calendar" size={15} /> Configure</Button>
                <Button onClick={() => setConflictReportSnapshot(mergeCrossListedCourses(conflictReportSource))}><Icon name="chart" size={15} /> Generate</Button>
              </div>
              <div className="conflict-report-all-scope"><Icon name="calendar" size={16} /><span>All campuses, levels, statuses, instructors, rooms, time slots, and section types within this college and department scope.</span></div>
            </section>

            {conflictReportSnapshot && <>
            <div className="cross-list-status">
              <Icon name="userCheck" size={18} />
              <span><strong>Cross-listed sections merged</strong>{crossListedGroups.length} linked meeting groups ({crossListedGroups.reduce((sum, group) => sum + group.courses.length, 0)} source section records) were merged using the CCES Courses mapping.</span>
            </div>

            <div className="conflict-report-summary">
              <article><span>1 · Course</span><strong>{conflictCounts.course}</strong><small>Resolve first</small></article>
              <article><span>2 · Block</span><strong>{conflictCounts.block}</strong><small>Semester rules</small></article>
              <article><span>3 · Instructor</span><strong>{conflictCounts.instructor}</strong><small>Resolve third</small></article>
              <article><span>4 · Room</span><strong>{conflictCounts.room}</strong><small>Room overlaps</small></article>
              <article><span>5 · Capacity</span><strong>{conflictCounts.capacity}</strong><small>Enrollment issues</small></article>
              <article><span>6 · Prerequisite</span><strong>{conflictCounts.prerequisite}</strong><small>CCES course pairs</small></article>
            </div>

            <div className="conflict-report-heading">
              <div><strong>Unresolved conflicts</strong><span>Prioritized by course, block, instructor, room, capacity, and CCES prerequisites.</span></div>
              <b>{conflictReportRows.length} conflicts</b>
            </div>
            <div className="conflict-report-list">
              {conflictReportRows.map((pair) => (
                <article key={pair.key}>
                  <div className="conflict-pair-types">
                    {pair.types.map((type) => <span className={`conflict-priority conflict-priority--${type}`} key={type}>{type}</span>)}
                    <small>{pair.severity}</small>
                  </div>
                  <div className="conflict-course-pair">
                    {[pair.first, pair.second].map((course, index) => course ? (
                      <section className="conflict-course-box" key={`${course.id}-${course.code}-${course.section}-${index}`}>
                        <strong>{course.name}</strong>
                        <b>{course.code} · Section {course.section}</b>
                        <span>{course.instructor}</span>
                        <small>{course.gender} · {course.days.join(", ")} · {formatMinutes(course.startMinute)}–{formatMinutes(course.endMinute)}</small>
                        <small>{course.room}{course.conflicts.includes("capacity") ? ` · ${course.enrolled}/${inferRoomCapacity(reportScope, course)} seats` : ""}</small>
                      </section>
                    ) : (
                      <section className="conflict-course-box conflict-course-box--empty" key="unpaired">
                        <strong>No paired course</strong>
                        <span>This conflict applies to one scheduled section.</span>
                      </section>
                    ))}
                  </div>
                </article>
              ))}
              {!conflictReportRows.length && <div className="conflict-report-empty"><Icon name="userCheck" /><strong>No unresolved conflicts</strong><span>The current schedule passes all conflict checks.</span></div>}
            </div>
            <div className="conflict-report-downloads">
              <Button variant="secondary" onClick={() => downloadConflictReport("csv")}><Icon name="fileText" /> CSV</Button>
              <Button variant="secondary" onClick={() => downloadConflictReport("xlsx")}><Icon name="fileText" /> Excel</Button>
              <Button variant="secondary" onClick={() => downloadConflictReport("docx")}><Icon name="fileText" /> Word</Button>
              <Button onClick={() => downloadConflictReport("pdf")}><Icon name="fileText" /> PDF</Button>
            </div>
            </>}
          </aside>
        </div>
      )}
    </div>
  );
}