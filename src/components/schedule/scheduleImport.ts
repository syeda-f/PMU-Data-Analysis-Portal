import * as XLSX from "xlsx";
import { prerequisitePairs, type PrerequisitePair } from "./prerequisiteData";
import { ccesCourseCatalog } from "./courseCatalogData";
import { collegeProfessors } from "./collegeProfessors";
import { courseNomenclature } from "./nomenclatureData";
import { crossListedBySemester, crossListedCodes } from "./crossListedData";
import { blockConflictRules, unmergedCcesCourseCatalog, type BlockConflictRule } from "./scheduleConstraintData";

export type Campus = "Female" | "Male";
export type ConflictType = "room" | "instructor" | "course" | "capacity" | "prerequisite" | "block";

export type ScheduleCourse = {
  id: string;
  code: string;
  section: string;
  name: string;
  college: "CCES" | "COBA" | "COE" | "COAD" | "CSHS" | "COL";
  instructor: string;
  room: string;
  roomType: "Lecture" | "Lab";
  gender: Campus;
  days: string[];
  startMinute: number;
  endMinute: number;
  maxEnrollment: number;
  enrolled: number;
  available: number;
  status: "Open" | "Closed";
  session: string;
  semester?: "F" | "S";
  conflicts: ConflictType[];
  conflictDetails?: string[];
};

export type CrossListedGroup = {
  key: string;
  campus: Campus;
  courses: ScheduleCourse[];
};

const COLUMNS = [
  "TERM CODE", "CRN", "CAMP CODE", "COURSE CODE", "SEQUENCE NUMBER",
  "COURSE Title", "MAX_ENRL", "ENRL", "AVAIL", "SESSION_CODE", "ATIMING",
  "SAT", "SUN", "MON", "TUE", "WED", "THU", "ROOM", "Instructor",
  "weekly_contact_hr",
];

const DAY_COLUMNS = [
  ["Sunday", "SUN"],
  ["Monday", "MON"],
  ["Tuesday", "TUE"],
  ["Wednesday", "WED"],
  ["Thursday", "THU"],
] as const;

const collegeGroups = {
  CCES: new Set(["ASSE", "CSEC", "COSC", "GEIT", "ITAP", "SOEN", "COEN", "AINT"]),
  COBA: new Set(["ACCT", "BUSI", "ECON", "FINA", "HRMT", "MISY", "MKDM"]),
  COE: new Set(["GEEN", "MEEN", "EEEN", "CHEN", "CVEN", "PHYS", "CHEM"]),
  COAD: new Set(["ARCH", "COAD", "GDES", "IDES", "FURS", "SUST"]),
  CSHS: new Set(["BIOL", "PSYC", "PHED","SYST"]),
};

function getCollege(department: string): ScheduleCourse["college"] {
  if (collegeGroups.CCES.has(department)) return "CCES";
  if (collegeGroups.COBA.has(department)) return "COBA";
  if (collegeGroups.COE.has(department)) return "COE";
  if (collegeGroups.COAD.has(department)) return "COAD";
  if (collegeGroups.CSHS.has(department)) return "CSHS";
  if (department.startsWith("LAW")) return "COL";
  return "CSHS";
}

function getAsseCollege(title: string): ScheduleCourse["college"] {
  if (/\bCOBA\b/i.test(title)) return "COBA";
  if (/\bLAW\b/i.test(title)) return "COL";
  return "CCES";
}

function numberValue(value: unknown) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : 0;
}

function cleanIdentifier(value: unknown) {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? String(Math.trunc(parsed)) : String(value ?? "").trim();
}

function parseTime(value: unknown) {
  const match = String(value ?? "").match(/^(\d{4}) - (\d{4})$/);
  if (!match) return null;
  const toMinutes = (time: string) => Number(time.slice(0, 2)) * 60 + Number(time.slice(2));
  return [toMinutes(match[1]), toMinutes(match[2])] as const;
}

export function normalizeCourseTitle(value: string) {
  return value
    .toLowerCase()
    .replace(/\blab(oratory)?\b/g, "")
    .replace(/\barch\b/g, "architecture")
    .replace(/\bdiff\b/g, "differential")
    .replace(/\beng'?g\b/g, "engineering")
    .replace(/\bassu\b/g, "assurance")
    .replace(/\basse\b/g, "assessment")
    .replace(/&/g, "and")
    .replace(/[^a-z0-9]/g, "");
}

// "Learning Outcome Assessment III" has one title per major (CS, IT, SE, AI, COE); treat the suffixes as the same codes.
function normalizeCatalogTitle(value: string) {
  const normalized = normalizeCourseTitle(value);
  const prefix = "learningoutcomeassessmentiii";
  if (!normalized.startsWith(prefix)) return normalized;
  const suffixAliases: Record<string, string> = { ai: "aint", coe: "coen", cs: "cosc", it: "itap", se: "soen" };
  const suffix = normalized.slice(prefix.length);
  return `${prefix}${suffixAliases[suffix] ?? suffix}`;
}

// [NOMENCLATURE] original schedule title -> unified title (from Nomenclature.csv).
// Keys keep punctuation on purpose: "Computer Science |" and "Computer Science ||" are different courses.
const ROOM_TYPE_LAB_PATTERN = /\b(lab|laboratory|studio|clinical|practicum|workshop)\b/i;
const LAB_PATTERN = /\blab(oratory)?\b/i;
const nomenclatureKey = (title: string) => title.trim().replace(/\s+/g, " ").toLowerCase();
const unifiedTitleByCodeAndTitle = new Map<string, string>();
const unifiedTitlesByTitle = new Map<string, Set<string>>();
courseNomenclature.forEach(([code, original, unified]) => {
  unifiedTitleByCodeAndTitle.set(`${code.trim().toUpperCase()}|${nomenclatureKey(original)}`, unified);
  const known = unifiedTitlesByTitle.get(nomenclatureKey(original)) ?? new Set<string>();
  known.add(unified);
  unifiedTitlesByTitle.set(nomenclatureKey(original), known);
});

/** Unified title for a schedule title, or the title unchanged when Nomenclature does not list it. */
export function unifiedCourseTitle(code: string, title: string) {
  const key = nomenclatureKey(title);
  const exact = unifiedTitleByCodeAndTitle.get(`${code.trim().toUpperCase()}|${key}`);
  if (exact) return exact;
  // A cross-listed code may carry the title of its sister code; use the title alone when it is unambiguous.
  const byTitle = unifiedTitlesByTitle.get(key);
  return byTitle?.size === 1 ? [...byTitle][0] : title;
}

// Titles come from both the merged and the unmerged catalogs so every code resolves to its official title.
const catalogTitlesByCode = new Map<string, string[]>();
[...unmergedCcesCourseCatalog, ...ccesCourseCatalog].forEach((item) => {
  const title = unifiedCourseTitle(item.code, item.title);
  const titles = catalogTitlesByCode.get(item.code) ?? [];
  if (!titles.includes(title)) catalogTitlesByCode.set(item.code, [...titles, title]);
});
const professorNames = Object.values(collegeProfessors).flat();
const professorNamesByNormalizedName = new Map(professorNames.map((name) => [name.trim().toLowerCase(), name]));
const canonicalProfessorName = (name: string) => professorNamesByNormalizedName.get(name.trim().toLowerCase()) ?? name.trim();

export function canonicalCourseTitle(code: string, rawTitle: string) {
  const title = unifiedCourseTitle(code, rawTitle);
  const allOptions = catalogTitlesByCode.get(code);
  if (!allOptions?.length) return title;
  // [LAB] A lecture and its lab share one code and normalize to the same name, so only compare titles of the same kind.
  // A lab title must never resolve to the lecture title (that would turn the lab into a lecture).
  const options = allOptions.filter((option) => LAB_PATTERN.test(option) === LAB_PATTERN.test(title));
  if (!options.length) return title;
  if (options.length === 1) return options[0];
  const normalized = normalizeCatalogTitle(title);
  return options.find((option) => {
    const candidate = normalizeCatalogTitle(option);
    return candidate === normalized || candidate.includes(normalized) || normalized.includes(candidate);
  }) ?? title;
}

function isPrerequisitePair(first: ScheduleCourse, second: ScheduleCourse, pairs: readonly PrerequisitePair[]) {
  if (first.college !== "CCES" || second.college !== "CCES") return false;
  const firstTitle = normalizeCourseTitle(first.name);
  const secondTitle = normalizeCourseTitle(second.name);
  return pairs.some((pair) => {
    const course = normalizeCourseTitle(pair.course);
    const prerequisite = normalizeCourseTitle(pair.prerequisite);
    return (
      (course === firstTitle && prerequisite === secondTitle) ||
      (course === secondTitle && prerequisite === firstTitle)
    );
  });
}

function isBlockConflict(first: ScheduleCourse, second: ScheduleCourse, semester: "F" | "S", rules: readonly BlockConflictRule[]) {
  if (first.college !== "CCES" || second.college !== "CCES") return false;
  const firstTitle = normalizeCourseTitle(first.name);
  const secondTitle = normalizeCourseTitle(second.name);
  return rules.some((rule) => {
    if (rule.semester !== semester) return false;
    const ruleTitle = normalizeCourseTitle(rule.courseTitle);
    const blockedTitles = rule.conflictingTitles.map(normalizeCourseTitle);
    return (
      (ruleTitle === firstTitle && blockedTitles.includes(secondTitle)) ||
      (ruleTitle === secondTitle && blockedTitles.includes(firstTitle))
    );
  });
}

function roomCapacityMap(courses: ScheduleCourse[]) {
  const capacities = new Map<string, number>();
  courses.forEach((course) => {
    if (course.room === "-") return;
    const key = `${course.gender}|${course.room}`;
    capacities.set(key, Math.max(capacities.get(key) ?? 0, course.maxEnrollment));
  });
  return capacities;
}

function hasAssignedInstructor(course: ScheduleCourse) {
  return !["", "Unassigned", "NAME NOT FOUND FOR PIDM:"].includes(course.instructor);
}

function hasPhysicalRoom(course: ScheduleCourse) {
  return course.room !== "-" && !/\bONLINE\b/i.test(course.room);
}

export function inferRoomCapacity(courses: ScheduleCourse[], course: ScheduleCourse) {
  return roomCapacityMap(courses).get(`${course.gender}|${course.room}`) ?? course.maxEnrollment;
}

/** Read TERM CODE from the actual workbook rows, never from a filename. */
// [IMPORT] Schedules can be uploaded as Excel (.xlsx / .xls) or CSV. CSV is read as UTF-8 text so names keep their characters.
async function readScheduleWorkbook(file: File) {
  if (/\.csv$/i.test(file.name) || file.type === "text/csv") {
    const text = (await file.text()).replace(/^\uFEFF/, "");
    return XLSX.read(text, { type: "string" });
  }
  return XLSX.read(await file.arrayBuffer(), { type: "array" });
}

export async function detectScheduleSemester(file: File): Promise<string> {
  const workbook = await readScheduleWorkbook(file);
  const found = new Set<string>();
  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[sheetName], { header: 1, defval: "" });
    const headerIndex = rows.findIndex((row) => row.some((cell) => String(cell).trim().toUpperCase() === "TERM CODE"));
    if (headerIndex < 0) continue;
    const column = rows[headerIndex].findIndex((cell) => String(cell).trim().toUpperCase() === "TERM CODE");
    for (const row of rows.slice(headerIndex + 1)) {
      const value = String(row[column] ?? "").trim().replace(/\.0$/, "");
      if (/^\d{6}$/.test(value)) found.add(value);
      else if (value && value.toUpperCase() !== "TERM CODE" && row.some((cell) => String(cell).trim())) {
        throw new Error(`Invalid TERM CODE in ${file.name}: ${value}`);
      }
    }
  }
  if (found.size !== 1) {
    throw new Error(found.size ? `Multiple semester codes found in ${file.name}: ${[...found].join(", ")}` : `No TERM CODE found in ${file.name}.`);
  }
  return [...found][0];
}

export async function parseScheduleFile(file: File): Promise<ScheduleCourse[]> {
  const workbook = await readScheduleWorkbook(file);
  // Prefer the CCES worksheet when the workbook also includes a university-wide sheet.
  const preferredName = workbook.SheetNames.find((name) => name.trim().toUpperCase() === "CCES");
  const selectedName = preferredName ?? workbook.SheetNames.find((name) => {
    const preview = XLSX.utils.sheet_to_json<unknown[]>(workbook.Sheets[name], { header: 1, defval: "", range: 0 });
    return preview.some((row) => row.some((cell) => String(cell).trim().toUpperCase() === "COURSE CODE"));
  });
  if (!selectedName) throw new Error("No worksheet with a COURSE CODE header was found.");
  const selectedSheet = workbook.Sheets[selectedName];
  const rows = XLSX.utils.sheet_to_json<unknown[]>(selectedSheet, { header: 1, defval: "" });
  const headerIndex = rows.findIndex((row) => row.some((value) => String(value).trim() === "COURSE CODE"));
  const dataRows = headerIndex >= 0 ? rows.slice(headerIndex + 1) : rows;
  const headers = headerIndex >= 0 ? rows[headerIndex].map(String) : COLUMNS;

  const courses = dataRows.flatMap((row) => {
    const record = Object.fromEntries(headers.map((header, index) => [header, row[index] ?? ""]));
    const code = String(record["COURSE CODE"] ?? "").trim();
    const timing = parseTime(record.ATIMING);
    if (!code || !timing) return [];

    const days = DAY_COLUMNS.filter(([, key]) => Boolean(record[key])).map(([day]) => day);
    if (!days.length) return [];

    const campusCode = String(record["CAMP CODE"] ?? "");
    const sourceName = String(record["COURSE Title"] ?? "").trim();
    const name = canonicalCourseTitle(code, sourceName);
    const available = numberValue(record.AVAIL);
    const department = code.split(" ")[0];

    return [{
      id: cleanIdentifier(record.CRN),
      code,
      section: cleanIdentifier(record["SEQUENCE NUMBER"]),
      name,
      college: department === "ASSE" ? getAsseCollege(name) : getCollege(department),
      instructor: canonicalProfessorName(String(record.Instructor || "Unassigned")),
      room: String(record.ROOM || "-").trim(),
      roomType: ROOM_TYPE_LAB_PATTERN.test(name) || ROOM_TYPE_LAB_PATTERN.test(sourceName) ? "Lab" as const : "Lecture" as const,
      gender: campusCode.startsWith("F") ? "Female" as const : "Male" as const,
      days,
      startMinute: timing[0],
      endMinute: timing[1],
      maxEnrollment: numberValue(record.MAX_ENRL),
      enrolled: numberValue(record.ENRL),
      available,
      status: available > 0 ? "Open" as const : "Closed" as const,
      session: String(record.SESSION_CODE || "D"),
      semester: String(record["TERM CODE"] ?? "").trim().endsWith("20") ? "S" as const : "F" as const,
      conflicts: [] as ConflictType[],
      conflictDetails: [],
    }];
  });

  if (!courses.length) {
    throw new Error("No scheduled course rows were found in this workbook.");
  }
  return courses;
}

export function recalculateConflicts(
  courses: ScheduleCourse[],
  semester: "F" | "S" = "F",
  rules: {
    blockRules?: readonly BlockConflictRule[];
    prerequisiteRules?: readonly PrerequisitePair[];
  } = {},
) {
  const activeBlockRules = rules.blockRules ?? blockConflictRules;
  const activePrerequisiteRules = rules.prerequisiteRules ?? prerequisitePairs;
  const updated = courses.map((course) => ({
    ...course,
    name: canonicalCourseTitle(course.code, course.name),
    roomType: ROOM_TYPE_LAB_PATTERN.test(course.name) ? "Lab" as const : course.roomType,
    college: getCourseCollege(course),
    instructor: canonicalProfessorName(course.instructor),
    conflicts: [] as ConflictType[],
    conflictDetails: [] as string[],
  }));
  const meetings = new Map<string, Array<[number, ScheduleCourse]>>();

  updated.forEach((course, index) => {
    course.days.forEach((day) => {
      const key = `${course.gender}:${day}`;
      meetings.set(key, [...(meetings.get(key) ?? []), [index, course]]);
    });
  });

  meetings.forEach((entries) => {
    entries.sort(([, first], [, second]) => first.startMinute - second.startMinute);
    entries.forEach(([, first], position) => {
      for (const [, second] of entries.slice(position + 1)) {
        if (second.startMinute >= first.endMinute) break;
        if (second.endMinute <= first.startMinute) continue;
        const sameRecord = first.id === second.id && first.code === second.code && first.section === second.section;
        if (sameRecord) continue;
        const crossListed =
          first.code !== second.code &&
          hasPhysicalRoom(first) &&
          first.room === second.room &&
          hasAssignedInstructor(first) &&
          first.instructor === second.instructor &&
          first.startMinute === second.startMinute &&
          first.endMinute === second.endMinute &&
          first.days.length === second.days.length &&
          first.days.every((day) => second.days.includes(day));
        if (crossListed) continue;

        const reasons: ConflictType[] = [];
        if (hasAssignedInstructor(first) && first.instructor === second.instructor) reasons.push("instructor");
        if (hasPhysicalRoom(first) && first.room === second.room) reasons.push("room");
        if (isPrerequisitePair(first, second, activePrerequisiteRules)) reasons.push("prerequisite");
        const firstSemester = first.semester ?? semester;
        const secondSemester = second.semester ?? semester;
        if (firstSemester === secondSemester && isBlockConflict(first, second, firstSemester, activeBlockRules)) reasons.push("block");
        reasons.forEach((reason) => {
          if (!first.conflicts.includes(reason)) first.conflicts.push(reason);
          if (!second.conflicts.includes(reason)) second.conflicts.push(reason);
          const firstDetail = `${reason}: ${second.name} (${second.code}) · ${second.instructor} · Section ${second.section}`;
          const secondDetail = `${reason}: ${first.name} (${first.code}) · ${first.instructor} · Section ${first.section}`;
          if (!first.conflictDetails?.includes(firstDetail)) first.conflictDetails?.push(firstDetail);
          if (!second.conflictDetails?.includes(secondDetail)) second.conflictDetails?.push(secondDetail);
        });
      }
    });
  });

  const roomCapacities = roomCapacityMap(updated);
  updated.forEach((course) => {
    const roomCapacity = roomCapacities.get(`${course.gender}|${course.room}`) ?? course.maxEnrollment;
    if (course.enrolled > roomCapacity) {
      course.conflicts.push("capacity");
      course.conflictDetails?.push(`capacity: ${course.enrolled} enrolled / ${roomCapacity} inferred seats`);
    }
  });
  return updated;
}

function getCourseCollege(course: ScheduleCourse): ScheduleCourse["college"] {
  const department = course.code.split(" ")[0];
  return department === "ASSE" ? getAsseCollege(course.name) : getCollege(department);
}

// Canonical cross-listed codes from Cross_Listed_Codes.csv.
const CROSS_LISTED_CODE_MAP: Record<string, string> = {
  "COSC 3351": "COSC 3351",
  "SOEN 3351": "COSC 3351",
  "AINT 3351": "COSC 3351",
  "COSC 4376": "COSC 4376",
  "AINT 4376": "COSC 4376",
  "SOEN 4315": "ITAP 4315",
  "ITAP 4315": "ITAP 4315",
  "COEN 4398": "ITAP 4315",
  "COSC 4371": "COSC 4371",
  "AINT 4371": "COSC 4371",
  "COSC 3361": "COEN 3361",
  "SOEN 3361": "COEN 3361",
  "AINT 3361": "COEN 3361",
  "COEN 3361": "COEN 3361",
  "COSC 4373": "AINT 4373",
  "AINT 4373": "AINT 4373",
  "COSC 3332": "COSC 3332",
  "SOEN 2332": "COSC 3332",
  "AINT 3332": "COSC 3332",
  "COSC 4372": "COSC 4372",
  "AINT 4372": "COSC 4372",
  "SOEN 4371": "SOEN 4371",
  "ITAP 4371": "SOEN 4371",
  "COSC 4352": "SOEN 3314",
  "SOEN 3314": "SOEN 3314",
  "COSC 3354": "CSEC 3354",
  "AINT 3354": "CSEC 3354",
  "CSEC 3354": "CSEC 3354",
  "COSC 3357": "COSC 3357",
  "AINT 3357": "COSC 3357",
  "ITAP 4362": "ITAP 4362",
  "CSEC 4377": "ITAP 4362",
  "ITAP 2431": "ITAP 2431",
  "CSEC 2431": "ITAP 2431",
  "ITAP 3431": "CSEC 3431",
  "CSEC 3431": "CSEC 3431",
  "COSC 4361": "COSC 4361",
  "SOEN 4361": "COSC 4361",
  "AINT 4361": "COSC 4361",
  "ITAP 4361": "COSC 4361",
  "CSEC 4361": "COSC 4361",
  "COEN 4361": "COSC 4361",
  "COSC 4365": "COSC 4365",
  "AINT 4311": "COSC 4365",
  "COSC 4461": "COSC 4461",
  "SOEN 4461": "COSC 4461",
  "COSC 4380": "COSC 4380",
  "AINT 4380": "COSC 4380",
  "ITAP 4376": "ITAP 4376",
  "CSEC 4376": "ITAP 4376",
  "SOEN 4313": "SOEN 4313",
  "ITAP 4316": "SOEN 4313",
  "SOEN 4312": "SOEN 4312",
  "ITAP 3315": "SOEN 4312",
  "COSC 4393": "COSC 4393",
  "ITAP 4393": "COSC 4393",
  "COEN 4393": "COSC 4393",
  "COSC 3411": "ITAP 3411",
  "ITAP 3411": "ITAP 3411",
  "COSC 2312": "SOEN 2312",
  "SOEN 2312": "SOEN 2312",
  "ITAP 2312": "SOEN 2312"
};

// The built-in map above is an offline fallback. App.tsx replaces it with the
// mapping served from Cross_Listed_Codes.csv (GET /api/cross-listed-codes).
let activeCrossListedMap: Record<string, string> = CROSS_LISTED_CODE_MAP;
const normalizeCode = (code: string) => code.trim().toUpperCase().replace(/\s+/g, " ");

export function setCrossListedCodeMap(map: Record<string, string>) {
  const served = Object.fromEntries(
    Object.entries(map ?? {})
      .filter(([original, final]) => typeof original === "string" && typeof final === "string" && original.trim() && final.trim())
      .map(([original, final]) => [normalizeCode(original), final.trim()])
  );
  // Never lose the built-in mapping: an empty or partial response from the server must not switch merging off.
  activeCrossListedMap = { ...CROSS_LISTED_CODE_MAP, ...served };
}

// [CROSS-LISTED] Merged code lookup, fully in the browser (data from the two Cross_Listed_Codes CSV files).
// Order: this semester's rows -> the general rows -> the built-in / served map -> the code itself.
type CrossListedRow = { merged: string; titleKey: string; semester: string };
const semesterRowsByCode = new Map<string, CrossListedRow[]>();
const generalRowsByCode = new Map<string, CrossListedRow[]>();
crossListedBySemester.forEach(([code, merged, title, semester]) => {
  const key = normalizeCode(code);
  semesterRowsByCode.set(key, [...(semesterRowsByCode.get(key) ?? []), { merged, titleKey: normalizeCourseTitle(title), semester }]);
});
crossListedCodes.forEach(([code, merged, title]) => {
  const key = normalizeCode(code);
  generalRowsByCode.set(key, [...(generalRowsByCode.get(key) ?? []), { merged, titleKey: normalizeCourseTitle(title), semester: "" }]);
});
// A code that is listed under different titles with different merged codes (COEN 4393: Cloud Computing vs
// Special Topics I Machine Learn) can only be resolved by the title.
const titleSensitiveCodes = new Set<string>();
[semesterRowsByCode, generalRowsByCode].forEach((rowsByCode) => rowsByCode.forEach((rows, code) => {
  const mergedByTitle = new Map<string, Set<string>>();
  rows.forEach((row) => mergedByTitle.set(row.titleKey, (mergedByTitle.get(row.titleKey) ?? new Set<string>()).add(row.merged)));
  const allMerged = new Set(rows.map((row) => row.merged));
  if (mergedByTitle.size > 1 && allMerged.size > 1) titleSensitiveCodes.add(code);
}));
function pickMergedCode(key: string, rows: CrossListedRow[] | undefined, title?: string) {
  if (!rows?.length) return undefined;
  const titleKey = title ? normalizeCourseTitle(title) : "";
  const matches = titleKey ? rows.filter((row) => row.titleKey === titleKey) : [];
  if (matches.length) return matches[0].merged;
  if (titleKey && titleSensitiveCodes.has(key)) return undefined;
  return rows[0].merged;
}

export function canonicalScheduleCode(code: string, title?: string, semester?: string): string {
  const key = normalizeCode(code);
  if (semester) {
    // F / S rows apply to that semester; rows without a semester apply to every semester. "M" rows are for
    // views that combine several semesters, not for one semester's schedule.
    const rows = (semesterRowsByCode.get(key) ?? []).filter((row) => row.semester === semester || row.semester === "");
    const fromSemester = pickMergedCode(key, rows, title);
    if (fromSemester) return fromSemester;
  }
  const general = pickMergedCode(key, generalRowsByCode.get(key), title);
  if (general) return general;
  return activeCrossListedMap[key] ?? code;
}

// Original (pre-merge) code of each grouped record, so a group only merges when it really spans different codes.
const originalCodes = new WeakMap<ScheduleCourse, string>();

function groupCrossListed(courses: ScheduleCourse[]) {
  const grouped = new Map<string, ScheduleCourse[]>();
  courses.forEach((originalCourse) => {
    const code = canonicalScheduleCode(originalCourse.code, originalCourse.name, originalCourse.semester);
    const course = { ...originalCourse, code, name: canonicalCourseTitle(code, originalCourse.name) };
    originalCodes.set(course, originalCourse.code);
    // Same canonical course + campus + title + meeting pattern + room + instructor = one meeting.
    // The section number is NOT part of the key: cross-listed codes usually carry different section numbers.
    const key = [
      code,
      course.gender,
      normalizeCourseTitle(course.name),
      [...course.days].sort().join(","),
      course.startMinute,
      course.endMinute,
      course.room,
      course.instructor,
    ].join("|");
    grouped.set(key, [...(grouped.get(key) ?? []), course]);
  });
  return [...grouped.values()];
}

const spansSeveralCodes = (records: ScheduleCourse[]) =>
  new Set(records.map((record) => originalCodes.get(record) ?? record.code)).size > 1;

export function mergeCrossListedCourses(courses: ScheduleCourse[]): ScheduleCourse[] {
  return groupCrossListed(courses).flatMap((records) => {
    const first = records[0];
    // Only meetings listed under different cross-listed codes are merged; anything else stays as-is
    // (still carrying the canonical code, so filters and display agree).
    if (records.length === 1 || !spansSeveralCodes(records)) return records;
    const available = records.reduce((sum, record) => sum + record.available, 0);
    return {
      ...first,
      id: records.map((record) => record.id).join(" / "),
      maxEnrollment: records.reduce((sum, record) => sum + record.maxEnrollment, 0),
      enrolled: records.reduce((sum, record) => sum + record.enrolled, 0),
      available,
      status: available > 0 ? ("Open" as const) : ("Closed" as const),
      conflicts: [...new Set(records.flatMap((record) => record.conflicts))],
      conflictDetails: [...new Set(records.flatMap((record) => record.conflictDetails ?? []))],
    };
  });
}

/** Number of merged groups (cross-listed meetings that collapse into one card). */
export function countCrossListedMerges(courses: ScheduleCourse[]) {
  return groupCrossListed(courses).filter((records) => records.length > 1 && spansSeveralCodes(records)).length;
}

export function findCrossListedGroups(courses: ScheduleCourse[]): CrossListedGroup[] {
  const grouped = new Map<string, ScheduleCourse[]>();
  courses.forEach((course) => {
    if (!hasPhysicalRoom(course) || !hasAssignedInstructor(course)) return;
    const key = [
      course.gender,
      [...course.days].sort().join(","),
      course.startMinute,
      course.endMinute,
      course.room,
      course.instructor,
      normalizeCourseTitle(course.name),
    ].join("|");
    grouped.set(key, [...(grouped.get(key) ?? []), course]);
  });

  return [...grouped.entries()]
    .filter(([, records]) => new Set(records.map((course) => course.code)).size > 1)
    .map(([key, records]) => ({ key, campus: records[0].gender, courses: records }))
    .sort((a, b) => a.courses[0].code.localeCompare(b.courses[0].code));
}