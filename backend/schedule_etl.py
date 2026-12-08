import csv
import io
import re
import pandas as pd
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / 'data'
OUTPUT_DIR = BASE_DIR / 'output'

female_file = DATA_DIR / 'femalefall.csv'
male_file = DATA_DIR / 'malefall.csv'
nom_file = DATA_DIR / 'Nomenclature.csv'
merge_file = DATA_DIR / 'Cross_Listed_Codes.csv'


def validate_input_files(*paths):
    missing = [str(path) for path in paths if not Path(path).is_file()]
    if missing:
        raise FileNotFoundError('Required input files missing:\n' + '\n'.join(missing))
    print('PASS: All input files found')

SCHEDULE_KEYS = [
    'term_code', 'camp_code', 'sequence_number', 'course_title',
    'atiming', 'sat', 'sun', 'mon', 'tue', 'wed', 'thu', 'room', 'instructor'
]
NUMERIC_COLUMNS = ['max_enrl', 'enrl', 'avail']
CODE_COLUMNS = ['COSC', 'SOEN', 'AINT', 'ITAP', 'CSEC', 'COEN']


def extract(female_file_name, male_file_name):
    female_df = pd.read_csv(female_file_name, header=1, dtype=str)
    male_df = pd.read_csv(male_file_name, dtype=str)
    return female_df, male_df


def transform_general(female_df, male_df, nom_file_name):
    female_df = female_df.dropna(how='all')
    male_df = male_df.dropna(how='all')
    male_df = male_df[male_df['TERM CODE'] != 'TERM CODE']
    df = pd.concat([female_df, male_df], ignore_index=True)
    df = df.rename(columns={
        'TERM CODE': 'term_code', 'CRN': 'crn', 'CAMP CODE': 'camp_code',
        'COURSE CODE': 'course_code', 'SEQUENCE NUMBER': 'sequence_number',
        'COURSE Title': 'course_title', 'MAX_ENRL': 'max_enrl',
        'ENRL': 'enrl', 'AVAIL': 'avail', 'SESSION_CODE': 'session_code',
        'ATIMING': 'atiming', 'SAT': 'sat', 'SUN': 'sun', 'MON': 'mon',
        'TUE': 'tue', 'WED': 'wed', 'THU': 'thu', 'ROOM': 'room',
        'Instructor': 'instructor'
    })
    df = df.apply(lambda col: col.str.strip() if col.dtype == 'object' else col)
    df['instructor'] = df['instructor'].replace('NAME NOT FOUND FOR PIDM:', 'Unassigned').str.title()
    df = df[~df['course_title'].isin([
        'Intermediate Enhanced Learning', 'Advance Enhanced Learning', 'Advance Exit Exam'
    ])].copy()
    for col in NUMERIC_COLUMNS:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype('int32')
    df['weekly_contact_hr'] = pd.to_numeric(
        df['weekly_contact_hr'], errors='coerce'
    ).fillna(0.0)

    nom_df = pd.read_csv(nom_file_name, dtype=str)
    nom_df = nom_df.apply(lambda col: col.str.strip() if col.dtype == 'object' else col)
    # Prevent an accidental one-to-many join from duplicating enrollment.
    duplicate_nom = nom_df.duplicated(['course_code', 'original_course_title'], keep=False)
    if duplicate_nom.any():
        raise ValueError('Nomenclature.csv has duplicate course_code + original_course_title keys')
    df = df.merge(
        nom_df[['course_code', 'original_course_title', 'unified_course_title']],
        how='left', left_on=['course_code', 'course_title'],
        right_on=['course_code', 'original_course_title'], validate='many_to_one'
    )
    df['course_title'] = df['unified_course_title'].combine_first(df['course_title'])
    return df.drop(columns=['unified_course_title', 'original_course_title'])


def load_mapping(merge_file_name):
    mapping = pd.read_csv(merge_file_name, dtype=str)
    mapping = mapping.apply(lambda col: col.str.strip() if col.dtype == 'object' else col)
    required = {'final_course_code', 'course_title', *CODE_COLUMNS}
    missing = required - set(mapping.columns)
    if missing:
        raise ValueError(f'Missing mapping columns: {sorted(missing)}')
    if mapping['final_course_code'].isna().any():
        raise ValueError('Cross-listed mapping contains a blank final_course_code')
    pairs = []
    for _, row in mapping.iterrows():
        for col in CODE_COLUMNS:
            code = row[col]
            if pd.notna(code) and code:
                pairs.append((code, row['final_course_code']))
        # The canonical code should also map to itself.
        pairs.append((row['final_course_code'], row['final_course_code']))
    code_map = pd.DataFrame(pairs, columns=['original_code', 'final_course_code'])
    conflicts = code_map.groupby('original_code')['final_course_code'].nunique()
    conflicts = conflicts[conflicts > 1]
    if not conflicts.empty:
        raise ValueError(f'Conflicting final codes for: {conflicts.index.tolist()}')
    return mapping, dict(code_map.drop_duplicates('original_code').values)


def transform_merge(df, merge_file_name):
    _, code_map = load_mapping(merge_file_name)
    df = df.copy()
    df['original_course_code'] = df['course_code']
    df['course_code'] = df['course_code'].map(code_map).fillna(df['course_code'])

    # Include unified course_code: two unrelated courses must not merge merely
    # because their title, schedule, room, and instructor happen to match.
    group_keys = ['course_code'] + SCHEDULE_KEYS
    merged = df.groupby(group_keys, as_index=False, dropna=False).agg({
        'max_enrl': 'sum', 'enrl': 'sum', 'avail': 'sum',
        'crn': 'first', 'session_code': 'first',
        'weekly_contact_hr': 'first'
    })
    merged = merged[[
        'term_code', 'crn', 'camp_code', 'course_code', 'sequence_number',
        'course_title', 'max_enrl', 'enrl', 'avail', 'session_code',
        'atiming', 'sat', 'sun', 'mon', 'tue', 'wed', 'thu',
        'room', 'instructor', 'weekly_contact_hr'
    ]]
    return merged


def validate_merge(original_df, merged_df, merge_file_name):
    mapping, code_map = load_mapping(merge_file_name)
    print('\n=== CROSS-LISTED MERGE VALIDATION ===')
    print(f'Original sections: {len(original_df)}')
    print(f'Merged sections:   {len(merged_df)}')
    print(f'Sections combined: {len(original_df) - len(merged_df)}')

    errors = []
    for col in NUMERIC_COLUMNS:
        before, after = int(original_df[col].sum()), int(merged_df[col].sum())
        status = 'PASS' if before == after else 'FAIL'
        print(f'{status}: {col} totals: original={before}, merged={after}')
        if before != after:
            errors.append(f'{col} total changed: {before} -> {after}')

    # Compare every expected merged group with its actual group.
    expected = original_df.copy()
    expected['course_code'] = expected['course_code'].map(code_map).fillna(expected['course_code'])
    keys = ['course_code'] + SCHEDULE_KEYS
    expected_groups = expected.groupby(keys, dropna=False)[NUMERIC_COLUMNS].sum().reset_index()
    actual_groups = merged_df.groupby(keys, dropna=False)[NUMERIC_COLUMNS].sum().reset_index()
    check = expected_groups.merge(actual_groups, on=keys, how='outer',
                                  suffixes=('_expected', '_actual'), indicator=True)
    invalid = check['_merge'].ne('both')
    for col in NUMERIC_COLUMNS:
        invalid |= check[f'{col}_expected'].ne(check[f'{col}_actual'])
    if invalid.any():
        errors.append(f'{int(invalid.sum())} merged groups have missing/incorrect values')
        print('FAIL: Incorrect merged groups (first 10):')
        print(check.loc[invalid, ['course_code', 'course_title', '_merge']].head(10).to_string(index=False))
    else:
        print('PASS: All merged course codes and group totals match the mapping')

    mapped = original_df['course_code'].isin(code_map)
    changed = mapped & original_df['course_code'].ne(original_df['course_code'].map(code_map))
    print(f'Mapped original sections: {int(mapped.sum())}')
    print(f'Sections requiring code changes: {int(changed.sum())}')
    unmapped = sorted(set(original_df.loc[~mapped, 'course_code'].dropna()))
    print(f'Unmapped course codes (left unchanged): {len(unmapped)}')
    if unmapped:
        print('Unmapped examples:', ', '.join(unmapped[:15]))

    # Display mappings that occur in this term, including Cloud Computing.
    examples = original_df.loc[changed, ['course_code']].drop_duplicates().copy()
    examples['final_course_code'] = examples['course_code'].map(code_map)
    if not examples.empty:
        print('\nApplied course-code changes:')
        print(examples.sort_values('course_code').to_string(index=False))

    if errors:
        raise ValueError('Merge validation failed: ' + '; '.join(errors))
    print('RESULT: PASS — merged data follows Cross_Listed_Codes.csv')
    return True


def load(df, output_file=None):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_file = Path(output_file) if output_file is not None else OUTPUT_DIR / 'merged_fall.csv'
    df.to_csv(output_file, index=False)
    print(f'Saved merged schedule to {output_file}')


def run(female_file, male_file, nom_file, merge_file):
    validate_input_files(female_file, male_file, nom_file, merge_file)
    female_df, male_df = extract(female_file, male_file)
    original_df = transform_general(female_df, male_df, nom_file)
    merged_df = transform_merge(original_df, merge_file)
    validate_merge(original_df, merged_df, merge_file)
    load(merged_df)
    return original_df, merged_df


if __name__ == '__main__':
    run(female_file, male_file, nom_file, merge_file)


# ---------------------------------------------------------------------------
# Schedule upload import (CSV / XLSX): parse -> unify titles (Nomenclature.csv) -> type labs ->
# validate -> records per semester and campus; plus the cross-listed merge for GET ...&merge=true
# ---------------------------------------------------------------------------
DAY_COLUMNS = [("Sunday", "SUN"), ("Monday", "MON"), ("Tuesday", "TUE"), ("Wednesday", "WED"), ("Thursday", "THU")]
DEPARTMENT_COLLEGES = {
    "CCES": {"ASSE", "CSEC", "COSC", "GEIT", "ITAP", "SOEN", "COEN", "AINT"},
    "COBA": {"ACCT", "BUSI", "ECON", "FINA", "HRMT", "MISY", "MKDM"},
    "COE": {"GEEN", "MEEN", "EEEN", "CHEN", "CVEN", "PHYS", "CHEM"},
    "COAD": {"ARCH", "COAD", "GDES", "IDES", "FURS", "SUST"},
    "CSHS": {"BIOL", "PSYC", "PHED", "SYST"},
}
LAB_WORDS = re.compile(r"\b(lab|laboratory|studio|clinical|practicum|workshop)\b", re.IGNORECASE)


class ScheduleImportError(ValueError):
    pass


# ---------------------------------------------------------------- titles and codes
def title_key(title) -> str:
    return re.sub(r"\s+", " ", str(title).strip()).lower()


def normalize_course_title(value) -> str:
    """Same comparison key as the frontend: lower case, no 'lab', common abbreviations expanded."""
    text = str(value).lower()
    text = re.sub(r"\blab(oratory)?\b", "", text)
    text = re.sub(r"\barch\b", "architecture", text)
    text = re.sub(r"\bdiff\b", "differential", text)
    text = re.sub(r"\beng'?g\b", "engineering", text)
    text = re.sub(r"\bassu\b", "assurance", text)
    text = re.sub(r"\basse\b", "assessment", text)
    text = text.replace("&", "and")
    return re.sub(r"[^a-z0-9]", "", text)


def normalize_code(code) -> str:
    return re.sub(r"\s+", " ", str(code).strip().upper())


def load_nomenclature(path):
    """-> (code + original title -> unified title, original title -> unified title when unambiguous)."""
    if not path or not Path(path).is_file():
        return {}, {}
    frame = pd.read_csv(path, dtype=str, keep_default_na=False).apply(lambda col: col.str.strip())
    by_code, by_title = {}, {}
    for code, original, unified in zip(frame["course_code"], frame["original_course_title"], frame["unified_course_title"]):
        by_code[(normalize_code(code), title_key(original))] = unified
        by_title.setdefault(title_key(original), set()).add(unified)
    return by_code, {key: next(iter(values)) for key, values in by_title.items() if len(values) == 1}


def unify_title(code, title, nomenclature):
    by_code, by_title = nomenclature
    return by_code.get((normalize_code(code), title_key(title))) or by_title.get(title_key(title)) or title


# Used only when the CSV files do not list a code. The Cloud Computing row of Cross_Listed_Codes.csv has COEN 4393,
# while the schedule and Nomenclature.csv use COEN 4398; correct the CSV and this line is no longer needed.
FALLBACK_CODES = {"COEN 4398": "ITAP 4315"}


class CrossListedMap:
    """Original code -> merged code. A semester's rows win, then the general rows; titles settle ambiguous codes."""

    def __init__(self, general_path=None, semester_path=None):
        self.general = {}   # code -> [(merged, title key)]
        self.semester = {}  # code -> [(merged, title key, semester)]
        if general_path and Path(general_path).is_file():
            frame = pd.read_csv(general_path, dtype=str, keep_default_na=False).apply(lambda col: col.str.strip())
            for _, row in frame.iterrows():
                final, title = row["final_course_code"], normalize_course_title(row["course_title"])
                for code in {final, *[row[col] for col in CODE_COLUMNS if col in row and row[col]]}:
                    self.general.setdefault(normalize_code(code), []).append((final, title))
        if semester_path and Path(semester_path).is_file():
            frame = pd.read_csv(semester_path, dtype=str, keep_default_na=False).apply(lambda col: col.str.strip())
            for _, row in frame.iterrows():
                self.semester.setdefault(normalize_code(row["course_code"]), []).append(
                    (row["merged_course_code"], normalize_course_title(row["course_title"]), row["semester"]))
        self.title_sensitive = set()
        for rows_by_code in (
            {code: [(m, t) for m, t, _ in rows] for code, rows in self.semester.items()}, self.general,
        ):
            for code, rows in rows_by_code.items():
                if len({t for _, t in rows}) > 1 and len({m for m, _ in rows}) > 1:
                    self.title_sensitive.add(code)

    def _pick(self, key, rows, title):
        if not rows:
            return None
        title_k = normalize_course_title(title) if title else ""
        matches = [merged for merged, row_title in rows if title_k and row_title == title_k]
        if matches:
            return matches[0]
        if title_k and key in self.title_sensitive:
            return None
        return rows[0][0]

    def canonical(self, code, title=None, semester=None):
        key = normalize_code(code)
        if semester:
            rows = [(m, t) for m, t, s in self.semester.get(key, []) if s in (semester, "")]
            picked = self._pick(key, rows, title)
            if picked:
                return picked
        return self._pick(key, self.general.get(key), title) or FALLBACK_CODES.get(key) or code


# ---------------------------------------------------------------- reading files
def _read_strict_xlsx(content: bytes) -> dict:
    """Minimal .xlsx reader for files pandas/openpyxl cannot open (Strict Open XML). -> {sheet name: frame}."""
    import zipfile
    import xml.etree.ElementTree as ET

    def local(tag):
        return tag.rsplit("}", 1)[-1]

    try:
        archive = zipfile.ZipFile(io.BytesIO(content))
        names = set(archive.namelist())
        strings = []
        if "xl/sharedStrings.xml" in names:
            for item in ET.fromstring(archive.read("xl/sharedStrings.xml")):
                if local(item.tag) == "si":
                    strings.append("".join(t.text or "" for t in item.iter() if local(t.tag) == "t"))
        relationships = {}
        if "xl/_rels/workbook.xml.rels" in names:
            for rel in ET.fromstring(archive.read("xl/_rels/workbook.xml.rels")):
                relationships[rel.get("Id")] = rel.get("Target")
        sheets = {}
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        for node in workbook.iter():
            if local(node.tag) != "sheet":
                continue
            rid = next((value for key, value in node.attrib.items() if local(key) == "id"), None)
            target = relationships.get(rid, "")
            path = target.lstrip("/") if target.startswith("/") else "xl/" + target
            if path not in names:
                continue
            rows = []
            for row in ET.fromstring(archive.read(path)).iter():
                if local(row.tag) != "row":
                    continue
                values = {}
                for cell in row:
                    if local(cell.tag) != "c":
                        continue
                    letters = "".join(ch for ch in cell.get("r", "") if ch.isalpha())
                    column = 0
                    for ch in letters:
                        column = column * 26 + ord(ch.upper()) - 64
                    kind = cell.get("t")
                    text = ""
                    for child in cell:
                        if local(child.tag) == "v":
                            text = child.text or ""
                            if kind == "s" and text.isdigit() and int(text) < len(strings):
                                text = strings[int(text)]
                        elif local(child.tag) == "is":
                            text = "".join(t.text or "" for t in child.iter() if local(t.tag) == "t")
                    values[column - 1] = text
                if values:
                    rows.append([values.get(i, "") for i in range(max(values) + 1)])
            width = max((len(r) for r in rows), default=0)
            sheets[node.get("name")] = pd.DataFrame([r + [""] * (width - len(r)) for r in rows], dtype=str)
        return sheets
    except Exception:
        return {}


def _rows_from_upload(filename: str, content: bytes):
    """-> list of row lists from a CSV or the right worksheet of an Excel workbook."""
    if filename.lower().endswith(".csv"):
        text = content.decode("utf-8-sig", errors="replace")
        return [list(row) for row in csv.reader(io.StringIO(text))]
    try:
        sheets = pd.read_excel(io.BytesIO(content), sheet_name=None, header=None, dtype=str, keep_default_na=False)
    except Exception as exc:
        # Excel's "Strict Open XML" format is not understood by pandas/openpyxl; read it directly.
        sheets = _read_strict_xlsx(content)
        if not sheets:
            raise ScheduleImportError(f"Could not read {filename}: {exc}") from exc

    def has_header(frame):
        return any(str(cell).strip().upper() == "COURSE CODE" for row in frame.values.tolist() for cell in row)

    preferred = [name for name in sheets if str(name).strip().upper() == "CCES"]
    chosen = preferred[0] if preferred else next((name for name, frame in sheets.items() if has_header(frame)), None)
    if chosen is None:
        raise ScheduleImportError("No worksheet with a COURSE CODE header was found.")
    return sheets[chosen].values.tolist()


def _number(value) -> float:
    try:
        number = float(str(value).strip())
        return number if number == number else 0
    except ValueError:
        return 0


def _identifier(value) -> str:
    text = str(value if value is not None else "").strip()
    try:
        return str(int(float(text)))
    except ValueError:
        return text


def _times(value):
    match = re.fullmatch(r"(\d{4}) - (\d{4})", str(value or "").strip())
    if not match:
        return None
    minutes = lambda t: int(t[:2]) * 60 + int(t[2:])
    return minutes(match.group(1)), minutes(match.group(2))


def parse_schedule_upload(filename: str, content: bytes, nomenclature):
    """-> (term code, {"Male": [records], "Female": [records]}). Records match what the app displays."""
    rows = _rows_from_upload(filename, content)
    header_index = next((i for i, row in enumerate(rows) if any(str(c).strip() == "COURSE CODE" for c in row)), None)
    if header_index is None:
        raise ScheduleImportError(f"No COURSE CODE header found in {filename}.")
    headers = [str(c).strip() for c in rows[header_index]]
    terms, by_campus = set(), {}
    for raw in rows[header_index + 1:]:
        row = {headers[i]: (raw[i] if i < len(raw) else "") for i in range(len(headers))}
        if not any(str(v).strip() for v in raw):
            continue
        term = re.sub(r"\.0$", "", str(row.get("TERM CODE", "")).strip())
        if term and term.upper() != "TERM CODE":
            if not re.fullmatch(r"\d{6}", term):
                raise ScheduleImportError(f"Invalid TERM CODE in {filename}: {term}")
            terms.add(term)
        code = str(row.get("COURSE CODE", "")).strip()
        timing = _times(row.get("ATIMING"))
        days = [day for day, column in DAY_COLUMNS if str(row.get(column, "")).strip()]
        if not code or not timing or not days:
            continue
        source_name = str(row.get("COURSE Title", "")).strip()
        name = unify_title(code, source_name, nomenclature)
        department = code.split(" ")[0]
        college = next((c for c, deps in DEPARTMENT_COLLEGES.items() if department in deps), "Other")
        available = _number(row.get("AVAIL"))
        campus = "Female" if str(row.get("CAMP CODE", "")).strip().upper().startswith("F") else "Male"
        by_campus.setdefault(campus, []).append({
            "id": _identifier(row.get("CRN")),
            "code": code,
            "section": _identifier(row.get("SEQUENCE NUMBER")),
            "name": name,
            "college": college,
            "instructor": str(row.get("Instructor") or "Unassigned").strip() or "Unassigned",
            "room": str(row.get("ROOM") or "-").strip(),
            "roomType": "Lab" if LAB_WORDS.search(name) or LAB_WORDS.search(source_name) else "Lecture",
            "gender": campus,
            "days": days,
            "startMinute": timing[0],
            "endMinute": timing[1],
            "maxEnrollment": int(_number(row.get("MAX_ENRL"))),
            "enrolled": int(_number(row.get("ENRL"))),
            "available": int(available),
            "status": "Open" if available > 0 else "Closed",
            "session": str(row.get("SESSION_CODE") or "D").strip() or "D",
            "semester": "S" if term.endswith("20") else "F",
            "conflicts": [],
            "conflictDetails": [],
        })
    if len(terms) != 1:
        raise ScheduleImportError(
            f"Multiple semester codes found in {filename}: {', '.join(sorted(terms))}" if terms else f"No TERM CODE found in {filename}.")
    if not by_campus:
        raise ScheduleImportError("No scheduled course rows were found in this file.")
    return terms.pop(), by_campus


# ---------------------------------------------------------------- merging
def merge_cross_listed(records, cross_listed: CrossListedMap):
    """Meetings of the same course, campus, title, days, times, room and instructor listed under different
    cross-listed codes become one record: enrollment and seats are added up, the merged code is used.
    The section number is deliberately not part of the key."""
    groups = {}
    for original in records:
        code = cross_listed.canonical(original["code"], original["name"], original.get("semester"))
        record = {**original, "code": code}
        key = (code, record["gender"], normalize_course_title(record["name"]), ",".join(sorted(record["days"])),
               record["startMinute"], record["endMinute"], record["room"], record["instructor"])
        groups.setdefault(key, []).append((original["code"], record))
    merged = []
    for members in groups.values():
        originals = {code for code, _ in members}
        rows = [record for _, record in members]
        if len(rows) == 1 or len(originals) < 2:
            merged.extend(rows)
            continue
        available = sum(r["available"] for r in rows)
        merged.append({
            **rows[0],
            "id": " / ".join(str(r["id"]) for r in rows),
            "maxEnrollment": sum(r["maxEnrollment"] for r in rows),
            "enrolled": sum(r["enrolled"] for r in rows),
            "available": available,
            "status": "Open" if available > 0 else "Closed",
            "conflicts": sorted({c for r in rows for c in r.get("conflicts", [])}),
            "conflictDetails": sorted({c for r in rows for c in r.get("conflictDetails", [])}),
        })
    return merged