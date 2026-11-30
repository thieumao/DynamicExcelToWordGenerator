# Data mapping design and profile reference (schema v1)

A **customer profile** describes everything that differs between customers. Code never contains
customer-specific sheet names, columns or placeholders. Profiles are YAML (or JSON) files validated
by Pydantic (`src/docgen/domain/profile/models.py`); the JSON Schema can be exported with
`docgen profile schema -o profile.schema.json` for editor auto-completion.

Complete working examples: `samples/customer_a/profile.yaml` (Jinja templates, 5 sheets, chained
lookups, one-to-many) and `samples/customer_b/profile.yaml` (Vietnamese headers, header on row 4,
composite key, `<<...>>` markers, MERGEFIELDs) and `samples/customer_c/profile.yaml` (an existing
Word form whose blanks, content controls and form fields are bound to fields).

> YAML note: DocGen reads YAML with **YAML 1.2 booleans** – only `true`/`false` are booleans.
> `yes`, `no`, `on`, `off`, `Y`, `N` stay text (PyYAML's default YAML 1.1 rules would silently turn
> them into booleans and break keys such as `on:` or code tables such as `{Y: Có, N: Không}`).

## 1. Top-level structure

```yaml
schema_version: 1                 # migrations upgrade older files automatically
profile: {id: customer_a, name: "Customer A", version: 3, locale: vi_VN, description: ""}
formatting: {...}                 # locale defaults for dates, numbers, currency, booleans
excel: {...}                      # sheets, columns, header detection, formula policy
relationships: [...]              # how sheets link to each other
fields: [...]                     # scalar output values
collections: [...]                # lists (one-to-many) with per-item fields
aggregations: [...]               # sum/count/join/... over related rows
group_fields: [...]               # values computed per group (unit: group/dataset)
validation: [...]                 # data rules
templates: [...]                  # Word templates, markers, bindings, section behaviour
merge: {...}                      # merge order and options
generation: {...}                 # unit kind (record/group/dataset), output kind, policies
output: {...}                     # file name patterns, conflict policy
```

## 2. Excel

```yaml
excel:
  primary: emp                         # id of the sheet whose rows drive generation
  formula_policy: cached_required      # cached_required | cached_warn | raw_formula | skip_check
  header_matching: {casefold: true, strip_accents: false, collapse_whitespace: true}
  csv_encodings: [utf-8-sig, utf-16, cp1258]
  sheets:
    - id: emp                          # stable logical id used everywhere else
      match: {name: Employees, aliases: ["Nhân viên"], regex: null, index: null}
      header: {mode: auto, row: null, rows: 1, scan_rows: 30, joiner: " ", fill_merged: true}
      data: {start_row: null, end_row: null, stop_after_blank_rows: 0, skip_blank_rows: true}
      key: [employee_id]               # optional: declared primary key
      columns:
        - {id: employee_id, header: EmployeeID, aliases: ["Mã NV"], position: null,
           type: string, required: true}
```

* **Sheet matching** – exact name, aliases, case/space-insensitive name, regex, then 1-based index.
  Unknown sheets produce an error listing the available sheets and close matches.
* **Header detection** (`mode: auto`) scores the first `scan_rows` rows: expected header/alias hits
  (weighted ×10), number of text cells, label uniqueness, and whether the next row looks like data.
  Titles and blank rows above the header are skipped. `mode: fixed` + `row` overrides;
  `mode: none` means headerless (columns by `position`). `rows: 2` combines multi-row headers,
  forward-filling merged cells (`"Thông tin" + "Họ tên" → "Thông tin Họ tên"`).
* **Column binding** – by header/aliases (normalised: NFC, trimmed, collapsed spaces, case-folded,
  optionally accent-insensitive), else by `position` (`"C"` or `3`). Several matching headers →
  ambiguity error unless `position` disambiguates. A missing required column is an error with
  "did you mean" suggestions; a missing optional column yields empty values and a warning.
* **Types** – `auto` keeps Excel's value; `string`, `integer`, `decimal` (locale-aware text parsing:
  `1.234.567,5`), `date`, `datetime`, `boolean` (Có/Không, yes/no, x, 1/0). Conversion failures are
  errors with sheet/row/column; the cell becomes *untrusted* (see §6).
* **Only declared columns are kept** (projection); blank rows are skipped; original Excel row numbers
  are retained for diagnostics.

### Formula policy

openpyxl never calculates formulas. DocGen reads the *cached* result Excel stored when saving.

| Policy | Behaviour |
|---|---|
| `cached_required` (default) | Formula cell without a stored result → error; records using it fail. |
| `cached_warn` | Same detection, but warning; value is empty. |
| `raw_formula` | Value is the formula text (`=SUM(A1:A3)`), for documentation use cases. |
| `skip_check` | No formula scan (fastest). Use only when the customer guarantees no formulas. |

Detection is a streamed scan of the sheet XML (`<f>` elements), preceded by a byte-level check so
sheets without formulas cost almost nothing. If the workbook requests `fullCalcOnLoad` and contains
formulas, a warning says stored results may be stale. `.xls` and `.csv` have no formula information
(.xls exposes only results). Recalculating requires Excel or LibreOffice and is deliberately not
done automatically.

### General-information sheets (`layout: key_value`)

Construction workbooks keep the project details once, as *label | value* lines:

```yaml
    - id: ct
      match: {name: "Thông tin công trình"}
      layout: key_value          # default: table
      columns:
        - {id: ten_cong_trinh, header: "Tên công trình"}       # header = the label
        - {id: khoi_cong, header: "Ngày khởi công", type: date}
```

Each line whose first filled cell is text is a label; its value is the next filled cell to the
right. Title lines and notes are ignored, and a trailing `:` is dropped. The sheet becomes **one
record**. Formula cells are checked like in tables, and issues name the exact cell (`B7`).
Combine it with a relationship without keys (below).


Labels written anywhere in a line, e.g. signers listed as 'name | role' below a title in capitals:

```yaml
    - id: tt
      match: {name: DATA}
      layout: key_value
      columns:
        - {id: tvgs, header: ĐẠI DIỆN TƯ VẤN GIÁM SÁT}          # the company, right of the title
        - {id: tvgs_ten, header: Tư vấn giám sát viên, section: ĐẠI DIỆN TƯ VẤN GIÁM SÁT,
           value_side: left}                                       # the name, left of the role
        - {id: tvgs_cv, header: Tư vấn giám sát viên, section: ĐẠI DIỆN TƯ VẤN GIÁM SÁT,
           value_side: label}                                      # the role text itself
        - {id: kt2, header: Cán bộ kỹ thuật, section: ĐẠI DIỆN NHÀ THẦU THI CÔNG,
           value_side: left, occurrence: 2}                        # the second line with this role
```

`section` limits the search to the lines below that title, up to the next title used by another
column. The values are found by stable texts (title, role), so names can change and lines can be
inserted. The quick start writes such columns for blocks it recognises (a title in capitals
followed by two-text 'name | role' lines).

## 3. Relationships (lookups)

```yaml
relationships:
  - id: emp_dept
    from: emp                    # source sheet
    to: dept                     # target sheet
    keys:                        # one pair = simple key, several pairs = composite key
      - {from: department_id, to: department_id}
    cardinality: many_to_one     # one_to_one | many_to_one | one_to_many
    match: unique                # first | unique | all   (default: unique, or all for one_to_many)
    on_missing: error            # error | warn | default | ignore (default ignore for one_to_many)
    on_duplicate: error          # error | warn            (only with match: unique)
    default: "(không rõ)"        # value used when on_missing: default
    empty_key_is_missing: false  # an empty foreign key normally means "no relation"
    key_normalize: {trim: true, casefold: false, numeric_text: true, strip_leading_zeros: false,
                    strip_accents: false}
    filter: "status == 'Active'" # expression over target row columns
    sort: [{by: valid_from, order: desc}]
```

* **Indexes** – one hash index per relationship and job (`dict[key tuple → row list]`), built once,
  so each lookup is O(1).
* **Key normalisation** – `numeric_text` makes Excel's `101`, `101.0` and the text `"101"` equal while
  keeping `"007"` distinct from `7` (unless `strip_leading_zeros`).
* **Duplicates are never resolved silently.** With `match: unique` duplicate keys are reported at
  index time (all row numbers). A record hitting a duplicated key gets an error and **no value**
  (`on_duplicate: error`), or a warning and the first row in sheet/sort order (`warn`).
  `match: first` is an explicit, documented choice of the first row.
* **Cardinality** – `one_to_many` returns all matching rows (for collections/aggregations).
* **Without keys** – `keys: []` (or no `keys`) links every row to the target sheet's only row:
  general information such as the project details (`{id: r_ct, from: dm, to: ct}`). If the sheet
  has no data row or several rows, the issue is `lookup.single_row_missing` /
  `lookup.single_row_expected`; no row is picked silently. With `one_to_many` every row gets all
  rows of the target (e.g. the same list of participants in every record).

## 4. Output rules

Every output has a dotted `name` (`employee.department.name`), producing a nested context.
Names must not start with reserved roots (`report`, `unit`, `group`, `records`, `first`, `b`,
`template`, `loop`, `item`, `this`) or with a sheet/relationship id.

### Fields – exactly one value source

```yaml
fields:
  - {name: employee.code, source: employee_id}                  # column of the base sheet
  - {name: employee.dept, path: emp_dept.name}                  # relationship chain → column
  - {name: employee.manager, path: emp_dept.dept_mgr.name}      # multi-level lookup
  - {name: employee.projects_text, path: emp_proj.project, aggregate: join, separator: "; "}
  - {name: employee.contact, coalesce: [email, emp_dept.email]} # first non-empty across sheets
  - {name: employee.label, expr: "employee.full_name ~ ' (' ~ employee.code ~ ')'"}
  - {name: employee.kind, const: "Chính thức"}
  - name: employee.level
    when:                                                      # conditional mapping
      - {if: "emp.grade >= 5", value: "Cao cấp"}
      - {if: "emp.grade >= 3", expr: "'Chuyên viên ' ~ emp.grade"}
      - {else: "Nhân viên"}
    type: string                       # optional final type conversion (also: image)
    transforms: [trim, title_case, {format_currency: {symbol: "VNĐ"}}]
    default: "—"                       # used when the value is empty
    required: true                     # empty after default → error
```

A `path` whose chain passes a one-to-many relationship must declare `aggregate`
(`join | first | last | count | count_distinct | sum | min | max | avg | list`); otherwise the
validator reports an error, because a scalar placeholder would otherwise receive a list.

### Collections (repeating data)

```yaml
collections:
  - name: employee.projects
    relationship: emp_proj               # or a chain "a.b" ending in one_to_many
    filter: "item.hours > 0"             # expression over the item row (item.<column>)
    sort: [{by: hours, order: desc}]     # item field or target column
    limit: 20
    distinct_by: [name]
    fields:                              # evaluated with the target sheet as base
      - {name: name, source: project}
      - {name: client, path: proj_client.name}   # lookups continue from the item row
    collections: []                      # nested lists are allowed
    aggregations: []
```

In Word: `{%tr for p in employee.projects %} … {{ p.name }} … {%tr endfor %}`.

Without writing tags: bind a placeholder of a table row to an item path with `[]`
(`bindings: {"Từ giờ": "bang.nhat_ky_khoan[].tu_gio"}`; `bang.nhat_ky_khoan[]#` = 1, 2, 3 …).
The row – or the run of adjacent rows bound to the same list – is repeated once per item
(`infrastructure/word/repeat.py`); see WORD_PROCESSING_DESIGN §3.

### Aggregations

```yaml
aggregations:
  - {name: employee.total_hours, relationship: emp_proj, op: sum, of: hours,
     filter: "item.billable == 'Y'", transforms: [{format_number: {decimals: 1}}], default: "0"}
  - {name: employee.project_count, relationship: emp_proj, op: count}
```

### Group fields (unit: group / dataset)

Evaluated once per group with `group`, `records` and `first` in scope:

```yaml
group_fields:
  - {name: dept_total, expr: "records | sum(attribute='employee.salary_value')"}
```

## 5. Expressions

Expressions are **Jinja expressions** evaluated in an immutable sandbox (no Python `eval`):

* Names: the base sheet id gives the current row (`emp.grade`), computed fields by full path
  (`employee.full_name`), `report.*`, and in collections `item.*`, `this.*`, `parent.*`.
* Operators: `== != < <= > >= and or not in ~ + - * / // %`, inline `a if cond else b`.
* Filters: every transform (`| title_case`, `| format_date('%d/%m/%Y')`) plus Jinja built-ins.
* Functions: `coalesce()`, `concat_ws(sep, …)`, `today()`, `now()`, `date(y, m, d)`,
  `days_between(a, b)`, `num(x)`, `empty(x)`.
* Mapping keys win over Python attributes: a column named `items` or `keys` works as expected.
* Private attributes and Python internals are blocked by the sandbox; expressions longer than 2,000
  characters are rejected.

## 6. Determinism, dependencies, traceability

* **Dependency graph** – references in `expr`/`when` create edges to the fields they use
  (`employee.label` depends on `employee.full_name`). Evaluation follows a topological order with
  declaration order as the tie-breaker, so results never depend on dict/set ordering.
* **Cycle detection** – cycles are reported with their path (`out.a -> out.b -> out.a`), including
  self-references; such a profile cannot be used for generation.
* **Traceability** – each field records its source cells (`Departments!B5 [DepartmentName]`,
  including cells read by expressions/conditions) and the steps applied
  (`emp_dept: Employees -> Departments rows [5] -> trim -> title_case`). Shown on the Preview page,
  in the Mapping designer test panel and by `docgen preview --trace`.
* **Untrusted cells** – formula cells without stored results and cells that failed type conversion
  are tracked; any field that reads one produces a record-level issue, so documents are never built
  from unverified values silently.

## 7. Transforms

| Category | Transforms |
|---|---|
| Text | `trim`, `collapse_spaces`, `upper`, `lower`, `title_case`, `capitalize`, `replace{old,new}`, `regex_replace{pattern,repl}`, `regex_extract{pattern,group}`, `slice{start,end}`, `pad_left{width,char}`, `pad_right`, `prefix{text}`, `suffix{text}`, `strip_accents` |
| Type | `to_string`, `to_int`, `to_decimal`, `to_date{format}`, `to_bool` |
| Format | `format_time{format}` (Excel times, `8h30`, `8:30` → `08 giờ 30` with `%H giờ %M`), `format_date{format}`, `format_datetime`, `format_number{decimals,…}`, `format_currency{symbol,decimals,position}`, `format_percent`, `format_bool{true,false}`, `number_to_words_vi{suffix,capitalize}` |
| Logic | `default{value}`, `map_values{mapping,default,keep_unmapped}` |
| Lists | `split`, `join`, `lines`, `first`, `last`, `count`, `sum`, `unique` |
| Numbers/dates | `round{decimals}`, `multiply{by}`, `add{value}`, `add_days{days}` |

| Check boxes | `checkbox_symbol{checked,unchecked}` (☒/☐), `checkbox_value` (1/0) – used automatically for bound Word check boxes |

Formatting defaults come from `formatting:` (`dd/mm/yyyy`, `1.234.567,5`, `15.000.000 ₫`).
Parameters are validated statically (unknown transform, unknown/missing parameter, invalid choice).

## 7a. Templates: markers, input spots and bindings

```yaml
templates:
  - id: phieu
    file: templates/PhieuThongTin.docx      # copied into the profile; the original is never changed
    marker:
      style: jinja                          # jinja | custom (open/close) | mergefield
      content_controls: true                # also detect Word content controls
      form_fields: true                     # ... legacy FORMTEXT / FORMCHECKBOX fields
      blanks: true                          # ... "Label: ......" blanks and empty label/value cells
      blank_min: 5                          # minimum dots/underscores for a blank (3-50)
    bindings:                               # name in the document -> field path
      "Họ và tên": nhan_vien.ho_ten         # blank after the label "Họ và tên:"
      "tháng": nhan_vien.sinh_thang         # first "tháng ....."; the second one is "tháng (2)"
      phong_ban: nhan_vien.phong_ban        # content control with tag "phong_ban"
      KetHon: nhan_vien.ket_hon             # legacy check box form field
```

`bindings` serves custom markers, MERGEFIELDs and input spots alike. Content controls and form
fields whose name matches a field are bound automatically. Blanks are bound only explicitly, and
unbound inputs are left exactly as they are in the customer's document (see
[WORD_PROCESSING_DESIGN.md](WORD_PROCESSING_DESIGN.md#forms-supplied-as-is-input-spots)).

## 8. Generation units and modes

```yaml
generation:
  unit: record          # record | group | dataset
  output: merged        # separate | merged | both
  group_by: [employee.department.name]   # unit: group
  filter: "employee.status != 'Nghỉ việc'"
  sort: [{by: employee.code}]
  error_policy: collect # collect | fail_fast
  max_errors: 1000
  workers: auto
  verify_output: true
```

| Mode | Settings |
|---|---|
| A – single document | `unit: record`, one selected row (`--rows 5` / Records field) |
| B – batch documents | `unit: record`, `output: separate` |
| C – grouped document | `unit: group`, `group_by: [...]` → templates use `group.*`, `records`, `first` |
| D – merged document | several templates, `output: merged` (any unit; `unit: dataset` = everything in one) |
| E – batch merged | `unit: record` or `group`, `output: merged` |

## 8a. Profiles made by the quick start

The quick start (`application/quickstart.py`) writes an ordinary profile; it can be refined in the
advanced pages. Its naming:

| Item | Id / path |
|---|---|
| List sheet (one row = one set of documents) | sheet `ds`, fields `dong.<column>` |
| General-information sheets | sheets `tt1`, `tt2`… (`layout: key_value`), relationships `r_tt1`… without keys, fields `chung.<label>` |
| Lookup sheets | sheets `tc1`…, one relationship `r_<code column>` per code column, fields `tra.<code column>.<column>` |
| Detail sheets (several rows per row of the list) | sheets `ct1`…, relationship `r_ct1` (`one_to_many`, through a column with the same title, e.g. *Tên cọc*), collection `bang.<sheet>` with item fields; `bang.<sheet>[]#` (line number), aggregations `tong.<sheet>.<column>` (sum, keeps the column's number format) and `dem.<sheet>` (count) when used |
| Variants (created only when used) | dates: `…_bang_chu` (ngày … tháng … năm …), `…_ngay`, `…_thang`, `…_nam`, `…_hom_truoc` (the day before), `…_hom_truoc_bang_chu`; times: `…_gio` (08 giờ 30), `…_gio_phut` (08 giờ 30 phút), `…_h` (08h 30'), `…_h_lien` (08h30'); numbers ≥ 1000: `…_bang_chu`, integers: `…_phan_cach` (1.234.567); file names `*.png/jpg…`: `type: image`; markers written in capitals: `…_in_hoa` (`upper`) |
| Templates | id from the file name, marker style detected (`custom <<…>>`, `mergefield` or `jinja`), `bindings` = the user's choices, `missing_placeholder: empty` (unmatched inputs were left empty on purpose) |
| Output | `merged_filename: "{unit.index:02d} - {dong.<name column>}.docx"`; forms as their own files in a folder per row: `individual_filename: "<row name>/{template.name}.docx"` (`{template.position:02d} - ` added when the Word file names are not numbered); optional `combined_filename`; `pdf: merged` when PDF copies are wanted |

How the sheets are recognised (checked against a real contractor workbook made for printing one
pile at a time):

- **List:** the biggest table whose header row holds real titles (not codes, numbers, times or
  values found again below), with a column naming each row, that is neither a page computed from
  other sheets (more than 30 % of its cells are formulas reading other sheets) nor the details of
  another table.
- **Headers:** a sparse row of group names right above the header prefixes its columns
  (`Xe 1 ▸ BIỂN SỐ`); a header starting with '-' continues the one before; repeated Excel headers
  are bound by column letter (`position`).
- **General information:** a sheet of 'label | value' lines, or at least three `Label:` lines in a
  sheet that also holds other tables (not inside a detected table, not in a page with ≥ 10 merged
  ranges). Values whose formula reads the list sheet – directly or through other formula cells – are
  right for the row selected in Excel only and are left out (and named in the wizard).
- **Lookups:** a unique column of another sheet contains at least 80 % of the values of a list
  column. Sequences 1, 2, 3… (STT) are never treated as codes; numbers, dates and times only link
  through columns of the same name.
- **Details:** a column with the same title as a list column, whose values repeat and are all found
  in the list (covering at least half of the list's values), and that is not a code of a lookup.

## 8b. Numbers as Excel shows them

Numbers read from cells with a number format keep it (`ExcelFloat` / `ExcelInt` in
`domain/data/excel_format.py`; the format is the most common one of the column, or the cell's own
for general-information sheets). The renderer writes them with that format and the profile's
separators: `0.00` → `4,76`, `#,##0.000` → `1.938,165`, `"Phụ lục số "00` → `Phụ lục số 02`,
accounting formats, three sections, percent, thousands scaling. Arithmetic gives plain numbers;
sums of a column with one format keep it. Without a format, floats are written with at most 15
significant digits (no `4,760000000000001`). Dates, fractions and scientific formats keep the
previous behaviour.

The loader also reports (one warning per column):

- `excel.volatile_formula`: RAND, RANDBETWEEN, RANDARRAY, NOW, TODAY – the value changes at every
  recalculation, so documents may not match an earlier print;
- `excel.number_as_date`: a date before 1 March 1900, i.e. a number formatted as a date by mistake.

## 9. Output naming

```yaml
output:
  merged_filename: "{employee.department.name}/HoSo_{employee.code}_{report.generated_at:%Y%m%d}.docx"
  individual_filename: "{template.id}_{employee.code}.docx"
  subfolder: null
  on_conflict: suffix   # suffix | skip | error | overwrite
  max_path_length: 240
```

`combined_filename` (optional, e.g. `"Tổng hợp - {profile.name}.docx"`) additionally merges every
generated document, in unit order, into one file to print (each document keeps its own sections).
The Generate page and the CLI (`--combined` / `--no-combined`) can switch it for one run. If it
fails, a warning is reported and the separate documents are kept.

`/` in the *pattern* creates sub-folders; `/` or `\` inside *values* is replaced so data cannot
create folders. Names are sanitised for Windows (reserved names such as `CON`, invalid characters,
trailing dots/spaces), Unicode NFC, shortened with a hash suffix when the path is too long. Existing
files are never overwritten unless `on_conflict: overwrite`; even then two units of one job never
overwrite each other, and a file locked by Word is written next to it with a numbered name.
