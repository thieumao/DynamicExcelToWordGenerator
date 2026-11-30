"""Template preparation: compile markers, inspect placeholders, resolve bindings."""

from __future__ import annotations

import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from docgen.application.workbook import suggest_identifier
from docgen.domain.data.values import normalize_label
from docgen.domain.diagnostics import Category, Issue, Severity, make_issue
from docgen.domain.mapping.context import ContextSchema, build_schema
from docgen.domain.profile.models import FieldType, MissingPolicy, Profile, TemplateSpec, UnitKind
from docgen.infrastructure.fs.safety import UnsafeFileError, ZipLimits, check_zip
from docgen.infrastructure.word.charts import find_charts
from docgen.infrastructure.word.inspector import (
    TemplateInspection,
    compile_template,
    inspect_compiled,
)
from docgen.infrastructure.word.repeat import repeat_rows
from docgen.infrastructure.word.spots import KIND_BLANK, Spot, SpotOptions, process_spots


@dataclass(slots=True)
class PreparedTemplate:
    spec: TemplateSpec
    source: Path
    compiled: bytes
    inspection: TemplateInspection
    bindings: dict[str, str] = field(default_factory=dict)
    """placeholder name -> context path (explicit or auto-resolved)."""
    unbound: list[str] = field(default_factory=list)
    unknown_paths: list[str] = field(default_factory=list)
    spots: list[Spot] = field(default_factory=list)
    """Form inputs found in the document (content controls, form fields, blanks)."""
    repeats: dict[str, dict[str, str]] = field(default_factory=dict)
    """list path -> {placeholder name: path inside an item ('' = the item, '#' = 1, 2, 3 …)} for
    table rows repeated once per item."""
    charts: dict[str, tuple[str, list[str]]] = field(default_factory=dict)
    """chart part -> (list path, item fields: categories / X first, then one per series)."""


def spot_options(spec: TemplateSpec) -> SpotOptions:
    m = spec.marker
    return SpotOptions(
        content_controls=m.content_controls, form_fields=m.form_fields, blanks=m.blanks, blank_min=m.blank_min
    )


def resolve_template_path(profile_dir: Path, spec: TemplateSpec) -> Path:
    path = Path(spec.file)
    return path if path.is_absolute() else (profile_dir / path)


def auto_bind(name: str, schema: ContextSchema) -> str | None:
    """Map a mail-merge style name ('Họ tên', 'employee_code') to a context path."""
    candidates = sorted(p for p in schema.paths if "[]" not in p)
    if name in schema.paths:
        return name

    def norm(text: str) -> str:
        return normalize_label(text, accents=True).replace("_", "").replace(" ", "").replace(".", "")

    target = norm(name)
    full = [p for p in candidates if norm(p) == target]
    if len(full) == 1:
        return full[0]
    last = [p for p in candidates if norm(p.rsplit(".", 1)[-1]) == target]
    if len(last) == 1:
        return last[0]
    return None


def prepare_template(
    profile: Profile,
    profile_dir: Path,
    spec: TemplateSpec,
    *,
    unit: UnitKind | None = None,
    schema: ContextSchema | None = None,
) -> tuple[PreparedTemplate | None, list[Issue]]:
    issues: list[Issue] = []
    path = resolve_template_path(profile_dir, spec)
    if not path.is_file():
        issues.append(
            make_issue(
                "template.not_found",
                Severity.ERROR,
                Category.TEMPLATE,
                f"Template file not found: {path}",
                suggestion="Re-import the template on the Templates page or fix 'file'.",
                template=spec.id,
            )
        )
        return None, issues
    try:
        check_zip(path, ZipLimits(max_file_bytes=200 * 1024 * 1024))
        data = path.read_bytes()
        converted = compile_template(data, spec.marker)
        schema = schema or build_schema(profile, unit)
        # Input spots of forms (content controls, legacy form fields, "Label: ....." blanks):
        # detect them, then convert only those bound to data (explicitly, or by exact name
        # for controls/fields). Unbound spots are left exactly as they are.
        options = spot_options(spec)
        detected = process_spots(converted.data, options)
        spot_paths: dict[str, str] = {}
        for spot in detected.spots:
            path_for = spec.bindings.get(spot.name)
            if path_for is None and spot.kind != KIND_BLANK:
                path_for = auto_bind(spot.name, schema)
            if path_for:
                spot_paths[spot.name] = path_for
        filled = process_spots(converted.data, options, fill=lambda s: s.name in spot_paths)
        converted.data = filled.data
        converted.problems.extend(filled.problems)
        inspection = inspect_compiled(converted.data)
    except (UnsafeFileError, OSError, ValueError) as exc:
        issues.append(
            make_issue(
                "template.unreadable",
                Severity.ERROR,
                Category.TEMPLATE,
                f"Cannot read template {path.name}: {exc}",
                template=spec.id,
                name=path.name,
                detail=str(exc),
            )
        )
        return None, issues
    inspection.marker_names = converted.names
    inspection.warnings.extend(converted.problems)
    for err in inspection.errors:
        issues.append(
            make_issue(
                "template.syntax",
                Severity.ERROR,
                Category.TEMPLATE,
                err,
                template=spec.id,
                suggestion="Fix the tag in Word; every {% if %}/{% for %} needs its end tag.",
                detail=err,
            )
        )
    for warning in inspection.warnings:
        issues.append(
            make_issue(
                "template.marker",
                Severity.WARNING,
                Category.TEMPLATE,
                warning,
                template=spec.id,
                detail=warning,
            )
        )

    image_fields = {f.name for f in profile.fields if f.type is FieldType.IMAGE}
    for sp in filled.spots:
        if sp.filled and sp.subtype == "picture" and spot_paths[sp.name] not in image_fields:
            issues.append(
                make_issue(
                    "template.picture_not_image",
                    Severity.WARNING,
                    Category.PLACEHOLDER,
                    f"Picture input '{sp.name}' is bound to '{spot_paths[sp.name]}', which is not an "
                    "image field; its text is shown instead of a picture",
                    suggestion="Bind it to a field of type 'image' (the Excel cell holds the picture "
                    "file name or path).",
                    template=spec.id,
                    placeholder=sp.name,
                    path=spot_paths[sp.name],
                )
            )
    unfilled = [sp for sp in filled.spots if not sp.filled]
    for sp in unfilled:
        if sp.kind != KIND_BLANK:
            issues.append(
                make_issue(
                    "template.spot_unbound",
                    Severity.INFO,
                    Category.PLACEHOLDER,
                    f"Input '{sp.name}' ({sp.kind}) is not bound to any field and stays as it is",
                    suggestion="Bind it on the Templates page if it must be filled from Excel.",
                    template=spec.id,
                    placeholder=sp.name,
                )
            )
    blanks_left = sum(1 for sp in unfilled if sp.kind == KIND_BLANK)
    if blanks_left:
        issues.append(
            make_issue(
                "template.blanks_unbound",
                Severity.INFO,
                Category.PLACEHOLDER,
                f"{blanks_left} blank(s) such as 'Label: ......' are not bound and stay empty",
                suggestion="Bind the blanks that must be filled on the Templates page.",
                template=spec.id,
            )
        )
    if not inspection.refs and not inspection.errors and not filled.spots:
        issues.append(
            make_issue(
                "template.no_placeholders",
                Severity.WARNING,
                Category.TEMPLATE,
                f"Template '{spec.id}' contains no placeholders for marker style "
                f"'{spec.marker.style.value}'; it will be copied without data",
                suggestion="Check the marker style (jinja / custom / mergefield) and delimiters.",
                template=spec.id,
                style=spec.marker.style.value,
            )
        )
    prepared = PreparedTemplate(spec, path, converted.data, inspection, spots=list(filled.spots))
    severity = {
        MissingPolicy.ERROR: Severity.ERROR,
        MissingPolicy.WARN: Severity.WARNING,
        MissingPolicy.EMPTY: Severity.INFO,
    }[spec.missing_placeholder]

    # placeholder bindings (custom markers / MERGEFIELD / explicit b["..."])
    for name in inspection.binding_names:
        if name in spec.bindings:
            prepared.bindings[name] = spec.bindings[name]
            bound = spec.bindings[name]
            if not schema.knows(bound[:-1] if bound.endswith("[]#") else bound):
                issues.append(
                    make_issue(
                        "template.binding_unknown_path",
                        severity,
                        Category.PLACEHOLDER,
                        f"Placeholder '{name}' is bound to '{spec.bindings[name]}', which the "
                        "profile does not produce",
                        template=spec.id,
                        placeholder=name,
                        suggestion=f"Did you mean {schema.suggestions(spec.bindings[name])}?",
                        path=spec.bindings[name],
                    )
                )
            continue
        guess = auto_bind(name, schema)
        if guess is not None:
            prepared.bindings[name] = guess
            issues.append(
                make_issue(
                    "template.auto_bound",
                    Severity.INFO,
                    Category.PLACEHOLDER,
                    f"Placeholder '{name}' was matched to field '{guess}'",
                    template=spec.id,
                    placeholder=name,
                    path=guess,
                )
            )
            continue
        prepared.unbound.append(name)
        issues.append(
            make_issue(
                "template.unbound_placeholder",
                severity,
                Category.PLACEHOLDER,
                f"Placeholder '{name}' is not bound to any field",
                suggestion="Bind it on the Templates page (bindings) or rename it to a field path.",
                template=spec.id,
                placeholder=name,
            )
        )
    # direct Jinja paths
    root = spec.context_root
    for path_ref in inspection.paths:
        full = f"{root}.{path_ref}" if root and path_ref.split(".")[0] not in ("report", "unit") else path_ref
        if not schema.knows(full):
            prepared.unknown_paths.append(path_ref)
            issues.append(
                make_issue(
                    "template.unknown_placeholder",
                    severity,
                    Category.PLACEHOLDER,
                    f"Placeholder '{path_ref}' is not produced by the profile",
                    suggestion=(
                        f"Did you mean {schema.suggestions(full)}?"
                        if schema.suggestions(full)
                        else "Add a field with this name or fix the placeholder."
                    ),
                    template=spec.id,
                    placeholder=path_ref,
                )
            )
    _repeat_rows(prepared, issues)
    _bind_charts(prepared, schema, issues)
    return prepared, issues


def _chart_fields(headers: list[str], coll: str, schema: ContextSchema) -> list[str] | None:
    """Item fields of *coll* named like the chart's column titles (all of them), else None."""
    if len(headers) < 2:
        return None
    prefix = f"{coll}[]."
    fields = [p[len(prefix) :] for p in schema.paths if p.startswith(prefix) and "." not in p[len(prefix) :]]

    def norm(text: str) -> str:
        return normalize_label(text, accents=True).replace("_", "").replace(" ", "")

    found: list[str] = []
    for header in headers:
        ident = suggest_identifier(header, set())
        if ident in fields:
            found.append(ident)
            continue
        same = [f for f in fields if norm(f) == norm(ident) or norm(f) == norm(header)]
        if len(same) != 1:
            return None
        found.append(same[0])
    return found


def _bind_charts(prepared: PreparedTemplate, schema: ContextSchema, issues: list[Issue]) -> None:
    """Charts whose data columns are named like the columns of one list are drawn per document."""
    try:
        charts = find_charts(prepared.compiled)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile):
        return
    if not charts:
        return
    spec = prepared.spec
    lists = sorted({p.split("[]", 1)[0] for p in schema.paths if "[]." in p})
    for info in charts:
        explicit = spec.bindings.get(info.name)
        candidates = [explicit] if explicit else lists
        matches = [
            (coll, fields) for coll in candidates if (fields := _chart_fields(info.headers, coll, schema))
        ]
        if len(matches) == 1:
            prepared.charts[info.part] = matches[0]
            prepared.bindings.setdefault(info.name, matches[0][0])
            continue
        issues.append(
            make_issue(
                "template.chart_unmatched",
                Severity.WARNING if explicit else Severity.INFO,
                Category.PLACEHOLDER,
                f"Chart '{info.name}' keeps its numbers: its data columns {info.headers} are not "
                + ("all columns of " + explicit if explicit else "the columns of one detail sheet"),
                suggestion="In Word (right click → Edit Data), name the chart's columns like the "
                "columns of the detail sheet (first column = categories / X values).",
                template=spec.id,
                placeholder=info.name,
                columns=", ".join(info.headers),
            )
        )


def _repeat_rows(prepared: PreparedTemplate, issues: list[Issue]) -> None:
    """Table rows bound to a list ('bang.nhat_ky_khoan[].tu_gio') repeat once per item."""
    for name, path in prepared.bindings.items():
        if "[]" in path:
            coll, _, rest = path.partition("[]")
            prepared.repeats.setdefault(coll, {})[name] = rest.lstrip(".")
    if not prepared.repeats:
        return
    spec = prepared.spec
    result = repeat_rows(prepared.compiled, {c: set(names) for c, names in prepared.repeats.items()})
    prepared.compiled = result.data
    for name in result.outside:
        issues.append(
            make_issue(
                "template.list_outside_table",
                Severity.ERROR,
                Category.PLACEHOLDER,
                f"Placeholder '{name}' is bound to a list ({prepared.bindings[name]}) but is not in a "
                "table row; only table rows can repeat once per item",
                suggestion="Put it in a row of a Word table, or bind it to a single value "
                "(a total, the first item…).",
                template=spec.id,
                placeholder=name,
            )
        )
    for names in result.mixed:
        issues.append(
            make_issue(
                "template.list_rows_mixed",
                Severity.ERROR,
                Category.PLACEHOLDER,
                f"One table row uses values of several lists ({names}); a row can repeat for one list",
                suggestion="Use one list per table row.",
                template=spec.id,
                placeholder=names,
            )
        )
