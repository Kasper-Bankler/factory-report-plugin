"""Build a one-week Word report from hourly pressure/temperature data and an event log."""
import argparse
import csv
import json
import os
import re
import statistics
import tempfile
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path

import matplotlib as mpl
mpl.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches

UTC = timezone.utc
CHANNELS = {
    "pressure_bar": ("Pressure", "bar"),
    "temperature_c": ("Temperature", "°C"),
}
HOURS = 7 * 24


def read_rows(path, columns):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream, strict=True)
        headers = reader.fieldnames or []
        if len(set(headers)) != len(headers) or not set(columns) <= set(headers):
            raise ValueError(f"{path.name} requires unique headers including {', '.join(columns)}")
        for record, row in enumerate(reader, 1):
            if None in row or any(value is None for value in row.values()):
                raise ValueError(f"{path.name} record {record} has the wrong number of fields")
            yield record, row


def timestamp(text):
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:Z|[+-]\d{2}:\d{2})", text):
        raise ValueError(f"Expected ISO timestamp with seconds and UTC offset, got {text!r}")
    return datetime.fromisoformat(text.replace("Z", "+00:00")).astimezone(UTC)


def short_time(value):
    return value.strftime("%d %b %H:%M:%S")


def number(value):
    return format(value.normalize(), "f")


def load_measurements(path, start, end):
    selected, seen_ids, seen_hours, excluded = [], set(), set(), 0
    for record, row in read_rows(path, ["measurement_id", "timestamp", *CHANNELS]):
        instant = timestamp(row["timestamp"])
        if not start <= instant < end:
            excluded += 1
            continue
        key = row["measurement_id"].strip()
        if not key or key in seen_ids or instant in seen_hours:
            raise ValueError(f"{path.name} record {record} needs a unique ID and hour")
        if instant.minute or instant.second:
            raise ValueError(f"{path.name} record {record} is off the hourly UTC grid")
        seen_ids.add(key)
        seen_hours.add(instant)
        item = {"id": key, "timestamp": instant, "record": record}
        for channel in CHANNELS:
            raw = row[channel].strip()
            try:
                item[channel] = Decimal(raw) if raw else None
            except InvalidOperation as exc:
                raise ValueError(f"{path.name} record {record} has invalid {channel}") from exc
            if raw and not item[channel].is_finite():
                raise ValueError(f"{path.name} record {record} has a non-finite {channel}")
        selected.append(item)
    if not selected or not any(r[k] is not None for r in selected for k in CHANNELS):
        raise ValueError("No numeric measurements in the requested week")
    return sorted(selected, key=lambda row: row["timestamp"]), excluded


def load_events(path, start, end):
    events, seen, excluded = [], set(), 0
    for record, row in read_rows(path, ["deviation_id", "timestamp", "description"]):
        instant = timestamp(row["timestamp"])
        if not start <= instant < end:
            excluded += 1
            continue
        key, description = row["deviation_id"].strip(), row["description"].strip()
        if not key or key in seen or not description:
            raise ValueError(f"{path.name} record {record} needs a unique ID and description")
        seen.add(key)
        events.append({"id": key, "timestamp": instant, "text": description, "record": record})
    return sorted(events, key=lambda e: (e["timestamp"], e["id"])), excluded


def summarize(rows, channel):
    observed = [r for r in rows if r[channel] is not None]
    values = [r[channel] for r in observed]
    result = {"n": len(values), "missing_hours": HOURS - len(values), "flags": []}
    if values:
        result.update(median=statistics.median(values), minimum=min(values), maximum=max(values))
    if len(values) >= 4:
        q1, _, q3 = statistics.quantiles(values, n=4, method="inclusive")
        iqr = q3 - q1
        low, high = q1 - Decimal("1.5") * iqr, q3 + Decimal("1.5") * iqr
        result.update(q1=q1, q3=q3, low=low, high=high)
        result["flags"] = [dict(id=r["id"], timestamp=r["timestamp"], value=r[channel],
                                record=r["record"], side="low" if r[channel] < low else "high")
                           for r in observed if r[channel] < low or r[channel] > high]
    return result


def make_plot(rows, stats, start, output):
    hours = [start + timedelta(hours=h) for h in range(HOURS)]
    by_time = {r["timestamp"]: r for r in rows}
    with mpl.rc_context(rc=mpl.rcParamsDefault):
        fig, axes = plt.subplots(2, 1, figsize=(8.4, 4.5), sharex=True)
        fig.subplots_adjust(left=.11, right=.985, bottom=.14, top=.97, hspace=.24)
        for ax, (key, (name, unit)) in zip(axes, CHANNELS.items()):
            values = [float(r[key]) if (r := by_time.get(t)) and r[key] is not None
                      else float("nan") for t in hours]
            ax.plot(hours, values, color="#277078", lw=1.2, marker=".", markersize=2.2)
            flags = stats[key]["flags"]
            ax.scatter([r["timestamp"] for r in flags], [float(r["value"]) for r in flags],
                       marker="D", s=35, c="#a64521", edgecolors="white", linewidths=.6, zorder=3)
            ax.set_ylabel(f"{name} ({unit})")
            ax.spines[["top", "right"]].set_visible(False)
            ax.grid(axis="y", alpha=.20)
            ax.tick_params(labelsize=9)
        axes[-1].set_xlim(hours[0], start + timedelta(days=7))
        axes[-1].set_xticks(hours[::24])
        axes[-1].xaxis.set_major_formatter(mdates.DateFormatter("%a\n%d %b", tz=UTC))
        fig.savefig(output, dpi=180, metadata={"Software": "Weekly factory report"})
        plt.close(fig)


def fill_text(doc, key, text):
    token = "{{" + key + "}}"
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if token in run.text:
                run.text = run.text.replace(token, text)
                return paragraph
    raise ValueError(f"Template field {token} is missing or split across runs")


def fill_table(table, data):
    for values in data:
        cells = table.add_row().cells
        for cell, value in zip(cells, values, strict=True):
            paragraph = cell.paragraphs[0]
            paragraph.style = "Table text"
            paragraph.add_run(str(value))


def write_word(args, evidence, start, end, folder):
    doc = Document(args.template)
    stats, events = evidence["channels"], evidence["events"]
    flags = sorted([(f["timestamp"], key, f) for key in CHANNELS for f in stats[key]["flags"]],
                   key=lambda item: (item[0], item[1]))
    period = f"{start:%d %B %Y} to {end - timedelta(days=1):%d %B %Y} (UTC)"
    fill_text(doc, "NAME", args.name)
    fill_text(doc, "WEEK", period)
    chart = fill_text(doc, "PLOT", "")
    chart.add_run().add_picture(str(folder / "weekly_plot.png"), width=Inches(6.45))
    descriptions = []
    for key, (name, unit) in CHANNELS.items():
        s = stats[key]
        if s["n"]:
            descriptions.append(f"{name} had a median of {number(s['median'])} {unit} "
                                f"and ranged from {number(s['minimum'])} to {number(s['maximum'])} {unit}.")
        else:
            descriptions.append(f"{name} had no readings.")
    fill_text(doc, "DESCRIPTION", " ".join(descriptions))
    fill_text(doc, "COVERAGE", f"Hourly readings available out of {HOURS} expected per channel: "
              f"{stats['pressure_bar']['n']} pressure and {stats['temperature_c']['n']} temperature.")
    fill_text(doc, "MEASUREMENT_SOURCE", args.measurements.name)
    fill_text(doc, "DEVIATION_SOURCE", args.deviations.name)
    rules = []
    for key, (name, unit) in CHANNELS.items():
        s = stats[key]
        if "low" in s:
            rules.append(f"{name} bounds were {number(s['low'])} to {number(s['high'])} {unit}.")
        else:
            rules.append(f"{name} had fewer than four readings and could not be screened.")
    fill_text(doc, "BOUNDS", " ".join(rules))
    noun = "reading" if len(flags) == 1 else "readings"
    fill_text(doc, "FLAG_COUNT", f"The screen flagged {len(flags)} channel {noun}.")
    fill_table(doc.tables[0], [(f["id"], short_time(t), CHANNELS[k][0],
                                f"{number(f['value'])} {CHANNELS[k][1]}", f["side"].title())
                               for t, k, f in flags] or [("—", "—", "—", "—", "—")])
    fill_text(doc, "EVENT_COUNT", f"The log contains {len(events)} "
              + ("entry" if len(events) == 1 else "entries") + " within the reporting week.")
    fill_table(doc.tables[1], [(e["id"], short_time(e["timestamp"]), e["text"]) for e in events]
               or [("—", "—", "No entries in the selected week.")])
    doc.core_properties.author = args.name
    doc.core_properties.title = "Weekly factory report"
    doc.save(folder / "weekly_factory_report.docx")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for option in ("measurements", "deviations", "template", "out"):
        parser.add_argument("--" + option, type=Path, required=True)
    parser.add_argument("--week-start", type=date.fromisoformat, required=True, help="Monday, YYYY-MM-DD (UTC)")
    parser.add_argument("--name", required=True, help="Report preparer")
    args = parser.parse_args()
    if args.week_start.weekday() != 0 or not args.name.strip():
        parser.error("Provide a Monday week start and a nonempty preparer name")
    start = datetime.combine(args.week_start, time.min, tzinfo=UTC)
    end = start + timedelta(days=7)
    try:
        if args.out.exists():
            raise ValueError("Choose a fresh output directory for this draft")
        rows, dropped_m = load_measurements(args.measurements, start, end)
        events, dropped_e = load_events(args.deviations, start, end)
        stats = {key: summarize(rows, key) for key in CHANNELS}
        evidence = {"week_start": start, "exclusive_end": end,
                    "sources": [args.measurements.name, args.deviations.name],
                    "outside_week": {"measurement_rows": dropped_m, "event_rows": dropped_e},
                    "measurements": rows, "channels": stats, "events": events}
        args.out.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=args.out.parent) as temp:
            folder = Path(temp) / "draft"
            folder.mkdir()
            make_plot(rows, stats, start, folder / "weekly_plot.png")
            write_word(args, evidence, start, end, folder)
            (folder / "evidence.json").write_text(json.dumps(evidence, indent=2, allow_nan=False,
                ensure_ascii=False, default=lambda v: number(v) if isinstance(v, Decimal) else v.isoformat()) + "\n", encoding="utf-8")
            os.rename(folder, args.out)
    except (ValueError, OSError, csv.Error) as exc:
        parser.exit(2, f"Report could not be built: {exc}\n")
    print(args.out / "weekly_factory_report.docx")


if __name__ == "__main__":
    main()
