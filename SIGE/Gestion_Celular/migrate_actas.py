"""Import historical actas from an authoritative workbook without modifying it."""

import argparse
import base64
from collections import Counter, defaultdict
import json
from pathlib import Path
from uuid import NAMESPACE_URL, uuid5

from openpyxl import load_workbook

from acta_storage import ActaStorage, StorageError
from app_web import acta_filename, clean, fmt_date, render_acta_pdf


SNAPSHOT_FIELDS = {
    "nombre", "dni", "fecha_entrega", "cargo", "modelo", "imei",
    "estado_equipo", "celular", "operador",
}


def rows(workbook, sheet, width):
    if sheet in workbook:
        for index, values in enumerate(
            workbook[sheet].iter_rows(min_row=2, max_col=width, values_only=True), start=2
        ):
            if any(value not in (None, "") for value in values):
                yield index, values


def historical_records(workbook, origin):
    actas = defaultdict(list)
    for row, (_, equipment, kind, name, dni, date, filename) in rows(workbook, "Actas", 7):
        if clean(kind).casefold() == "entrega":
            actas[clean(name), clean(dni), fmt_date(date), clean(filename)].append((row, clean(equipment)))

    def record(sheet, row, name, dni, date, delivery, filename, user=""):
        return {
            "id": str(uuid5(NAMESPACE_URL, f"sige:actas:{origin}:{sheet}:{row}")),
            "source": "historica", "fecha": fmt_date(date), "fecha_entrega": fmt_date(delivery),
            "nombre": clean(name), "dni": clean(dni), "usuario": clean(user),
            "filename": acta_filename(clean(name)),
        }, clean(filename), f"{sheet}:{row}"

    deliveries = list(rows(workbook, "Actas de Entrega", 6))
    delivery_keys = Counter(
        (clean(name), clean(dni), fmt_date(date), clean(filename))
        for _, (date, _, name, dni, _, filename) in deliveries
    )
    for row, (date, user, name, dni, delivery, filename) in deliveries:
        key = clean(name), clean(dni), fmt_date(date), clean(filename)
        matches = actas.get(key, [])
        equipment = matches.pop()[1] if len(matches) == delivery_keys[key] == 1 else ""
        yield (*record("Actas de Entrega", row, name, dni, date, delivery, filename, user), equipment)
    for (name, dni, date, filename), matches in actas.items():
        # For ambiguous pairs, the delivery sheet remains the reference.
        if delivery_keys[name, dni, date, filename]:
            continue
        for row, equipment in matches:
            yield (*record("Actas", row, name, dni, date, "", filename), equipment)


def historical_snapshot(workbook, record, equipment):
    if not equipment or not record["fecha_entrega"]:
        return None
    matches = []
    for _, row in rows(workbook, "Asignaciones", 15):
        _, eq, name, dni, _, cargo, modelo, imei, condition, phone, carrier, start, end, *_ = row
        if (clean(eq), clean(name), clean(dni)) != (equipment, record["nombre"], record["dni"]):
            continue
        # A same-day assignment is the only automatic match from the old schema.
        if fmt_date(start) != record["fecha_entrega"]:
            continue
        if end and fmt_date(end) == fmt_date(start):
            continue
        matches.append({
            "nombre": clean(name), "dni": clean(dni), "fecha_entrega": record["fecha_entrega"],
            "cargo": clean(cargo), "modelo": clean(modelo), "imei": clean(imei),
            "estado_equipo": clean(condition), "celular": clean(phone), "operador": clean(carrier),
        })
    return matches[0] if len(matches) == 1 and all(matches[0].values()) else None


def reconcile(storage, record, original, regenerate):
    storage.reserve(record)
    saved = storage.record(record["id"])
    if any(saved[key] != value for key, value in record.items() if key != "snapshot"):
        raise ValueError("El registro reservado difiere del respaldo autorizado.")
    if record["snapshot"]:
        storage.add_snapshot(record["id"], record["snapshot"])
        saved = storage.record(record["id"])
        if saved["snapshot"] != record["snapshot"]:
            raise ValueError("Los datos históricos difieren de la copia ya guardada.")
    if original is not None:
        storage.upload(record["id"], "original", original)
        return "Original recuperado"
    if storage.pdf(record["id"], "original") is not None:
        return "Original disponible"
    if storage.pdf(record["id"], "regenerada") is not None:
        return "Copia regenerada disponible"
    if regenerate and saved["snapshot"]:
        storage.upload(record["id"], "regenerada", render_acta_pdf(saved["snapshot"], regenerated=True))
        return "Regenerada"
    return "Pendiente de regenerar" if saved["snapshot"] else "Requiere revisión"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--origin", required=True, help="Identificador fijo del respaldo aprobado.")
    parser.add_argument("--manifest", type=Path, help="JSON con los originales y datos verificados por UUID.")
    parser.add_argument("--apply", action="store_true", help="Escribe en el Supabase configurado.")
    parser.add_argument("--regenerate", action="store_true", help="Regenera actas con datos suficientes.")
    args = parser.parse_args()
    workbook = load_workbook(args.workbook, data_only=True, read_only=True)
    manifest = json.loads(args.manifest.read_text(encoding="utf-8")) if args.manifest else {}
    entries = list(historical_records(workbook, args.origin))
    if set(manifest) - {record["id"] for record, *_ in entries}:
        parser.error("El manifiesto contiene IDs ajenos al respaldo indicado.")
    backups = defaultdict(list)
    for _, (filename, encoded) in rows(workbook, "Actas PDF", 2):
        if filename and encoded:
            backups[clean(filename).casefold()].append(clean(encoded))
    filenames = Counter(filename.casefold() for _, filename, _, _ in entries)
    storage = ActaStorage() if args.apply else None
    failures = 0
    for record, filename, source_row, equipment in entries:
        acta_id = record["id"]
        entry = manifest.get(acta_id, {})
        try:
            snapshot = entry.get("snapshot") or historical_snapshot(workbook, record, equipment)
            if snapshot:
                if (set(snapshot) != SNAPSHOT_FIELDS or not all(isinstance(v, str) and v.strip() for v in snapshot.values())
                        or any(snapshot[k] != record[k] for k in ("nombre", "dni", "fecha_entrega") if record[k])):
                    raise ValueError("Los campos del respaldo histórico no coinciden con el acta.")
            record["snapshot"] = snapshot
            original = None
            if entry.get("original"):
                original = (args.manifest.parent / entry["original"]).read_bytes()
            elif filenames[filename.casefold()] == 1 and len(backups[filename.casefold()]) == 1:
                original = base64.b64decode(backups[filename.casefold()][0], validate=True)
            if original is not None and (
                not original.startswith(b"%PDF-") or b"%%EOF" not in original[-2048:] or len(original) > 4_000_000
            ):
                raise ValueError("El original no es un PDF completo de hasta 4 MB.")
            if storage:
                status = reconcile(storage, record, original, args.regenerate)
            else:
                status = "Original disponible" if original else ("Regenerable" if snapshot else "Requiere revisión")
            print(f"{source_row} {acta_id} {status}")
        except (ValueError, OSError, StorageError) as exc:
            failures += 1
            print(f"{source_row} {acta_id} Error de recuperación ({type(exc).__name__})")
    workbook.close()
    print(f"{len(entries)} actas procesadas. {failures} errores.")
    return int(failures > 0)


if __name__ == "__main__":
    raise SystemExit(main())
