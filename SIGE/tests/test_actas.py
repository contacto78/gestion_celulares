from io import BytesIO
from pathlib import Path
import sys
import unittest
from unittest.mock import patch
from uuid import uuid4

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Gestion_Celular"))

import app_web
from migrate_actas import historical_records, historical_snapshot, reconcile
from seed_workbook import fresh_workbook


SNAPSHOT = dict(nombre="Ana Pérez", dni="00123456", fecha_entrega="02/12/2026",
                cargo="Analista", modelo="Modelo A", imei="111222333444555",
                estado_equipo="Equipo nuevo", celular="999888777", operador="Claro")


class FakeStorage:
    def __init__(self):
        self.documents = {}
        self.files = {}
        self.uploads = 0

    def reserve(self, record):
        self.documents.setdefault(record["id"], record.copy())

    def record(self, acta_id):
        return self.documents.get(str(acta_id))

    def records(self):
        return list(self.documents.values())

    def add_snapshot(self, acta_id, snapshot):
        if self.documents[acta_id]["snapshot"] is None:
            self.documents[acta_id]["snapshot"] = snapshot

    def pdf(self, acta_id, kind):
        return self.files.get((str(acta_id), kind))

    def upload(self, acta_id, kind, pdf):
        self.uploads += 1
        self.files.setdefault((str(acta_id), kind), pdf)


class ActaTests(unittest.TestCase):
    def setUp(self):
        self.storage = FakeStorage()
        self.app = app_web.app
        self.app.config.update(TESTING=True, WORKBOOK_IN_SUPABASE=False)
        self.client = self.app.test_client()
        for patcher in (
            patch.object(app_web, "ActaStorage", return_value=self.storage),
            patch.object(app_web, "current_assignment_snapshot", return_value=SNAPSHOT),
            patch.object(app_web, "sheet_rows", return_value=[
                ["admin", "Administrador"], ["consulta", "Consulta"], ["asignador", "Usuario Asignador"],
            ]),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def session(self, username, role):
        with self.client.session_transaction() as session:
            session.update(user=username, role=role, acta_csrf="token")

    def test_generation_retry_same_name_and_private_open(self):
        self.session("asignador", "Usuario Asignador")
        route = f"/assignments/{SNAPSHOT['imei']}/acta"
        acta_id = str(uuid4())
        data = {"csrf": "token", "acta_id": acta_id}
        first = self.client.post(route, data=data)
        self.assertEqual(first.status_code, 303)
        self.assertEqual(self.client.post(route, data=data).location, first.location)
        self.assertEqual(self.storage.uploads, 1)
        different = self.client.post(route, data={**data, "acta_id": str(uuid4())})
        self.assertNotEqual(different.location, first.location)
        self.session("consulta", "Consulta")
        pdf = self.client.get(first.location)
        self.assertTrue(pdf.data.startswith(b"%PDF-"))
        self.assertTrue(pdf.headers["Content-Disposition"].startswith("inline;"))
        self.assertIn("filename*=UTF-8''ACTA%20DE%20ENTREGA", pdf.headers["Content-Disposition"])
        self.assertEqual(pdf.headers["Cache-Control"], "private, no-store")
        partial = self.client.get(first.location, headers={"Range": "bytes=0-4"})
        self.assertEqual((partial.status_code, partial.data), (206, b"%PDF-"))
        self.assertEqual(self.client.post(route, data=data).status_code, 302)
        self.assertEqual(self.app.test_client().get(first.location).status_code, 302)

    def test_missing_pdf_regeneration_and_recovery_prioritize_original(self):
        acta_id = str(uuid4())
        record = {"id": acta_id, "source": "historica", "snapshot": SNAPSHOT,
                  "filename": app_web.acta_filename(SNAPSHOT["nombre"])}
        self.storage.reserve(record)
        route = f"/actas/documento/{acta_id}"
        self.session("admin", "Administrador")
        self.assertEqual(self.client.get(route).location, "/actas")
        self.assertEqual(self.client.post(route + "/regenerar").status_code, 400)
        self.assertEqual(self.client.post(route + "/regenerar", data={"csrf": "token"}).location, route)
        generated = self.client.get(route).data
        original = app_web.render_acta_pdf(SNAPSHOT)
        self.assertNotEqual(generated, original)
        self.assertEqual(reconcile(self.storage, record, original, True), "Original recuperado")
        self.assertEqual(self.client.get(route).data, original)
        self.assertEqual(self.storage.pdf(acta_id, "regenerada"), generated)

    def test_later_assignments_are_excluded(self):
        wb = Workbook()
        deliveries = wb.active
        deliveries.title = "Actas de Entrega"
        deliveries.append(["Fecha", "Usuario", "Nombre", "DNI", "Fecha entrega", "Documento"])
        deliveries.append(["02/12/2026", "u", "Ana Pérez", "00123456", "02/12/2026", "A.pdf"])
        acts = wb.create_sheet("Actas")
        acts.append(["ID", "Equipo", "Tipo", "Nombre", "DNI", "Fecha", "PDF"])
        acts.append([1, 5, "Entrega", "Ana Pérez", "00123456", "02/12/2026", "A.pdf"])
        assignments = wb.create_sheet("Asignaciones")
        assignments.append(["ID"] * 15)
        row = [1, 5, "Ana Pérez", "00123456", "", "Analista", "Modelo A",
               SNAPSHOT["imei"], "Equipo nuevo", "999888777", "Claro", "03/12/2026", "", "Activo", ""]
        assignments.append(row)
        [(record, _, _, equipment)] = historical_records(wb, "prueba")
        self.assertIsNone(historical_snapshot(wb, record, equipment))
        assignments.cell(2, 12, "02/12/2026")
        self.assertEqual(historical_snapshot(wb, record, equipment), SNAPSHOT)
        row[11] = "02/12/2026"
        assignments.append(row)
        self.assertIsNone(historical_snapshot(wb, record, equipment))

    def test_revoked_profile_and_unknown_acta(self):
        acta_id = str(uuid4())
        route = f"/actas/documento/{acta_id}"
        self.session("consulta", "Consulta")
        self.assertEqual(self.client.get(route).status_code, 404)
        self.assertEqual(self.client.post(route + "/regenerar", data={"csrf": "token"}).status_code, 302)
        self.session("usuario_eliminado", "Administrador")
        self.assertEqual(self.client.get("/actas").status_code, 403)
        self.assertEqual(self.client.get(route).status_code, 403)
        self.assertEqual(self.client.post(route + "/regenerar", data={"csrf": "token"}).status_code, 403)

    def test_catalogue_links_to_id_and_shows_status(self):
        acta_id = str(uuid4())
        self.storage.reserve({
            "id": acta_id, "fecha": SNAPSHOT["fecha_entrega"], "usuario": "admin",
            "nombre": SNAPSHOT["nombre"], "dni": SNAPSHOT["dni"],
            "fecha_entrega": SNAPSHOT["fecha_entrega"],
            "filename": app_web.acta_filename(SNAPSHOT["nombre"]), "status": "Original",
        })
        self.session("consulta", "Consulta")
        listing = self.client.get("/actas")
        self.assertEqual(listing.status_code, 200)
        self.assertIn(f"/actas/documento/{acta_id}".encode(), listing.data)
        self.assertIn(b"Original", listing.data)
        self.assertEqual(listing.headers["Cache-Control"], "private, no-store")

    def test_clean_initialization_keeps_headers_and_only_new_admin(self):
        source = Workbook()
        source.active.title = "Usuarios"
        source.active.append(["Usuario", "Rol", "Clave SHA-256"])
        source.active.append(["demo", "Administrador", "hash"])
        inventory = source.create_sheet("Inventario")
        inventory.append(["Equipo"])
        inventory.append(["Dato anterior"])
        workbook = load_workbook(BytesIO(fresh_workbook(source, "admin", "password-test-2026")))
        self.assertEqual(list(workbook["Inventario"].values), [("Equipo",)])
        self.assertEqual(list(workbook["Usuarios"].values), [
            ("Usuario", "Rol", "Clave SHA-256"),
            ("admin", "Administrador", app_web.sha("password-test-2026")),
        ])

    def test_conflicting_workbook_write_does_not_report_success(self):
        wb = Workbook()
        wb.active.title = "Usuarios"
        wb.active.append(["Usuario", "Rol", "Clave SHA-256"])
        wb.active.append(["admin", "Administrador", "hash"])
        buffer = BytesIO()
        wb.save(buffer)
        self.session("admin", "Administrador")
        self.app.config["WORKBOOK_IN_SUPABASE"] = True
        self.addCleanup(self.app.config.update, WORKBOOK_IN_SUPABASE=False)
        with patch.object(app_web, "WorkbookStorage") as storage_class:
            storage = storage_class.return_value
            storage.load.return_value = (3, buffer.getvalue())
            storage.save.return_value = False
            response = self.client.post("/users", data={"usuario": "nuevo", "rol": "Consulta", "clave": "demo"})
            self.assertEqual(response.status_code, 409)
            version, content = storage.save.call_args.args
            self.assertEqual(version, 3)
            self.assertEqual(load_workbook(BytesIO(content))["Usuarios"].cell(3, 1).value, "nuevo")
            with self.client.session_transaction() as session:
                self.assertNotIn("_flashes", session)


if __name__ == "__main__":
    unittest.main()
