"""Versioned persistence for the existing workbook on Vercel."""

from base64 import b64decode, b64encode
import json

from acta_storage import ActaStorage, StorageError


class WorkbookStorage(ActaStorage):
    path = "/rest/v1/libro_sige"

    def load(self):
        rows = json.loads(self.request(self.path + "?id=eq.1"))
        if not rows:
            raise StorageError("El libro operativo todavía no ha sido cargado.")
        try:
            return rows[0]["version"], b64decode(rows[0]["contenido_base64"], validate=True)
        except ValueError as exc:
            raise StorageError("El libro operativo almacenado no se pudo leer.") from exc

    def initialize(self, content):
        payload = {"id": 1, "contenido_base64": b64encode(content).decode("ascii")}
        self.request(self.path, "POST", json.dumps(payload).encode(), {
            "Content-Type": "application/json", "Prefer": "return=minimal",
        })

    def save(self, version, content):
        payload = {"version": version + 1, "contenido_base64": b64encode(content).decode("ascii")}
        updated = json.loads(self.request(
            f"{self.path}?id=eq.1&version=eq.{version}&select=version", "PATCH",
            json.dumps(payload).encode(), {
                "Content-Type": "application/json", "Prefer": "return=representation",
            },
        ))
        return bool(updated)
