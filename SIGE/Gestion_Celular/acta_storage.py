"""Private acta catalogue and immutable PDF objects."""

import json
import os
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlsplit
from urllib.request import Request, urlopen


class StorageError(RuntimeError):
    pass


class ActaStorage:
    def __init__(self):
        self.url = os.environ.get("SUPABASE_URL", "").rstrip("/")
        self.key = os.environ.get("SUPABASE_SERVICE_ROLE_KEY", "")
        if urlsplit(self.url).scheme != "https" or not self.key:
            raise StorageError("Configura Supabase Storage para utilizar las actas.")

    def request(self, path, method="GET", data=None, headers=None, missing_ok=False):
        # The legacy service_role JWT authorizes the server only.
        request = Request(self.url + path, data, {
            "apikey": self.key, "Authorization": "Bearer " + self.key, **(headers or {}),
        }, method=method)
        try:
            with urlopen(request, timeout=12) as response:
                return response.read()
        except HTTPError as exc:
            if missing_ok:
                try:
                    error = json.loads(exc.read())
                except ValueError:
                    error = {}
                if exc.code == 404 or (
                    exc.code == 400 and str(error.get("statusCode")) == "404"
                ):
                    return None
            raise StorageError(f"El servicio de actas respondió con un error ({exc.code}).") from exc
        except (URLError, TimeoutError) as exc:
            raise StorageError("No se pudo conectar al servicio de actas.") from exc

    def records(self):
        records = []
        while True:
            query = urlencode({"order": "id.asc", "limit": 500, "offset": len(records)})
            page = json.loads(self.request("/rest/v1/actas_entrega_catalogo?" + query))
            records.extend(page)
            if not page:
                return sorted(records, key=lambda record: record["created_at"], reverse=True)

    def record(self, acta_id):
        values = json.loads(self.request("/rest/v1/actas_entrega?" + urlencode({"id": "eq." + str(acta_id)})))
        return values[0] if values else None

    def reserve(self, record):
        self.request("/rest/v1/actas_entrega?on_conflict=id", "POST",
                     json.dumps(record).encode(), {
                         "Content-Type": "application/json",
                         "Prefer": "resolution=ignore-duplicates,return=minimal",
                     })

    def add_snapshot(self, acta_id, snapshot):
        query = urlencode({"id": "eq." + acta_id, "snapshot": "is.null"})
        self.request("/rest/v1/actas_entrega?" + query, "PATCH",
                     json.dumps({"snapshot": snapshot}).encode(), {"Content-Type": "application/json"})

    def pdf(self, acta_id, kind):
        return self.request(f"/storage/v1/object/authenticated/actas-entrega/{acta_id}/{kind}.pdf", missing_ok=True)

    def upload(self, acta_id, kind, pdf):
        if not pdf.startswith(b"%PDF-") or b"%%EOF" not in pdf[-2048:] or len(pdf) > 4_000_000:
            raise ValueError("El archivo debe ser un PDF válido de hasta 4 MB.")
        try:
            self.request(f"/storage/v1/object/actas-entrega/{acta_id}/{kind}.pdf", "POST", pdf, {
                "Content-Type": "application/pdf", "Cache-Control": "max-age=0", "x-upsert": "false",
            })
        except StorageError:
            if self.pdf(acta_id, kind) != pdf:
                raise
