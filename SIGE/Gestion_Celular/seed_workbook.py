"""Validate and initialize the shared SIGE workbook without overwriting it."""

import argparse
from getpass import getpass
from hashlib import sha256
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook

from workbook_storage import WorkbookStorage


REQUIRED_SHEETS = {
    "Inventario", "Inventario Equipos", "Asignaciones", "Movimientos", "Usuarios",
}


def fresh_workbook(source, admin, password=None):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for template_sheet in source:
        sheet = workbook.create_sheet(template_sheet.title)
        sheet.append([cell.value for cell in template_sheet[1]])
        sheet.freeze_panes = "A2"
    if password is not None:
        workbook["Usuarios"].append([admin, "Administrador", sha256(password.encode()).hexdigest()])
        workbook["Usuarios"].cell(2, 1).data_type = "s"
    buffer = BytesIO()
    workbook.save(buffer)
    workbook.close()
    return buffer.getvalue()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--fresh-admin", help="Usa solo los encabezados y crea una cuenta administradora.")
    parser.add_argument("--apply", action="store_true")
    args = parser.parse_args()
    admin = args.fresh_admin.strip() if args.fresh_admin is not None else None
    if admin == "":
        parser.error("Indica el usuario de la cuenta administradora.")
    content = args.workbook.read_bytes()
    with BytesIO(content) as buffer:
        workbook = load_workbook(buffer, read_only=True)
        missing = REQUIRED_SHEETS - set(workbook.sheetnames)
        if missing:
            parser.error("Faltan hojas requeridas: " + ", ".join(sorted(missing)))
        if admin is not None:
            password = None
            if args.apply:
                password = getpass("Contraseña de la nueva cuenta: ")
                if len(password) < 12 or password != getpass("Confirma la contraseña: "):
                    parser.error("La contraseña debe coincidir y tener al menos 12 caracteres.")
            content = fresh_workbook(workbook, admin, password)
        workbook.close()
    if args.apply:
        WorkbookStorage().initialize(content)
        print("Libro operativo inicializado.")
    elif admin is not None:
        print("Plantilla validada. La carga inicial usará únicamente los encabezados.")
    else:
        print("El libro contiene las hojas operativas requeridas.")


if __name__ == "__main__":
    main()
