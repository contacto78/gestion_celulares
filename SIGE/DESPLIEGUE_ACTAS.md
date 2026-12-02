# Actas de Entrega en Supabase y Vercel

Esta actualización se preparó sobre `contacto78/gestion_celulares`, commit `dd73983`. En Vercel, la raíz del proyecto es `SIGE`.

## Preparar una vista previa

1. En Vercel, comprueba en el despliegue actual el repositorio, el commit y la raíz del proyecto. Exporta el Excel operativo completo desde el origen autorizado, incluidas las hojas de usuarios, inventario, asignaciones, movimientos y actas. La exportación habitual del panel puede omitir columnas y hojas, y el Excel de GitHub es una plantilla sin historial. Conserva el respaldo en un lugar privado e inventaría los PDF originales por acta.
2. Crea o selecciona un Supabase de pruebas. Aplica en orden los dos archivos de `supabase/migrations/`. La primera migración crea el catálogo y el bucket privado `actas-entrega`. La segunda crea el almacenamiento versionado del libro operativo. Usa una copia de prueba con los datos personales sustituidos cuando sea posible.
3. Configura `SUPABASE_URL`, `SUPABASE_SERVICE_ROLE_KEY` (JWT `service_role` de servidor), `SIGE_SECRET_KEY` (valor aleatorio estable de al menos 32 caracteres) y `SIGE_WORKBOOK_STORAGE=supabase` en el entorno **Preview** de Vercel. Define las dos variables de Supabase también en el terminal autorizado para la carga. Mantén los valores de las claves en la configuración privada de cada entorno.
4. Desde `SIGE`, instala `requirements.txt` y ejecuta la validación y carga del libro. La opción `--apply` escribe una vez y falla si el libro ya está inicializado.

   ```sh
   python Gestion_Celular/seed_workbook.py /ruta/privada/libro.xlsx
   python Gestion_Celular/seed_workbook.py /ruta/privada/libro.xlsx --apply
   ```

5. Importa las actas históricas con el procedimiento de abajo. Despliega la rama de trabajo como **Preview** y ejecuta las pruebas. Conserva la URL actual de producción durante toda esta etapa.

## Recuperar y regenerar actas

Si el proyecto empieza desde cero, usa el siguiente comando en lugar de cargar el respaldo completo. La plantilla solo aporta los encabezados. El comando solicita la contraseña fuera del chat y crea una única cuenta administradora. En un arranque sin historial, omite la importación de actas.

```sh
python Gestion_Celular/seed_workbook.py Gestion_Celular/Base_Datos_Celulares.xlsx --fresh-admin administrador --apply
```

Usa una copia inmutable del Excel y el mismo identificador de origen en todos los reintentos. La simulación lista cada acta con su hoja, fila, UUID y estado, sin conectarse a Supabase.

```sh
python Gestion_Celular/migrate_actas.py /ruta/privada/libro.xlsx --origin respaldo-validado
```

Cuando se conserva un PDF como archivo, relaciona su ruta con el UUID del documento mediante un manifiesto JSON privado. Las rutas son relativas al manifiesto o absolutas. Si el Excel contiene un PDF Base64 completo, el importador lo reconoce cuando el nombre identifica una sola acta y hay una sola copia para ese nombre. Los nombres repetidos requieren un manifiesto que identifique el original de cada registro.

```json
{
  "aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee": {
    "original": "pdf-originales/acta-0001.pdf"
  },
  "ffffffff-aaaa-4bbb-8ccc-dddddddddddd": {
    "snapshot": {
      "nombre": "Persona de Ejemplo",
      "dni": "00000000",
      "fecha_entrega": "02/12/2026",
      "cargo": "Analista",
      "modelo": "Equipo de prueba",
      "imei": "111111111111111",
      "estado_equipo": "Equipo nuevo",
      "celular": "999999999",
      "operador": "Operador de prueba"
    }
  }
}
```

Completa `snapshot` exclusivamente con datos históricos verificados. El importador también puede encontrar una asignación histórica si el número de equipo, nombre, DNI y fecha identifican una sola asignación contemporánea con todos los campos. Los casos ambiguos o incompletos quedan para revisión. Una copia regenerada se identifica en el PDF y se guarda por separado. Si luego aparece el original, el sistema lo muestra primero y conserva la copia regenerada.

```sh
python Gestion_Celular/migrate_actas.py /ruta/privada/libro.xlsx --origin respaldo-validado --manifest /ruta/privada/manifest.json
python Gestion_Celular/migrate_actas.py /ruta/privada/libro.xlsx --origin respaldo-validado --manifest /ruta/privada/manifest.json --apply
```

Un administrador puede regenerar actas elegibles desde el listado. Para regenerar en lote tras revisar la simulación, añade `--regenerate` al comando con `--apply`. Compara los totales con el respaldo y registra los casos pendientes de revisión. El visor admite PDF de hasta 4 MB, de acuerdo con los límites de respuesta de Vercel.

## Pruebas previas a producción

```sh
python -m unittest discover -s tests -v
```

En la vista previa, verifica los perfiles **Consulta**, **Usuario Asignador** y **Administrador**, así como la redirección al inicio de sesión para usuarios anónimos. Consulta puede abrir, Asignador puede generar y Administrador puede regenerar. Comprueba que un enlace público directo al bucket deniegue el PDF y que el navegador conserve el nombre con tildes. Prueba dos actas con el mismo nombre, una original firmada, un PDF ausente, una regeneración y un registro histórico incompleto. Reinicia o vuelve a desplegar la vista previa y vuelve a abrir las mismas actas.

Valida inicio y cierre de sesión, inventario, asignaciones, recuperación, mantenimiento, bajas, movimientos, administración de usuarios e importación y exportación. Verifica que los cambios sobrevivan a otro despliegue y que, ante escrituras concurrentes, una solicitud desactualizada reciba el aviso de conflicto. Revisa los conteos del respaldo y los que devuelve la aplicación.

## Producción y hostname

Cuando la vista previa esté aprobada, acuerda una ventana de corte, toma el último respaldo autorizado y pausa las escrituras mientras se carga y concilia la copia definitiva. Repite la configuración con el Supabase aprobado para **Production** y valida el despliegue antes de abrirlo a usuarios. Conserva la URL actual para la comprobación de producción. Mantén un respaldo previo y el despliegue anterior para reversión. Si hay escrituras tras el corte, respalda y concilia esas versiones antes de regresar a un despliegue antiguo.

En **Vercel → proyecto → Settings → Domains**, prueba la asignación de `invcel.phi-five.vercel.app` con acceso al equipo propietario. Vercel asigna direcciones gestionadas con base en el nombre del proyecto, y es necesario comprobar que acepta el hostname exacto con dos etiquetas antes de anunciarlo. Si Vercel lo rechaza, acuerda otro hostname antes de asignarlo. Cuando figure como activo, verifica HTTPS, la redirección a `/login`, el inicio de sesión y la apertura de actas en la nueva dirección. Los usuarios pueden necesitar iniciar sesión de nuevo porque la sesión se vincula al hostname.

[Dominios de Vercel](https://vercel.com/docs/domains/working-with-domains/add-a-domain) · [URLs generadas por Vercel](https://vercel.com/docs/deployments/generated-urls) · [Límites de funciones](https://vercel.com/docs/functions/limitations) · [Buckets privados de Supabase](https://supabase.com/docs/guides/storage/buckets/fundamentals)
