# Especificación de Seguridad — epiqo ERP

## 1. Invariantes de Datos y RBAC
1. Ningún usuario sin correo verificado (`request.auth.token.email_verified == true`) puede escribir en colecciones del ERP.
2. Un usuario nunca puede auto-asignarse rol `admin`, `editor` o `sucursal` al crear o actualizar su documento `/users/{uid}`; solo un administrador verificado puede promover roles.
3. Los campos confidenciales de costos (`catalog_costs`, `sales_costs`) están físicamente aislados y son legibles únicamente por administradores.
4. Cada archivo Excel en `/excel_files/{fileId}` define su ACL explícita (`visibility`, `viewerUids`, `editorUids`, `viewRoles`, `editRoles`, `allowedBranches`). Los usuarios sin permiso en ese documento no pueden leer sus filas (`/excel_files/{fileId}/sheet_rows/{rowId}`) ni modificar su configuración.
5. Las marcas de tiempo `createdAt` / `updatedAt` deben coincidir estrictamente con `request.time`.
6. Los documentos `/audit_logs/{logId}` son de solo escritura al crear (`append-only`); nadie puede editar o eliminar registros de auditoría.

## 2. "Dirty Dozen" Payloads (Pruebas Adversarias)
1. **Auto-escalación de rol en registro**: `{ uid: attackerUid, email: "x@x.com", displayName: "A", role: "admin", branchId: "SUC-04", active: true }` -> `PERMISSION_DENIED`.
2. **Campo fantasma en usuario**: actualización a `/users/{uid}` agregando `{ isSuperUser: true }` -> `PERMISSION_DENIED`.
3. **Lectura de PII ajena**: usuario `sucursal` leyendo `/users/{otherUid}` -> `PERMISSION_DENIED`.
4. **Lectura de costos por sucursal**: usuario `sucursal` o `viewer` leyendo `/catalog_costs/7501234567890` -> `PERMISSION_DENIED`.
5. **Lectura de costo de venta por sucursal**: usuario `editor` leyendo `/sales_costs/sale_1` -> `PERMISSION_DENIED`.
6. **Modificación de ACL por usuario ajeno**: usuario en `viewerUids` intentando agregarse a `editorUids` en `/excel_files/{fileId}` -> `PERMISSION_DENIED`.
7. **ID Poisoning**: escritura con `fileId` de 300 caracteres o caracteres inválidos (`../admin`) -> `PERMISSION_DENIED`.
8. **Timestamp falsificado**: creación de `/excel_files/{fileId}` con `createdAt` pasado o futuro distinto de `request.time` -> `PERMISSION_DENIED`.
9. **Spoofing de autoría**: creación de `/sales_records/{saleId}` con `createdByUid != request.auth.uid` -> `PERMISSION_DENIED`.
10. **Archivo bloqueado (archivado)**: editor intentando modificar `/excel_files/{fileId}/sheet_rows/{rowId}` cuando `status == 'archived'` -> `PERMISSION_DENIED`.
11. **Eliminación de bitácora**: usuario intentando `delete` sobre `/audit_logs/{logId}` -> `PERMISSION_DENIED`.
12. **Consulta masiva sin filtro**: usuario intentando `list` en `/users` sin ser administrador -> `PERMISSION_DENIED`.
