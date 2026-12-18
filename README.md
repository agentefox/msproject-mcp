# msproject-mcp

Servidor MCP para Claude Desktop que controla **Microsoft Project 2024** por COM (la misma vía que las macros VBA). Hecho en C# (.NET 10, Windows).

## Herramientas (30)

| Grupo | Herramientas |
|---|---|
| Proyecto | `project_status`, `project_open`, `project_new` (calendario lun-vie, lun-sab o 7 días, feriados), `project_save` (con respaldo .bak), `project_close`, `project_activate`, `project_info_set` |
| Tareas | `tasks_list` (filtros y paginado), `task_get`, `tasks_upsert` (lote), `tasks_delete`, `links_set` |
| Recursos | `resources_list`, `resources_upsert`, `assign` |
| Importar | `pdf_read_schedule` (Gantt vectorial en PDF a filas con fechas), `excel_read`, `s10_read` (presupuesto y ACU de S10) |
| Construir | `schedule_build` (cronograma completo en un lote desde una especificación JSON) |
| Control | `progress_update`, `baseline_save`, `progress_report` (plan vs. real y SPI por fase), `scurve` (Excel con gráfico), `critical_path`, `reschedule` (update, compress, fast_track, shift, siempre en copia) |
| Calidad y salida | `validate`, `resource_histogram` (Excel con gráfico), `format_sinco`, `export_pdf`, `tasks_export_excel` |

## Rendimiento

- Todo el COM corre en un único hilo STA.
- Las operaciones por lote desactivan el refresco de pantalla y el cálculo automático, y recalculan una sola vez.
- Avance, curva S e histograma leen las tareas en una sola pasada y calculan en memoria con el calendario laboral del proyecto.
- Las respuestas son JSON compacto (sin campos vacíos).

## Compilar e instalar

```powershell
dotnet publish -c Release -o dist
```

Registrar en `claude_desktop_config.json`:

```json
"msproject": { "command": "D:\\MCP\\msproject-mcp\\dist\\MsProjectMcp.exe", "args": [] }
```

## Probar sin Claude

```powershell
node test\mcp-call.cjs llamadas.json
```

`llamadas.json` es un arreglo `[{ "name": "project_status", "arguments": {} }]`; `{ "name": "list" }` lista las herramientas.

## Notas

- Project 2024 crea las tareas nuevas como manuales: el servidor las deja en programación automática.
- `pdf_read_schedule` detecta la escala de tiempo (semanas `05-oct`, `dd/MM`, meses) y su anclaje; en PDF escaneados hay que leer la imagen.
- `s10_read` necesita los reportes de S10 exportados a Excel con el Item como texto (`01.02.03`). Sin el reporte de ACU las partidas quedan en 1 día.
