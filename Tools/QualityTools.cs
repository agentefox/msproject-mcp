using System.ComponentModel;
using ClosedXML.Excel;
using ModelContextProtocol.Server;
using MsProjectMcp.Core;

namespace MsProjectMcp.Tools;

[McpServerToolType]
public static class QualityTools
{
    static readonly Dictionary<int, string> Constraints = new()
    { [0] = "Lo antes posible", [1] = "Lo más tarde posible", [2] = "Debe comenzar el", [3] = "Debe finalizar el", [4] = "No comenzar antes del", [5] = "No comenzar después del", [6] = "No finalizar antes del", [7] = "No finalizar después del" };

    [McpServerTool(Name = "validate"), Description(
        "Revisa la calidad del cronograma: tareas sin predecesoras o sin sucesoras, restricciones de fecha, duraciones cero que no son hitos, resúmenes con vínculos, " +
        "holgura negativa, adelantos (desfase negativo), programación manual, fechas límite vencidas, tareas sin recursos, recursos sobreasignados y avance mal registrado respecto a la fecha de estado.")]
    public static string Validate(int maxPerCheck = 30) => Sta.Run(() =>
    {
        var p = Pj.Proj; double mpd = Pj.MinPerDay(p);
        var st = Pj.Date(p.StatusDate);
        var issues = new Dictionary<string, List<string>>();
        void Add(string k, dynamic t, string extra = "") { if (!issues.TryGetValue(k, out var l)) issues[k] = l = new(); l.Add($"{(int)t.ID} {(string)t.Name}{(extra != "" ? " (" + extra + ")" : "")}"); }
        var leaves = Pj.Leaves((object)p).ToList();
        var firstStart = leaves.Count > 0 ? leaves.Min(t => Pj.D(t.Start)) : DateTime.MinValue;
        var lastFin = leaves.Count > 0 ? leaves.Max(t => Pj.D(t.Finish)) : DateTime.MinValue;
        foreach (var t in Pj.Tasks((object)p))
        {
            bool sum = t.Summary;
            if (sum) { if (((string)t.Predecessors) != "" || ((string)t.Successors) != "") Add("resumen_con_vinculos", t); continue; }
            bool ms = t.Milestone; var s = Pj.D(t.Start); var f = Pj.D(t.Finish); int pct = Convert.ToInt32(t.PercentComplete);
            if ((string)t.Predecessors == "" && s > firstStart) Add("sin_predecesoras", t);
            if ((string)t.Successors == "" && f < lastFin) Add("sin_sucesoras", t);
            int ct = Convert.ToInt32(t.ConstraintType); if (ct != 0) Add("restricciones", t, Constraints.GetValueOrDefault(ct, ct.ToString()) + " " + Pj.Ds(t.ConstraintDate));
            if (!ms && Convert.ToDouble(t.Duration) == 0) Add("duracion_cero_no_hito", t);
            if (Convert.ToDouble(t.TotalSlack) < 0) Add("holgura_negativa", t, Pj.Days(p, t.TotalSlack) + " d");
            try { if ((bool)t.Manual) Add("programacion_manual", t); } catch { }
            var dl = Pj.Date(t.Deadline); if (dl != null && f > dl) Add("fecha_limite_vencida", t, "límite " + dl.Value.ToString("yyyy-MM-dd"));
            if (!ms && (string)t.ResourceNames == "") Add("sin_recursos", t);
            if ((string)t.Predecessors != "")
                foreach (var d in t.TaskDependencies) if ((int)d.To.ID == (int)t.ID && Convert.ToDouble(d.Lag) < 0) { Add("adelantos_negativos", t, $"de {(int)d.From.ID}: {Pj.Days(p, d.Lag)} d"); break; }
            if (Convert.ToDouble(t.Duration) > 44 * mpd && !ms) Add("duracion_mayor_2_meses", t, Pj.Days(p, t.Duration) + " d");
            if (st != null)
            {
                if (pct > 0 && s > st.Value) Add("avance_en_el_futuro", t);
                if (pct < 100 && f < st.Value) Add("pendiente_antes_de_fecha_estado", t, $"{pct}%");
            }
        }
        var over = new List<string>();
        foreach (var r in p.Resources) if (r != null && (bool)r.Overallocated) over.Add((string)r.Name);
        return new
        {
            tareas = leaves.Count,
            resumen = issues.ToDictionary(k => k.Key, v => v.Value.Count),
            detalle = issues.ToDictionary(k => k.Key, v => v.Value.Take(maxPerCheck).ToList()),
            recursos_sobreasignados = over,
        };
    });

    [McpServerTool(Name = "resource_histogram"), Description(
        "Histograma de horas de trabajo por periodo, agrupado por recurso o por grupo (especialidad). Exporta a Excel con gráfico de columnas apiladas si das xlsxPath. " +
        "Reparte el trabajo de cada asignación por igual en sus días hábiles.")]
    public static string Histogram([Description("recurso | grupo")] string by = "grupo", int intervalDays = 7, string from = "", string to = "", string xlsxPath = "") => Sta.Run(() =>
    {
        var p = Pj.Proj;
        var asg = new List<(string key, DateTime s, DateTime f, double h)>();
        foreach (var t in Pj.Leaves((object)p))
            foreach (var a in t.Assignments)
            {
                string key = by == "recurso" ? (string)a.ResourceName : ((string)a.Resource.Group is var g && g != "" ? g : "(sin grupo)");
                asg.Add((key, Pj.D(a.Start), Pj.D(a.Finish), Convert.ToDouble(a.Work) / 60.0));
            }
        if (asg.Count == 0) throw new Exception("No hay asignaciones de recursos.");
        var d0 = from != "" ? Pj.ParseDate(from) : asg.Min(x => x.s).Date; var d1 = to != "" ? Pj.ParseDate(to) : asg.Max(x => x.f).Date;
        var cal = new WorkCal(p, d0.AddDays(-intervalDays), d1.AddDays(intervalDays * 2));
        var periods = new List<DateTime>(); for (var d = d0; d <= d1; d = d.AddDays(intervalDays)) periods.Add(d);
        var keys = asg.Select(x => x.key).Distinct().OrderBy(k => k).ToList();
        var m = keys.ToDictionary(k => k, _ => new double[periods.Count]);
        foreach (var (key, s, f, h) in asg)
        {
            double tot = cal.Days(s.Date, f.Date.AddDays(1)); if (tot <= 0) tot = 1;
            for (int i = 0; i < periods.Count; i++)
            {
                var ps = periods[i]; var pe = ps.AddDays(intervalDays);
                var a = s.Date > ps ? s.Date : ps; var b = f.Date.AddDays(1) < pe ? f.Date.AddDays(1) : pe;
                if (b > a) m[key][i] += h * cal.Days(a, b) / tot;
            }
        }
        string? saved = null, chartMsg = null;
        if (xlsxPath != "")
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Histograma");
                ws.Cell(1, 1).Value = "Periodo";
                for (int k = 0; k < keys.Count; k++) ws.Cell(1, k + 2).Value = keys[k];
                for (int i = 0; i < periods.Count; i++)
                {
                    ws.Cell(i + 2, 1).Value = periods[i];
                    for (int k = 0; k < keys.Count; k++) ws.Cell(i + 2, k + 2).Value = Math.Round(m[keys[k]][i], 1);
                }
                ws.Column(1).Style.DateFormat.Format = "dd-mmm-yy";
                var hdr = ws.Range(1, 1, 1, keys.Count + 1); hdr.Style.Font.Bold = true; hdr.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E79"); hdr.Style.Font.FontColor = XLColor.White;
                ws.Columns().AdjustToContents();
                Directory.CreateDirectory(Path.GetDirectoryName(xlsxPath)!);
                if (File.Exists(xlsxPath)) Pj.Backup(xlsxPath);
                wb.SaveAs(xlsxPath);
            }
            saved = xlsxPath;
            chartMsg = Charts.AddStackedColumns(xlsxPath, "Histograma", periods.Count + 1, keys.Count + 1, "Horas por " + (by == "recurso" ? "recurso" : "especialidad"));
        }
        return new
        {
            agrupado_por = by, periodo_dias = intervalDays, periodos = periods.Select(d => d.ToString("yyyy-MM-dd")),
            series = keys.ToDictionary(k => k, k => m[k].Select(v => Math.Round(v, 1))),
            picos = keys.ToDictionary(k => k, k => { int i = Array.IndexOf(m[k], m[k].Max()); return new { horas = Math.Round(m[k][i], 1), periodo = periods[i].ToString("yyyy-MM-dd") }; }),
            excel = saved, grafico = chartMsg,
        };
    });

    [McpServerTool(Name = "format_sinco"), Description(
        "Aplica el formato SINCO a la vista Gantt del proyecto activo: barras de resumen azul oscuro, tareas azul, críticas en rojo (opcional), hitos en amarillo SINCO, " +
        "encabezado (empresa, título, fecha de corte), pie, escala de tiempo y hoja horizontal. No guarda: usa project_save después.")]
    public static string FormatSinco(string title = "", string subtitle = "", [Description("semanas | meses | dias")] string timescale = "semanas",
        bool showCritical = true, string summaryColor = "#1F4E79", string taskColor = "#2E75B6", string criticalColor = "#C00000", string milestoneColor = "#F2B705",
        [Description("Texto del pie de página")] string footer = "SINCO Ingeniería y Construcción") => Sta.Run(() =>
    {
        var app = Pj.App; var p = Pj.Proj;
        var log = new List<string>();
        Pj.TrySetViewGantt();
        int n = 0; var fails = new Dictionary<string, int>();
        // barras de resumen: por estilo (el formato por tarea no aplica a resúmenes)
        foreach (var style in new[] { "Resumen", "Summary" })
        {
            try { app.GanttBarStyleEditEx(Item: style, Create: false, MiddleColor: Pj.Rgb(summaryColor), StartColor: Pj.Rgb(summaryColor), EndColor: Pj.Rgb(summaryColor)); log.Add("estilo resumen: " + style); break; } catch { }
        }
        Pj.Bulk(() =>
        {
            foreach (var t in Pj.Tasks((object)p))
            {
                if ((bool)t.Summary) continue;
                string kind = (bool)t.Milestone ? "hito" : (showCritical && (bool)t.Critical) ? "critica" : "tarea";
                string c = kind == "hito" ? milestoneColor : kind == "critica" ? criticalColor : taskColor;
                try
                {
                    if (kind == "hito") app.GanttBarFormatEx(TaskID: (int)t.ID, StartColor: Pj.Rgb(c), EndColor: Pj.Rgb(c));
                    else app.GanttBarFormatEx(TaskID: (int)t.ID, MiddleColor: Pj.Rgb(c));
                    n++;
                }
                catch (Exception ex) { fails[kind] = fails.GetValueOrDefault(kind) + 1; if (log.Count < 4) log.Add($"barra {(int)t.ID} ({kind}): {ex.Message}"); }
            }
            return 0;
        });
        if (fails.Count > 0) log.Add("fallos: " + string.Join(", ", fails.Select(kv => kv.Key + "=" + kv.Value)));
        string ttl = title != "" ? title : ((string)p.Title != "" ? (string)p.Title : (string)p.Name);
        var st = Pj.Ds(p.StatusDate);
        try
        {
            app.FilePageSetupHeader(Alignment: 0, Text: "SINCO Ingeniería y Construcción");
            app.FilePageSetupHeader(Alignment: 1, Text: ttl + (subtitle != "" ? "\n" + subtitle : ""));
            app.FilePageSetupHeader(Alignment: 2, Text: st != null ? "Fecha de corte: " + st : DateTime.Today.ToString("dd-MM-yyyy"));
            app.FilePageSetupFooter(Alignment: 0, Text: footer);
        }
        catch (Exception ex) { log.Add("encabezado: " + ex.Message); }
        try { app.FilePageSetupPage(Portrait: false); } catch (Exception ex) { log.Add("página: " + ex.Message); }
        try
        {
            (int maj, int min) = timescale switch { "meses" => (0, 2), "dias" => (3, 4), _ => (2, 3) }; // 0 años, 2 meses, 3 semanas, 4 días
            app.TimescaleEdit(MajorUnits: maj, MinorUnits: min);
        }
        catch (Exception ex) { log.Add("escala: " + ex.Message); }
        try { app.GridlinesEdit(); } catch { }
        return new { ok = true, barras_formateadas = n, titulo = ttl, avisos = log.Count > 0 ? log : null };
    });

    [McpServerTool(Name = "export_pdf"), Description("Exporta la vista Gantt del proyecto activo a PDF (opcionalmente entre dos fechas), en horizontal y ajustada al ancho de página.")]
    public static string ExportPdf(string path, string from = "", string to = "", [Description("a3 | a4")] string paper = "a3", int pagesWide = 1) => Sta.Run(() =>
    {
        var app = Pj.App; Pj.Proj.ToString();
        Pj.TrySetViewGantt();
        var warn = new List<string>();
        try { app.FilePageSetupPage(Portrait: false, PagesWide: pagesWide, PaperSize: paper == "a4" ? 9 : 8); } catch (Exception ex) { warn.Add(ex.Message); }
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        if (File.Exists(path)) Pj.Backup(path);
        if (from != "" && to != "") app.DocumentExport(FileName: path, FileType: 0, FromDate: Pj.ParseDate(from), ToDate: Pj.ParseDate(to));
        else app.DocumentExport(FileName: path, FileType: 0);
        return new { ok = File.Exists(path), pdf = path, avisos = warn.Count > 0 ? warn : null };
    });

    [McpServerTool(Name = "tasks_export_excel"), Description("Exporta la tabla de tareas (EDT, nombre, duración, fechas, avance, predecesoras, recursos, línea base, holgura) a un .xlsx con formato SINCO.")]
    public static string ExportExcel(string path) => Sta.Run(() =>
    {
        var p = Pj.Proj;
        var cols = new[] { "Id", "EDT", "Nombre", "Duración (d)", "Comienzo", "Fin", "% Avance", "Predecesoras", "Recursos", "LB Comienzo", "LB Fin", "Holgura total (d)", "Crítica" };
        using var wb = new XLWorkbook(); var ws = wb.AddWorksheet("Cronograma");
        for (int c = 0; c < cols.Length; c++) ws.Cell(1, c + 1).Value = cols[c];
        int r = 2;
        foreach (var t in Pj.Tasks((object)p))
        {
            var info = (Dictionary<string, object?>)Pj.TaskInfo(p, t, true);
            object?[] v = { info.GetValueOrDefault("id"), info.GetValueOrDefault("edt"), new string(' ', ((int)info.GetValueOrDefault("nivel")! - 1) * 3) + info.GetValueOrDefault("nombre"), info.GetValueOrDefault("duracion_d"), info.GetValueOrDefault("inicio"), info.GetValueOrDefault("fin"), info.GetValueOrDefault("avance"), info.GetValueOrDefault("pred"), info.GetValueOrDefault("recursos"), info.GetValueOrDefault("lb_inicio"), info.GetValueOrDefault("lb_fin"), info.GetValueOrDefault("holgura_total_d"), info.GetValueOrDefault("critica") is true ? "Sí" : "" };
            for (int c = 0; c < v.Length; c++)
            {
                var cell = ws.Cell(r, c + 1);
                if (v[c] is string s && (c == 4 || c == 5 || c == 9 || c == 10) && DateTime.TryParse(s, out var dt)) cell.Value = dt;
                else cell.Value = XLCellValue.FromObject(v[c]);
            }
            if ((bool)t.Summary) ws.Range(r, 1, r, cols.Length).Style.Font.Bold = true;
            r++;
        }
        var hdr = ws.Range(1, 1, 1, cols.Length); hdr.Style.Font.Bold = true; hdr.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E79"); hdr.Style.Font.FontColor = XLColor.White;
        foreach (var c in new[] { 5, 6, 10, 11 }) ws.Column(c).Style.DateFormat.Format = "dd-mm-yyyy";
        ws.SheetView.FreezeRows(1); ws.Columns().AdjustToContents(); ws.Column(3).Width = Math.Min(ws.Column(3).Width, 70);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        if (File.Exists(path)) Pj.Backup(path);
        wb.SaveAs(path);
        return new { ok = true, excel = path, filas = r - 2 };
    });
}
