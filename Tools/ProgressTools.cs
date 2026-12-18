using System.ComponentModel;
using System.Text.Json.Nodes;
using ClosedXML.Excel;
using ModelContextProtocol.Server;
using MsProjectMcp.Core;

namespace MsProjectMcp.Tools;

[McpServerToolType]
public static class ProgressTools
{
    static DateTime StatusOf(dynamic p, string statusDate) =>
        statusDate != "" ? Pj.ParseDate(statusDate) : (Pj.Date(p.StatusDate) ?? DateTime.Today);

    [McpServerTool(Name = "progress_update"), Description(
        "Actualiza el avance a una fecha de corte, en lote. Fija la fecha de estado del proyecto. items = JSON [{id, avance (0-100), inicio_real, fin_real, restante_d}]. " +
        "Con mover_restante=true, el trabajo no hecho que quedó antes de la fecha de corte pasa a después de ella.")]
    public static string Update([Description("Fecha de corte yyyy-MM-dd")] string statusDate, [Description("Arreglo JSON")] string items = "[]", bool mover_restante = false) => Sta.Run(() =>
    {
        var p = Pj.Proj; var st = Pj.ParseDate(statusDate);
        var arr = Json.Parse(items) as JsonArray ?? new JsonArray();
        return Pj.Bulk(() =>
        {
            p.StatusDate = st;
            int n = 0;
            foreach (var o in arr)
            {
                var t = Pj.TaskById(p, (int)o!["id"]!);
                if (o["inicio_real"] != null) t.ActualStart = Pj.ParseDate((string)o["inicio_real"]!);
                if (o["avance"] != null) t.PercentComplete = (int)o["avance"]!;
                if (o["restante_d"] != null) t.RemainingDuration = Math.Round((double)o["restante_d"]! * Pj.MinPerDay(p));
                if (o["fin_real"] != null) t.ActualFinish = Pj.ParseDate((string)o["fin_real"]!);
                n++;
            }
            int moved = mover_restante ? MoveRemaining(p, st) : 0;
            return new { ok = true, fecha_estado = st.ToString("yyyy-MM-dd"), actualizadas = n, reprogramadas = moved };
        });
    });

    internal static int MoveRemaining(dynamic p, DateTime st)
    {
        int moved = 0; var next = st.Date.AddDays(1).AddHours(8);
        foreach (var t in Pj.Leaves((object)p))
        {
            int pct = Convert.ToInt32(t.PercentComplete); if (pct >= 100) continue;
            var s = Pj.D(t.Start);
            if (pct == 0 && s < next) { t.Start = next; moved++; }
            else if (pct > 0) { var resume = Pj.Date(t.Resume); if (resume != null && resume < next) { t.Resume = next; moved++; } }
        }
        return moved;
    }

    [McpServerTool(Name = "baseline_save"), Description("Guarda la línea base (0 = Línea base, 1..10 = Línea base N) de todo el proyecto.")]
    public static string BaselineSave(int number = 0) => Sta.Run(() =>
    {
        var app = Pj.App; Pj.Proj.ToString();
        int into = number == 0 ? 0 : 10 + number; // pjIntoBaseline=0, pjIntoBaseline1=11 ... pjIntoBaseline10=20
        app.BaselineSave(All: true, Copy: 0, Into: into);
        return new { ok = true, linea_base = number };
    });

    [McpServerTool(Name = "progress_report"), Description(
        "Avance planificado vs. real a la fecha de corte, ponderado (por duración, trabajo o costo de la línea base). Da el SPI del proyecto y por fase (nivel 1), " +
        "las variaciones de fin contra la línea base y las tareas atrasadas. Si no hay línea base usa las fechas actuales como plan.")]
    public static string Report(string statusDate = "", [Description("duracion | trabajo | costo")] string weight = "duracion", int topLate = 25) => Sta.Run(() =>
    {
        var p = Pj.Proj; DateTime st = StatusOf(p, statusDate);
        var rows = Snapshot.Take((object)p); var leaves = rows.Where(r => !r.Summary).ToList();
        if (leaves.Count == 0) throw new Exception("El proyecto no tiene tareas.");
        var cal = new WorkCal(p, leaves.Min(r => Snapshot.PlanDates(r).s < r.Start ? Snapshot.PlanDates(r).s : r.Start), leaves.Max(r => Snapshot.PlanDates(r).f > r.Finish ? Snapshot.PlanDates(r).f : r.Finish).AddDays(2));
        object Agg(IEnumerable<TaskRow> set)
        {
            double W = 0, pl = 0, re = 0;
            foreach (var r in set) { var w = Snapshot.Weight(r, weight); W += w; pl += w * Snapshot.Planned(r, cal, st); re += w * r.Pct / 100.0; }
            double plan = W > 0 ? pl / W * 100 : 0, real = W > 0 ? re / W * 100 : 0;
            return new { plan = Math.Round(plan, 1), real = Math.Round(real, 1), spi = plan > 0 ? Math.Round(real / plan, 2) : (double?)null };
        }
        var fases = leaves.GroupBy(r => (r.ParentId, r.ParentName)).Select(g => new { id = g.Key.ParentId, fase = g.Key.ParentName, avance = Agg(g) }).ToList();
        var late = leaves.Where(r => r.Pct < 100 && Snapshot.Planned(r, cal, st) * 100 > r.Pct + 0.5)
            .Select(r => new { r.Id, r.Name, plan = Math.Round(Snapshot.Planned(r, cal, st) * 100), real = r.Pct, var_fin_d = r.BFinish != null ? cal.Days(r.BFinish.Value, r.Finish) - cal.Days(r.Finish, r.BFinish.Value) : (double?)null, critica = r.Critical })
            .OrderByDescending(x => x.plan - x.real).Take(topLate).ToList();
        var bFin = leaves.Where(r => r.BFinish != null).Select(r => r.BFinish!.Value).DefaultIfEmpty().Max();
        return new
        {
            fecha_corte = st.ToString("yyyy-MM-dd"), con_linea_base = leaves.Any(r => r.BStart != null), ponderado_por = weight,
            proyecto = Agg(leaves), fin_actual = Pj.Ds(p.ProjectFinish), fin_linea_base = bFin == default ? null : bFin.ToString("yyyy-MM-dd"),
            var_fin_dias_habiles = bFin == default ? (double?)null : cal.Days(bFin, Pj.D(p.ProjectFinish)) - cal.Days(Pj.D(p.ProjectFinish), bFin),
            fases, atrasadas = late,
        };
    });

    [McpServerTool(Name = "scurve"), Description(
        "Calcula la curva S (planificado, real y proyectado acumulados, en %) por periodos, y la exporta a Excel con gráfico si das xlsxPath. " +
        "Útil para la presentación de status SINCO.")]
    public static string SCurve(string statusDate = "", [Description("Días por periodo (7 = semanal)")] int intervalDays = 7, string weight = "duracion",
        [Description("Ruta .xlsx de salida (opcional)")] string xlsxPath = "", bool chart = true) => Sta.Run(() =>
    {
        var p = Pj.Proj; DateTime st = StatusOf(p, statusDate);
        var leaves = Snapshot.Take((object)p).Where(r => !r.Summary).ToList();
        var d0 = leaves.Min(r => new[] { r.Start, Snapshot.PlanDates(r).s, r.AStart ?? r.Start }.Min()).Date;
        var d1 = leaves.Max(r => new[] { r.Finish, Snapshot.PlanDates(r).f }.Max()).Date;
        var cal = new WorkCal(p, d0, d1.AddDays(intervalDays + 2));
        double W = leaves.Sum(r => Snapshot.Weight(r, weight)); if (W <= 0) W = 1;
        var pts = new List<(DateTime d, double plan, double? real, double? proj)>();
        var dates = new List<DateTime>();
        for (var d = d0.AddDays(intervalDays - 1); d < d1.AddDays(intervalDays); d = d.AddDays(intervalDays)) dates.Add(d);
        if (!dates.Contains(st.Date) && st.Date > d0 && st.Date < d1) dates.Add(st.Date);
        dates.Sort();
        foreach (var d in dates)
        {
            double pl = leaves.Sum(r => Snapshot.Weight(r, weight) * Snapshot.Planned(r, cal, d)) / W * 100;
            double? re = d <= st.Date ? leaves.Sum(r => Snapshot.Weight(r, weight) * Snapshot.Actual(r, cal, d, st)) / W * 100 : null;
            double? fc = d >= st.Date ? leaves.Sum(r => Snapshot.Weight(r, weight) * (d == st.Date ? r.Pct / 100.0 : Snapshot.Forecast(r, cal, d, st))) / W * 100 : null;
            pts.Add((d, Math.Round(pl, 2), re == null ? null : Math.Round(re.Value, 2), fc == null ? null : Math.Round(fc.Value, 2)));
        }
        string? saved = null, chartMsg = null;
        if (xlsxPath != "")
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Curva S");
                ws.Cell(1, 1).Value = "Fecha"; ws.Cell(1, 2).Value = "Planificado %"; ws.Cell(1, 3).Value = "Real %"; ws.Cell(1, 4).Value = "Proyectado %";
                for (int i = 0; i < pts.Count; i++)
                {
                    ws.Cell(i + 2, 1).Value = pts[i].d; ws.Cell(i + 2, 2).Value = pts[i].plan;
                    if (pts[i].real != null) ws.Cell(i + 2, 3).Value = pts[i].real!.Value;
                    if (pts[i].proj != null) ws.Cell(i + 2, 4).Value = pts[i].proj!.Value;
                }
                ws.Column(1).Style.DateFormat.Format = "dd-mmm-yy";
                var hdr = ws.Range(1, 1, 1, 4); hdr.Style.Font.Bold = true; hdr.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E79"); hdr.Style.Font.FontColor = XLColor.White;
                ws.Columns().AdjustToContents();
                Directory.CreateDirectory(Path.GetDirectoryName(xlsxPath)!);
                if (File.Exists(xlsxPath)) Pj.Backup(xlsxPath);
                wb.SaveAs(xlsxPath);
            }
            saved = xlsxPath;
            if (chart) chartMsg = Charts.AddLineChart(xlsxPath, "Curva S", pts.Count + 1, 4, "Curva S al " + st.ToString("dd-MM-yyyy"));
        }
        var last = pts.LastOrDefault(x => x.real != null);
        return new
        {
            fecha_corte = st.ToString("yyyy-MM-dd"), periodo_dias = intervalDays, ponderado_por = weight,
            plan_a_la_fecha = pts.FirstOrDefault(x => x.d == st.Date).plan, real_a_la_fecha = last.real,
            excel = saved, grafico = chartMsg,
            puntos = pts.Select(x => new object?[] { x.d.ToString("yyyy-MM-dd"), x.plan, x.real, x.proj }),
            columnas = new[] { "fecha", "plan", "real", "proyectado" },
        };
    });

    [McpServerTool(Name = "critical_path"), Description("Ruta crítica: tareas críticas en orden, holgura total y libre, tareas casi críticas (holgura ≤ nearDays) y tareas con holgura negativa.")]
    public static string Critical(double nearDays = 5) => Sta.Run(() =>
    {
        var p = Pj.Proj; double mpd = Pj.MinPerDay(p);
        var rows = Snapshot.Take((object)p).Where(r => !r.Summary && r.Pct < 100).ToList();
        object M(TaskRow r) => new { r.Id, r.Wbs, r.Name, ini = r.Start.ToString("yyyy-MM-dd"), fin = r.Finish.ToString("yyyy-MM-dd"), dur_d = Math.Round(r.DurMin / mpd, 1), holgura_d = Math.Round(r.TotalSlackMin / mpd, 1), r.Pct };
        return new
        {
            fin_proyecto = Pj.Ds(p.ProjectFinish),
            criticas = rows.Where(r => r.Critical).OrderBy(r => r.Start).Select(M).ToList(),
            casi_criticas = rows.Where(r => !r.Critical && r.TotalSlackMin / mpd <= nearDays).OrderBy(r => r.TotalSlackMin).Select(M).ToList(),
            holgura_negativa = rows.Where(r => r.TotalSlackMin < 0).Select(M).ToList(),
        };
    });

    [McpServerTool(Name = "reschedule"), Description(
        "Genera un cronograma reprogramado o acelerado en una COPIA (saveAs obligatorio; el original no se toca) y lo compara con la línea base. Modos: " +
        "'update' = pasa el trabajo pendiente a después de la fecha de corte; " +
        "'compress' = multiplica la duración restante por factor (ej. 0.8), solo críticas si criticalOnly; " +
        "'fast_track' = cambia vínculos FS entre tareas críticas a SS con solape (overlap 0.5 = empieza a mitad de la predecesora); " +
        "'shift' = mueve 'days' días las tareas 'ids' (o todo lo pendiente).")]
    public static string Reschedule(string mode, [Description("Ruta .mpp de la copia")] string saveAs, string statusDate = "", double factor = 0.8,
        bool criticalOnly = true, double overlap = 0.5, double days = 0, string ids = "") => Sta.Run(() =>
    {
        var app = Pj.App; var p = Pj.Proj;
        if (string.Equals(saveAs, (string)p.FullName, StringComparison.OrdinalIgnoreCase)) throw new Exception("saveAs debe ser otro archivo distinto del original.");
        var before = Pj.D(p.ProjectFinish);
        DateTime st = StatusOf(p, statusDate);
        Directory.CreateDirectory(Path.GetDirectoryName(saveAs)!);
        if (File.Exists(saveAs)) { Pj.Backup(saveAs); File.Delete(saveAs); }
        app.FileSaveAs(Name: saveAs);
        p = app.ActiveProject; double mpd = Pj.MinPerDay(p);
        int changed = Pj.Bulk(() =>
        {
            int n = 0;
            switch (mode)
            {
                case "update": p.StatusDate = st; n = MoveRemaining(p, st); break;
                case "compress":
                    foreach (var t in Pj.Leaves((object)p))
                    {
                        if (Convert.ToInt32(t.PercentComplete) >= 100 || (bool)t.Milestone || (criticalOnly && !(bool)t.Critical)) continue;
                        double rem = Convert.ToDouble(t.RemainingDuration);
                        if (rem > 0) { t.RemainingDuration = Math.Max(mpd / 2, Math.Round(rem * factor)); n++; }
                    }
                    break;
                case "fast_track":
                    foreach (var t in Pj.Leaves((object)p))
                    {
                        if (!(bool)t.Critical || Convert.ToInt32(t.PercentComplete) >= 100) continue;
                        var deps = new List<dynamic>(); foreach (var d in t.TaskDependencies) if ((int)d.To.ID == (int)t.ID && (int)d.Type == Pj.FS && (bool)d.From.Critical) deps.Add(d);
                        foreach (var d in deps)
                        {
                            var from = d.From; double lag = Math.Round(Convert.ToDouble(from.Duration) * (1 - overlap));
                            d.Delete(); Pj.Link(t, from, Pj.SS, lag); n++;
                        }
                    }
                    break;
                case "shift":
                    var set = ids == "" ? null : ids.Split(',').Select(s => int.Parse(s.Trim())).ToHashSet();
                    foreach (var t in Pj.Leaves((object)p))
                    {
                        if (set != null ? !set.Contains((int)t.ID) : Convert.ToInt32(t.PercentComplete) > 0) continue;
                        t.Start = Pj.App.DateAdd(t.Start, Math.Round(days * mpd)); n++;
                    }
                    break;
                default: throw new Exception("mode: update | compress | fast_track | shift");
            }
            return n;
        });
        app.FileSave();
        var after = Pj.D(p.ProjectFinish);
        var bFin = Snapshot.Take((object)p).Where(r => !r.Summary && r.BFinish != null).Select(r => r.BFinish!.Value).DefaultIfEmpty().Max();
        return new
        {
            ok = true, copia = saveAs, modo = mode, tareas_cambiadas = changed,
            fin_antes = before.ToString("yyyy-MM-dd"), fin_despues = after.ToString("yyyy-MM-dd"), dias_calendario_ganados = (before - after).TotalDays,
            fin_linea_base = bFin == default ? null : bFin.ToString("yyyy-MM-dd"),
            nota = "La copia queda abierta y activa. Usa progress_report o critical_path para revisarla.",
        };
    });
}
