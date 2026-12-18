using System.ComponentModel;
using System.Text.Json.Nodes;
using ModelContextProtocol.Server;
using MsProjectMcp.Core;

namespace MsProjectMcp.Tools;

[McpServerToolType]
public static class BuildTools
{
    [McpServerTool(Name = "schedule_build"), Description(
        "Arma un cronograma completo en un proyecto NUEVO a partir de una especificación JSON (desde PDF, Excel, S10 u otra fuente), en un solo lote. " +
        "spec = {titulo, inicio:'yyyy-MM-dd', calendario:'lun-vie|lun-sab|7dias' (7dias = días calendario, como en Gantt con fines de semana), feriados:'yyyy-MM-dd,...', guardar_en:'D:\\...\\x.mpp' (opcional), " +
        "recursos:[{nombre,tipo,grupo,max_unidades,tasa}], " +
        "tareas:[{ref:'A1' (opcional, por defecto el número de fila 1..n), nombre, nivel:1..n, duracion_d, inicio, fin, hito:bool, " +
        "pred:'A1;B2:SS+3;C4:FF-1' (refs, tipo FS/SS/FF/SF, desfase en días), recursos:'Operario[200%];Peón[400%]', avance, notas, texto1, fijar_inicio:bool}]}. " +
        "Las filas con hijos se vuelven resumen. Una tarea sin pred con 'inicio' queda con restricción 'no comenzar antes de'; con pred, el inicio sale de los vínculos (salvo fijar_inicio). " +
        "Si una tarea trae 'fin' y se calcula por vínculos, se informa la diferencia en días para verificar la recreación.")]
    public static string Build([Description("Especificación JSON")] string spec) => Sta.Run(() =>
    {
        var s = Json.Parse(spec)?.AsObject() ?? throw new Exception("spec JSON no válido.");
        var tareas = s["tareas"] as JsonArray ?? throw new Exception("Falta 'tareas'.");
        var app = Pj.App;
        var p = app.Projects.Add();
        if (s["inicio"] != null) p.ProjectStart = Pj.ParseDate((string)s["inicio"]!);
        if (s["titulo"] != null) p.Title = (string)s["titulo"]!;
        ProjectTools.Calendar(p, (string?)s["calendario"] ?? (s["sabados"] != null && (bool)s["sabados"]! ? "lun-sab" : "lun-vie"), (string?)s["feriados"] ?? "");

        var result = Pj.Bulk(() =>
        {
            if (s["recursos"] is JsonArray rs) foreach (var r in rs) TaskTools.UpsertResource(p, r!.AsObject());
            var byRef = new Dictionary<string, dynamic>(StringComparer.OrdinalIgnoreCase);
            var rows = new List<(dynamic t, JsonObject o, bool summary)>();
            for (int i = 0; i < tareas.Count; i++)
            {
                var o = tareas[i]!.AsObject();
                int lvl = o["nivel"] != null ? (int)o["nivel"]! : 1;
                int next = i + 1 < tareas.Count && tareas[i + 1]!["nivel"] != null ? (int)tareas[i + 1]!["nivel"]! : 1;
                bool summary = next > lvl;
                var t = p.Tasks.Add((string?)o["nombre"] ?? $"Tarea {i + 1}");
                try { t.Manual = false; } catch { } // Project 2024 crea tareas manuales por defecto
                try { t.Estimated = false; } catch { }
                t.OutlineLevel = lvl;
                byRef[(string?)o["ref"] ?? (i + 1).ToString()] = t;
                rows.Add((t, o, summary));
            }
            foreach (var (t, o, summary) in rows)
            try
            {
                if (summary) { if (o["notas"] != null) t.Notes = (string)o["notas"]!; if (o["texto1"] != null) t.Text1 = (string)o["texto1"]!; continue; }
                bool hasPred = o["pred"] != null && ((string)o["pred"]!).Trim() != "";
                bool fix = o["fijar_inicio"] != null && (bool)o["fijar_inicio"]!;
                bool hito = o["hito"] != null && (bool)o["hito"]!;
                if (hito) t.Duration = 0;
                if (o["inicio"] != null && (!hasPred || fix)) t.Start = Pj.StartOf(p, (string)o["inicio"]!);
                else if (hito && o["fin"] != null && !hasPred) t.Start = Pj.FinishOf(p, (string)o["fin"]!);
                if (o["duracion_d"] != null) t.Duration = Math.Round((double)o["duracion_d"]! * Pj.MinPerDay(p));
                else if (o["fin"] != null && o["inicio"] != null && !hito)
                    // duración = tiempo laborable entre inicio y fin (evita la restricción "no finalizar antes de")
                    t.Duration = Math.Max(Pj.MinPerDay(p), Pj.WorkMin(Pj.StartOf(p, (string)o["inicio"]!), Pj.FinishOf(p, (string)o["fin"]!)));
                if (hito) t.Milestone = true;
                if (o["recursos"] != null)
                {
                    foreach (var rn in ((string)o["recursos"]!).Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                    {
                        var name = rn; double u = 1;
                        var m = System.Text.RegularExpressions.Regex.Match(rn, @"^(.*)\[(\d+(?:[.,]\d+)?)\s*%?\]$");
                        if (m.Success) { name = m.Groups[1].Value.Trim(); u = double.Parse(m.Groups[2].Value.Replace(',', '.'), System.Globalization.CultureInfo.InvariantCulture) / 100.0; }
                        var r = TaskTools.UpsertResource(p, new JsonObject { ["nombre"] = name });
                        t.Assignments.Add(TaskID: (int)t.ID, ResourceID: (int)r.ID, Units: u);
                    }
                }
                if (o["notas"] != null) t.Notes = (string)o["notas"]!;
                if (o["texto1"] != null) t.Text1 = (string)o["texto1"]!;
            }
            catch (Exception ex) when (ex is not InvalidOperationException)
            {
                throw new InvalidOperationException($"Fila '{(string?)o["ref"] ?? (string)t.Name}': {ex.Message}", ex);
            }
            int links = 0;
            foreach (var (t, o, _) in rows)
            {
                if (o["pred"] == null) continue;
                foreach (var tok in ((string)o["pred"]!).Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                {
                    var m = System.Text.RegularExpressions.Regex.Match(tok, @"^(.+?)(?::\s*([A-Za-z]{2}))?\s*([+-]\s*\d+(?:[.,]\d+)?)?\s*d?$");
                    var refName = m.Groups[1].Value.Trim();
                    if (!byRef.TryGetValue(refName, out var from)) throw new Exception($"pred '{tok}': no existe la ref '{refName}'.");
                    double lag = m.Groups[3].Success ? double.Parse(m.Groups[3].Value.Replace(" ", "").Replace(',', '.'), System.Globalization.CultureInfo.InvariantCulture) : 0;
                    Pj.Link(t, from, Pj.ParseLinkType(m.Groups[2].Success ? m.Groups[2].Value : "FS"), Math.Round(lag * Pj.MinPerDay(p)));
                    links++;
                }
            }
            return (rows, links);
        });

        // avances (después del cálculo) y verificación
        var dif = new List<object>();
        foreach (var (t, o, summary) in result.rows)
        {
            if (!summary && o["avance"] != null) t.PercentComplete = (int)o["avance"]!;
            if (o["fin"] != null && !summary)
            {
                var want = Pj.ParseDate((string)o["fin"]!).Date; var got = Pj.D(t.Finish).Date;
                if (want != got) dif.Add(new { id = (int)t.ID, nombre = (string)t.Name, fin_esperado = want.ToString("yyyy-MM-dd"), fin_calculado = got.ToString("yyyy-MM-dd"), dias = (got - want).TotalDays });
            }
        }
        string? saved = null;
        if (s["guardar_en"] != null)
        {
            saved = (string)s["guardar_en"]!;
            Directory.CreateDirectory(Path.GetDirectoryName(saved)!);
            if (File.Exists(saved)) Pj.Backup(saved);
            if (File.Exists(saved)) File.Delete(saved);
            app.FileSaveAs(Name: saved);
        }
        return new
        {
            ok = true, nombre = (string)p.Name, guardado = saved, tareas = result.rows.Count, vinculos = result.links,
            inicio = Pj.Ds(p.ProjectStart), fin = Pj.Ds(p.ProjectFinish),
            diferencias_fin = dif.Count > 0 ? dif.Take(60) : null, n_diferencias = dif.Count,
        };
    });
}
