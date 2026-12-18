using System.Collections.Concurrent;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace MsProjectMcp.Core;

/// <summary>Ejecuta todo el COM de Project en un único hilo STA.</summary>
public static class Sta
{
    private static readonly BlockingCollection<Action> Queue = new();
    static Sta()
    {
        var t = new Thread(() => { foreach (var a in Queue.GetConsumingEnumerable()) a(); })
        { IsBackground = true, Name = "ProjectSTA" };
        t.SetApartmentState(ApartmentState.STA);
        t.Start();
    }

    public static string Run(Func<object?> f)
    {
        var tcs = new TaskCompletionSource<string>();
        Queue.Add(() =>
        {
            try { tcs.SetResult(Json.Out(f())); }
            catch (Exception ex)
            {
                var e = ex is System.Reflection.TargetInvocationException { InnerException: not null } ti ? ti.InnerException! : ex;
                tcs.SetResult(Json.Out(new { error = e.Message, type = e.GetType().Name }));
            }
        });
        return tcs.Task.GetAwaiter().GetResult();
    }
}

public static class Json
{
    public static readonly JsonSerializerOptions Opt = new()
    {
        WriteIndented = false,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };
    public static string Out(object? o) => o is string s ? s : JsonSerializer.Serialize(o, Opt);
    public static JsonNode? Parse(string s) => JsonNode.Parse(s);
}

/// <summary>Calendario laboral local (días hábiles del calendario del proyecto), para cálculos rápidos sin miles de llamadas COM.</summary>
public sealed class WorkCal
{
    private readonly DateTime _d0;
    private readonly int[] _prefix; // días hábiles acumulados
    public WorkCal(dynamic proj, DateTime from, DateTime to)
    {
        _d0 = from.Date.AddDays(-1);
        int n = (int)(to.Date - _d0).TotalDays + 3;
        _prefix = new int[n + 1];
        var cal = proj.Calendar;
        bool[] wk = new bool[8];
        for (int i = 1; i <= 7; i++) { try { wk[i] = (bool)cal.WeekDays[i].Working; } catch { wk[i] = i is >= 2 and <= 6; } }
        var exc = new Dictionary<DateTime, bool>();
        try
        {
            foreach (var e in cal.Exceptions)
            {
                var s = Pj.Date(e.Start); var f = Pj.Date(e.Finish); if (s == null || f == null) continue;
                bool working = false; // las excepciones (feriados) se tratan como no laborables
                for (var d = s.Value.Date; d <= f.Value.Date; d = d.AddDays(1)) exc[d] = working;
            }
        }
        catch { }
        for (int i = 0; i < n; i++)
        {
            var d = _d0.AddDays(i);
            bool w = exc.TryGetValue(d, out var x) ? x : wk[(int)d.DayOfWeek + 1];
            _prefix[i + 1] = _prefix[i] + (w ? 1 : 0);
        }
    }
    private int Idx(DateTime d) => Math.Clamp((int)(d.Date - _d0).TotalDays, 0, _prefix.Length - 1);
    /// <summary>Días hábiles en [a, b): a y b se toman por día (b exclusivo).</summary>
    public double Days(DateTime a, DateTime b) => b <= a ? 0 : _prefix[Idx(b)] - _prefix[Idx(a)];
    /// <summary>Fracción transcurrida de [s, f] en la fecha d (fin del día d incluido).</summary>
    public double Frac(DateTime s, DateTime f, DateTime d)
    {
        if (d.Date < s.Date) return 0;
        if (d.Date >= f.Date) return 1;
        double tot = Days(s.Date, f.Date.AddDays(1));
        if (tot <= 0) return d.Date >= f.Date ? 1 : 0;
        return Math.Clamp(Days(s.Date, d.Date.AddDays(1)) / tot, 0, 1);
    }
}

public static class Pj
{
    // Constantes de Project
    public const int FF = 0, FS = 1, SF = 2, SS = 3;
    private static dynamic? _app;

    [DllImport("ole32.dll")] private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);
    [DllImport("oleaut32.dll")] private static extern int GetActiveObject(ref Guid clsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)] out object obj);

    public static dynamic App
    {
        get
        {
            if (_app != null)
            {
                try { var _ = _app.Name; return _app; } catch { _app = null; }
            }
            object? o = null;
            if (CLSIDFromProgID("MSProject.Application", out var clsid) == 0 && GetActiveObject(ref clsid, IntPtr.Zero, out var act) == 0) o = act;
            if (o == null)
            {
                var t = Type.GetTypeFromProgID("MSProject.Application") ?? throw new Exception("MS Project no está instalado (MSProject.Application).");
                o = Activator.CreateInstance(t)!;
                ((dynamic)o).Visible = true;
            }
            _app = o;
            try { _app.DisplayAlerts = false; } catch { }
            return _app;
        }
    }

    public static dynamic Proj
    {
        get
        {
            var a = App;
            if ((int)a.Projects.Count == 0) throw new Exception("No hay proyectos abiertos. Usa project_open o project_new.");
            return a.ActiveProject;
        }
    }

    public static IEnumerable<dynamic> Tasks(object project)
    {
        dynamic proj = project;
        foreach (var t in proj.Tasks) if (t != null) yield return t;
    }

    public static IEnumerable<dynamic> Leaves(object proj)
    {
        foreach (var t in Tasks(proj)) if (!(bool)t.Summary && !Bool(t.ExternalTask)) yield return t;
    }

    public static dynamic TaskById(dynamic proj, int id)
    {
        try { var t = proj.Tasks[id]; if (t != null) return t; } catch { }
        throw new Exception($"No existe la tarea con Id {id}.");
    }

    public static bool Bool(object? v) => v is bool b && b;

    public static DateTime? Date(object? v)
    {
        if (v is DateTime d) return d;
        if (v is double dbl) return DateTime.FromOADate(dbl);
        if (v is string s && DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out var p)) return p;
        return null; // "NA"
    }

    /// <summary>Fecha obligatoria (falla si es "NA").</summary>
    public static DateTime D(object? v) => Date(v) ?? throw new Exception("Fecha NA donde se esperaba una fecha.");

    public static string? Ds(object? v)
    {
        var d = Date(v);
        if (d == null) return null;
        return d.Value.TimeOfDay == TimeSpan.Zero ? d.Value.ToString("yyyy-MM-dd") : d.Value.ToString("yyyy-MM-dd HH:mm");
    }

    public static DateTime ParseDate(string s)
    {
        string[] f = { "yyyy-MM-dd", "yyyy-MM-dd HH:mm", "yyyy-MM-ddTHH:mm", "yyyy-MM-ddTHH:mm:ss", "dd/MM/yyyy", "dd/MM/yy", "d/M/yyyy" };
        if (DateTime.TryParseExact(s.Trim(), f, CultureInfo.InvariantCulture, DateTimeStyles.None, out var d)) return d;
        if (DateTime.TryParse(s, new CultureInfo("es-PE"), DateTimeStyles.None, out d)) return d;
        throw new Exception($"Fecha no válida: '{s}'. Usa yyyy-MM-dd.");
    }

    public static string LinkMethod = "";

    /// <summary>Crea un vínculo de 'from' a 'to' (tipo FF/FS/SF/SS, desfase en minutos), probando las variantes de la API COM.</summary>
    public static void Link(object toTask, object fromTask, int type, double lagMin)
    {
        dynamic to = toTask, from = fromTask;
        int lag = (int)Math.Round(lagMin);
        var errs = new List<string>();
        try { to.LinkPredecessors(from, type, lag); LinkMethod = "LinkPredecessors"; return; } catch (Exception e) { errs.Add("LinkPredecessors: " + e.Message); }
        try { var d = to.TaskDependencies.Add(from, type); if (lag != 0) d.Lag = lag; LinkMethod = "Add+Lag"; return; } catch (Exception e) { errs.Add("Add: " + e.Message); }
        try { to.TaskDependencies.Add(From: from, Type: type, Lag: lag); LinkMethod = "Add(named)"; return; } catch (Exception e) { errs.Add("Add(named): " + e.Message); }
        throw new Exception($"No se pudo vincular {(int)from.ID}→{(int)to.ID}: " + string.Join(" | ", errs));
    }

    /// <summary>Fecha de inicio: si viene sin hora, usa la hora de inicio predeterminada del proyecto.</summary>
    public static DateTime StartOf(object proj, string s)
    {
        var d = ParseDate(s); if (d.TimeOfDay != TimeSpan.Zero) return d;
        try { dynamic p = proj; return d.Date + Pj.D(p.DefaultStartTime).TimeOfDay; } catch { return d.Date.AddHours(8); }
    }

    /// <summary>Fecha de fin: si viene sin hora, usa la hora de fin predeterminada (el día indicado queda incluido).</summary>
    public static DateTime FinishOf(object proj, string s)
    {
        var d = ParseDate(s); if (d.TimeOfDay != TimeSpan.Zero) return d;
        try { dynamic p = proj; return d.Date + Pj.D(p.DefaultFinishTime).TimeOfDay; } catch { return d.Date.AddHours(17); }
    }

    public static double MinPerDay(dynamic proj) => (double)proj.HoursPerDay * 60.0;
    public static double Days(dynamic proj, object? minutes) => minutes == null ? 0 : Math.Round(Convert.ToDouble(minutes) / MinPerDay(proj), 2);

    /// <summary>Minutos laborables entre dos fechas según el calendario del proyecto.</summary>
    public static double WorkMin(DateTime a, DateTime b)
    {
        if (b <= a) return 0;
        return Convert.ToDouble(App.DateDifference(a, b));
    }

    public static string LinkType(int t) => t switch { FF => "FF", FS => "FC", SF => "CF", SS => "CC", _ => t.ToString() };
    public static int ParseLinkType(string? s) => (s ?? "FS").Trim().ToUpperInvariant() switch
    {
        "FS" or "FC" => FS, "SS" or "CC" => SS, "FF" => FF, "SF" or "CF" => SF,
        _ => throw new Exception($"Tipo de vínculo no válido: {s}. Usa FS/SS/FF/SF (o FC/CC/FF/CF).")
    };

    public static int Rgb(string hex)
    {
        hex = hex.TrimStart('#');
        int r = Convert.ToInt32(hex[..2], 16), g = Convert.ToInt32(hex.Substring(2, 2), 16), b = Convert.ToInt32(hex.Substring(4, 2), 16);
        return r + g * 256 + b * 65536;
    }

    public static string Backup(string path)
    {
        if (!File.Exists(path)) return "";
        var bak = Path.Combine(Path.GetDirectoryName(path)!, Path.GetFileNameWithoutExtension(path) + "_" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".bak" + Path.GetExtension(path));
        File.Copy(path, bak, false);
        return bak;
    }

    public static object TaskInfo(dynamic proj, dynamic t, bool full = false)
    {
        var preds = new List<string>();
        try
        {
            foreach (var d in t.TaskDependencies)
            {
                if ((int)d.To.ID != (int)t.ID) continue;
                double lag = Convert.ToDouble(d.Lag);
                preds.Add($"{(int)d.From.ID}{LinkType((int)d.Type)}{(lag != 0 ? (lag > 0 ? "+" : "") + Days(proj, lag) + "d" : "")}");
            }
        }
        catch { }
        var o = new Dictionary<string, object?>
        {
            ["id"] = (int)t.ID,
            ["edt"] = (string)t.WBS,
            ["nivel"] = (int)t.OutlineLevel,
            ["nombre"] = (string)t.Name,
            ["resumen"] = (bool)t.Summary ? true : null,
            ["hito"] = (bool)t.Milestone ? true : null,
            ["duracion_d"] = Days(proj, t.Duration),
            ["inicio"] = Ds(t.Start),
            ["fin"] = Ds(t.Finish),
            ["avance"] = Convert.ToInt32(t.PercentComplete),
            ["pred"] = preds.Count > 0 ? string.Join(";", preds) : null,
            ["recursos"] = string.IsNullOrEmpty((string)t.ResourceNames) ? null : (string)t.ResourceNames,
            ["critica"] = (bool)t.Critical ? true : null,
        };
        if (full)
        {
            o["holgura_total_d"] = Days(proj, t.TotalSlack);
            o["holgura_libre_d"] = Days(proj, t.FreeSlack);
            o["inicio_real"] = Ds(t.ActualStart);
            o["fin_real"] = Ds(t.ActualFinish);
            o["lb_inicio"] = Ds(t.BaselineStart);
            o["lb_fin"] = Ds(t.BaselineFinish);
            o["lb_duracion_d"] = Date(t.BaselineStart) == null ? null : Days(proj, t.BaselineDuration);
            o["restriccion"] = Convert.ToInt32(t.ConstraintType);
            o["fecha_restriccion"] = Ds(t.ConstraintDate);
            o["trabajo_h"] = Math.Round(Convert.ToDouble(t.Work) / 60.0, 1);
            o["notas"] = string.IsNullOrEmpty((string)t.Notes) ? null : (string)t.Notes;
            o["texto1"] = string.IsNullOrEmpty((string)t.Text1) ? null : (string)t.Text1;
        }
        foreach (var k in o.Where(kv => kv.Value == null).Select(kv => kv.Key).ToList()) o.Remove(k); // respuesta compacta
        return o;
    }

    /// <summary>Operación por lote: sin refresco de pantalla y con cálculo manual; recalcula una vez al final.</summary>
    public static T Bulk<T>(Func<T> f)
    {
        var app = App;
        bool su = true; object? calc = null;
        try { su = (bool)app.ScreenUpdating; app.ScreenUpdating = false; } catch { }
        try { calc = app.Calculation; app.Calculation = 0; } catch { }
        try { return f(); }
        finally
        {
            try { app.Calculation = calc ?? -1; } catch { }
            try { app.CalculateProject(); } catch { }
            try { app.ScreenUpdating = su; } catch { }
        }
    }

    public static int TrySetViewGantt()
    {
        foreach (var n in new[] { "Diagrama de Gantt", "Gantt Chart", "Gantt de seguimiento" })
        {
            try { App.ViewApply(n); return 1; } catch { }
        }
        return 0;
    }
}
