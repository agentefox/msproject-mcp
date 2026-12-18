namespace MsProjectMcp.Core;

/// <summary>Copia en memoria de las tareas (una sola pasada COM) para cálculos de avance, curva S e histograma.</summary>
public sealed class TaskRow
{
    public int Id, Level, Pct; public string Name = "", Wbs = "", Resources = "";
    public bool Summary, Milestone, Critical;
    public DateTime Start, Finish; public DateTime? AStart, AFinish, BStart, BFinish;
    public double DurMin, BDurMin, WorkMin, BWorkMin, Cost, BCost, TotalSlackMin;
    public int ParentId; // resumen de nivel 1 que la contiene
    public string ParentName = "";
}

public static class Snapshot
{
    public static List<TaskRow> Take(object project)
    {
        dynamic proj = project;
        var list = new List<TaskRow>();
        var parents = new Dictionary<int, (int id, string name)>();
        foreach (var t in Pj.Tasks(proj))
        {
            var r = new TaskRow
            {
                Id = (int)t.ID, Level = (int)t.OutlineLevel, Name = (string)t.Name, Wbs = (string)t.WBS,
                Summary = (bool)t.Summary, Milestone = (bool)t.Milestone, Critical = (bool)t.Critical,
                Pct = Convert.ToInt32(t.PercentComplete),
                Start = Pj.D(t.Start), Finish = Pj.D(t.Finish),
                AStart = Pj.Date(t.ActualStart), AFinish = Pj.Date(t.ActualFinish),
                BStart = Pj.Date(t.BaselineStart), BFinish = Pj.Date(t.BaselineFinish),
                DurMin = Convert.ToDouble(t.Duration), WorkMin = Convert.ToDouble(t.Work),
                Cost = Convert.ToDouble(t.Cost), TotalSlackMin = Convert.ToDouble(t.TotalSlack),
                Resources = (string)t.ResourceNames,
            };
            if (r.BStart != null) { r.BDurMin = Convert.ToDouble(t.BaselineDuration); r.BWorkMin = Convert.ToDouble(t.BaselineWork); r.BCost = Convert.ToDouble(t.BaselineCost); }
            if (r.Level == 1) parents[1] = (r.Id, r.Name);
            if (r.Level > 1 && parents.TryGetValue(1, out var p)) { r.ParentId = p.id; r.ParentName = p.name; }
            else { r.ParentId = r.Id; r.ParentName = r.Name; }
            list.Add(r);
        }
        return list;
    }

    /// <summary>Peso de una tarea hoja para avance ponderado.</summary>
    public static double Weight(TaskRow r, string mode) => mode switch
    {
        "trabajo" => r.BStart != null && r.BWorkMin > 0 ? r.BWorkMin : r.WorkMin,
        "costo" => r.BStart != null && r.BCost > 0 ? r.BCost : r.Cost,
        _ => r.Milestone ? 0 : (r.BStart != null && r.BDurMin > 0 ? r.BDurMin : r.DurMin),
    };

    public static (DateTime s, DateTime f) PlanDates(TaskRow r) => r.BStart != null && r.BFinish != null ? (r.BStart.Value, r.BFinish.Value) : (r.Start, r.Finish);

    /// <summary>% planificado de la tarea en la fecha d (0..1).</summary>
    public static double Planned(TaskRow r, WorkCal cal, DateTime d) { var (s, f) = PlanDates(r); return cal.Frac(s, f, d); }

    /// <summary>% real acumulado en d (≤ fecha de estado), suponiendo avance lineal entre el inicio real y el fin real o la fecha de estado.</summary>
    public static double Actual(TaskRow r, WorkCal cal, DateTime d, DateTime status)
    {
        if (r.Pct <= 0) return 0;
        var s = r.AStart ?? r.Start; var f = r.AFinish ?? (status > s ? status : s);
        return r.Pct / 100.0 * cal.Frac(s, f, d);
    }

    /// <summary>% proyectado en d (> fecha de estado): avance real más el trabajo restante repartido en las fechas actuales.</summary>
    public static double Forecast(TaskRow r, WorkCal cal, DateTime d, DateTime status)
    {
        double done = r.Pct / 100.0; if (done >= 1) return 1;
        var s = r.Start > status ? r.Start : status.AddDays(1);
        return done + (1 - done) * cal.Frac(s, r.Finish < s ? s : r.Finish, d);
    }
}
