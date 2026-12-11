using System.Net;
using System.Text;
using System.Text.Json.Nodes;
using M365Graph;

namespace OutOfOffice.Tests;

/// <summary>The mailbox's automatic-reply setting and calendar as Graph serves them, and every request made: for
/// tests through the real GraphOffice.</summary>
internal sealed class GraphMailbox : HttpMessageHandler
{
    public JsonObject Setting { get; set; } = new()
    {
        ["status"] = "disabled", ["externalAudience"] = "none", ["internalReplyMessage"] = "", ["externalReplyMessage"] = "",
    };
    public JsonArray Events { get; } = [];
    public List<string> Requests { get; } = [];

    /// <summary>Events per calendarView page, followed by @odata.nextLink as Graph serves more than $top.</summary>
    public int PageSize { get; set; } = 250;

    /// <summary>Whether a PATCH changes the setting (before its answer goes wrong, if it does).</summary>
    public bool Applies { get; set; } = true;
    public HttpStatusCode? WriteStatus { get; set; }
    public Exception? WriteThrows { get; set; }

    /// <summary>What the mailbox holds after a PATCH instead (someone else's change in between).</summary>
    public JsonObject? Instead { get; set; }

    public JsonObject? LastPatch { get; private set; }
    public int ReadFailures { get; set; }
    public bool ReadsFailAfterWrite { get; set; }
    public int StatusFailures { get; set; }

    public GraphClient Client() =>
        new(new GraphClientOptions { Log = _ => { } }, this, token: (_, _) => Task.FromResult("token"), delay: (_, _) => Task.CompletedTask);

    public void Land()
    {
        foreach (var (key, value) in LastPatch!)
            Setting[key] = value?.DeepClone();
    }

    public int Count(string request) => Requests.Count(r => r == request);

    public const string CalendarView = "GET /v1.0/me/calendarView";
    public const string ReplySetting = "GET /v1.0/me/mailboxSettings/automaticRepliesSetting";

    /// <summary>One all-day-ish entry, as the calendar serves it.</summary>
    public void Event(string subject, string start, string end) =>
        Events.Add((JsonNode)new JsonObject
        {
            ["subject"] = subject, ["isAllDay"] = false, ["showAs"] = "busy", ["categories"] = new JsonArray(),
            ["isOrganizer"] = true, ["attendees"] = new JsonArray(),
            ["start"] = new JsonObject { ["dateTime"] = start + ".0000000" },
            ["end"] = new JsonObject { ["dateTime"] = end + ".0000000" },
        });

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancel)
    {
        var path = request.RequestUri!.AbsolutePath;
        Requests.Add($"{request.Method} {path}");
        if (request.Method == HttpMethod.Get && path.EndsWith("/me/calendarView", StringComparison.Ordinal))
        {
            var query = request.RequestUri.Query;
            var skip = query.Contains("skip=", StringComparison.Ordinal) ? int.Parse(query[(query.IndexOf("skip=", StringComparison.Ordinal) + 5)..].Split('&')[0]) : 0;
            var page = new JsonObject { ["value"] = new JsonArray(Events.Skip(skip).Take(PageSize).Select(e => e?.DeepClone()).ToArray()) };
            if (skip + PageSize < Events.Count)
                page["@odata.nextLink"] = $"https://graph.microsoft.com/v1.0/me/calendarView?startDateTime=x&skip={skip + PageSize}";
            return Json(page);
        }
        if (request.Method == HttpMethod.Get && path.EndsWith("/automaticRepliesSetting", StringComparison.Ordinal))
        {
            if (ReadFailures > 0 || (ReadsFailAfterWrite && LastPatch is not null))
            {
                ReadFailures--;
                return new HttpResponseMessage(HttpStatusCode.ServiceUnavailable) { Content = new StringContent("{}") };
            }
            return Json((JsonObject)Setting.DeepClone());
        }
        if (request.Method == HttpMethod.Get && path.EndsWith("/me", StringComparison.Ordinal))
            return Json(new JsonObject { ["id"] = "me-id" });
        if (request.Method == HttpMethod.Patch && path.EndsWith("/me/mailboxSettings", StringComparison.Ordinal))
        {
            var body = JsonNode.Parse(await request.Content!.ReadAsStringAsync(cancel))!["automaticRepliesSetting"]!.AsObject();
            LastPatch = (JsonObject)body.DeepClone();
            if (Instead is not null)
                Setting = (JsonObject)Instead.DeepClone();
            else if (Applies)
                Land();
            if (WriteThrows is { } error)
                throw error;
            return WriteStatus is { } status ? new HttpResponseMessage(status) { Content = new StringContent("{\"error\":{\"code\":\"busy\"}}") } : Json([]);
        }
        if (request.Method == HttpMethod.Post && path.EndsWith("/presence/setStatusMessage", StringComparison.Ordinal))
            return StatusFailures-- > 0 ? new HttpResponseMessage(HttpStatusCode.BadGateway) { Content = new StringContent("{}") }
                : new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent("") };
        return new HttpResponseMessage(HttpStatusCode.NotFound) { Content = new StringContent("{}") };
    }

    private static HttpResponseMessage Json(JsonObject body) =>
        new(HttpStatusCode.OK) { Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json") };
}

/// <summary>A calendar and mailbox in memory: events, the automatic-reply setting, and every write made.</summary>
internal sealed class FakeOffice : IOffice
{
    public List<CalEvent> Items { get; } = [];
    public Setting Current { get; set; } = Setting.Disabled;
    public List<string> Writes { get; } = [];
    public bool Writable { get; set; } = true;

    /// <summary>Exchange's habit, as far as we know it: the messages come back wrapped in a document.</summary>
    public bool WrapHtml { get; set; } = true;

    /// <summary>Throw after the write (it landed, the answer was lost) or before it (it didn't).</summary>
    public Exception? ThrowAfter { get; set; }
    public Exception? ThrowBefore { get; set; }

    /// <summary>What the mailbox holds after a write, if not what was written (someone else's change in between).</summary>
    public Setting? Instead { get; set; }

    public List<(string? Text, DateTime? Until)> Statuses { get; } = [];

    /// <summary>Reading the calendar throws this until it's cleared.</summary>
    public Exception? EventsFail { get; set; }

    /// <summary>How many times the calendar has been read (each read is one request here), and every request.</summary>
    public int CalendarReads { get; private set; }
    public int Requests { get; private set; }

    public IReadOnlyList<CalEvent> Events(DateOnly first, DateOnly last)
    {
        CalendarReads++;
        Requests++;
        return EventsFail is { } fail ? throw fail :
            Items.Where(e => e.End > first.ToDateTime(TimeOnly.MinValue) && e.Start < last.AddDays(1).ToDateTime(TimeOnly.MinValue)).ToList();
    }

    public Setting Read()
    {
        Requests++;
        return Current;
    }

    public void Schedule(Reply reply, bool keepStart)
    {
        Requests++;
        if (ThrowBefore is { } before)
            throw before;
        Writes.Add($"schedule {reply.StartUtc:yyyy-MM-dd HH:mm} {reply.EndUtc:yyyy-MM-dd HH:mm}{(keepStart ? " keep-start" : "")}");
        var start = keepStart ? Current.StartUtc : reply.StartUtc;
        Current = Instead ?? new Setting("scheduled", start, reply.EndUtc, Wrap(reply.Internal), Wrap(reply.External), reply.Audience);
        if (ThrowAfter is { } after)
            throw after;
    }

    public void Disable()
    {
        Requests++;
        Writes.Add("disable");
        Current = Current with { Status = "disabled" };
    }

    public bool CanWrite() => Writable;

    public void StatusMessage(string? text, DateTime? untilUtc)
    {
        Requests += 2;   // who you are, then the message, as GraphOffice does
        Statuses.Add((text, untilUtc));
    }

    private string Wrap(string html) => WrapHtml ? $"<html>\r\n<head><style>p {{ margin: 0 }}</style></head><body>\r\n{html.Replace("</p><p>", "</p>\r\n<p>")}\r\n</body>\r\n</html>" : html;

    /// <summary>An all-day leave entry, as an HR system's sync writes one: 00:00 to 23:59, the job title in brackets.</summary>
    public void Leave(string first, string last, string subject = "Holiday (Example Role)") =>
        Items.Add(new CalEvent(subject, DateTime.Parse(first + "T00:00"), DateTime.Parse(last + "T23:59"), false, "busy", [], true, 0));

    public void BankHoliday(string date) =>
        Items.Add(new CalEvent("Bank holiday", DateTime.Parse(date + "T09:00"), DateTime.Parse(date + "T17:00"), false, "oof", ["Bank holiday"], true, 0));

    public void Add(string subject, string start, string end, bool allDay = false, string showAs = "busy", bool mine = true, int attendees = 0) =>
        Items.Add(new CalEvent(subject, DateTime.Parse(start), DateTime.Parse(end), allDay, showAs, [], mine, attendees));
}

/// <summary>A settings file, a fake office and a clock, in a folder of their own.</summary>
internal sealed class World : IDisposable
{
    public string Dir { get; } = TestTemp.NewFolder("world");
    public FakeOffice Office { get; } = new();
    public DateTime Now { get; set; } = new(2027, 3, 1, 9, 0, 0);   // a Monday
    public List<string> Notified { get; } = [];
    public StringWriter Out { get; private set; } = new();
    public StringWriter Err { get; private set; } = new();

    public const string Base = """
        time_zone = "GMT Standard Time"
        log_file = "ooo.log"
        state_file = "state.json"
        mode = "ask"
        [leave]
        min_working_days = 3
        internal = '''
        I'm on leave, back on {return_day}.

        Please contact {cover} & the team.
        '''
        external = "I'm away until {return_day}."
        [conference]
        subjects = '\b(conference|summit|example expo)\b'
        ignore_subjects = '^\s*book\b|\?\s*$'
        internal = "At {event} until {last_day}; back {return_day}."
        external = "At {event}."
        [placeholders]
        cover = "Alex Example"
        [review]
        file = "pending.json"
        source = "calendar-out-of-office"
        """;

    public World(string? extra = null, string settings = Base)
    {
        File.WriteAllText(Path.Combine(Dir, "config.toml"), settings + "\n" + (extra ?? ""));
        // The outbound guard's kit tier, as the kit writes it beside the settings (without it every reply is held).
        File.WriteAllText(Path.Combine(Dir, "outbound-guard-kit.toml"), BackgroundTools.Outbound.OutboundGuard.KitTierText);
    }

    public string ConfigPath => Path.Combine(Dir, "config.toml");

    public Config Config => Config.Load(ConfigPath);

    /// <summary>How a run retries just after a wake; off unless a test is about it.</summary>
    public WinBackground.SettleOptions Settle { get; set; } = SettleTests.Off;

    /// <summary>The office each command gets: the fake one unless a test gives the real GraphOffice over a GraphMailbox.</summary>
    public Func<Config, IOffice>? OfficeFor { get; set; }

    public string Log => File.Exists(Path.Combine(Dir, "ooo.log")) ? File.ReadAllText(Path.Combine(Dir, "ooo.log")) : "";

    /// <summary>The run's time awake and asleep for its done line; null: the real clock.</summary>
    public Func<(TimeSpan Awake, TimeSpan Asleep)>? RunTime { get; set; }

    public CliHost Host => new()
    {
        Settle = Settle,
        RunTime = RunTime,
        Out = Out,
        Err = Err,
        Now = () => Now,
        Office = OfficeFor ?? (_ => Office),
        Notify = (title, lines) => Notified.Add(title + ": " + string.Join(" | ", lines)),
        Lock = false,
        Env = name => name == "LOCALAPPDATA" ? Dir : null,
    };

    public int Cli(params string[] args)
    {
        Out = new StringWriter();
        Err = new StringWriter();
        return OutOfOffice.Cli.Run(["--config", ConfigPath, .. args], Host);
    }

    public JsonObject State => OutOfOffice.State.Load(Path.Combine(Dir, "state.json"));

    public List<JsonObject> Items =>
        File.Exists(Path.Combine(Dir, "pending.json"))
            ? (JsonNode.Parse(File.ReadAllText(Path.Combine(Dir, "pending.json")))!["items"] as JsonArray ?? []).OfType<JsonObject>().ToList()
            : [];

    public void Dispose() => TestTemp.Delete(Dir);
}
