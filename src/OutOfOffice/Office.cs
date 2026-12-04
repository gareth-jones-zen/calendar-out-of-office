using System.Globalization;
using System.Text.Json.Nodes;
using M365Graph;
using WinBackground;

namespace OutOfOffice;

/// <summary>The automatic-reply setting as the mailbox holds it: the status (disabled, alwaysEnabled, scheduled), the
/// window in UTC (null when not set), the two messages (HTML) and who outside gets one.</summary>
public sealed record Setting(string Status, DateTime? StartUtc, DateTime? EndUtc, string Internal, string External, string Audience)
{
    public static readonly Setting Disabled = new("disabled", null, null, "", "", "none");

    /// <summary>The same comparison as <see cref="Reply.Fingerprint"/>, for a scheduled setting.</summary>
    public string Fingerprint() => Planner.Hash(
        $"{StartUtc:yyyy-MM-ddTHH:mm}|{EndUtc:yyyy-MM-ddTHH:mm}|{Planner.Plain(Internal)}|{Planner.Plain(External)}|{Audience}");

    /// <summary>Whether it's sending nothing now or later: disabled, or a schedule already over.</summary>
    public bool Idle(DateTime nowUtc) => Status == "disabled" || (Status == "scheduled" && EndUtc is { } end && end <= nowUtc);
}

/// <summary>What a run reads and writes. GraphOffice is the real one; tests give a fake.</summary>
public interface IOffice
{
    /// <summary>Every event from first to last (inclusive), local time.</summary>
    IReadOnlyList<CalEvent> Events(DateOnly first, DateOnly last);

    /// <summary>The automatic-reply setting now (MailboxSettings.Read).</summary>
    Setting Read();

    /// <summary>Schedule a reply (MailboxSettings.ReadWrite). Only the start is left out when it has already passed.</summary>
    void Schedule(Reply reply, bool keepStart);

    /// <summary>Turn the reply off (MailboxSettings.ReadWrite).</summary>
    void Disable();

    /// <summary>Whether a write can be made without a sign-in: the write permission is in the cached sign-in.</summary>
    bool CanWrite();

    /// <summary>Why a write can't be made, and the fix (0.7.1): MailboxSettings.ReadWrite not consented, needing an
    /// admin, or the sign-in expired. Null when it can.</summary>
    PermissionProblem? WriteProblem() => CanWrite() ? null
        : PermissionProblems.NotConsented(GraphOffice.WriteScopes, null, GraphOffice.WriteContext, mayNeedAdmin: true);

    /// <summary>A Teams status message until the given time (Presence.ReadWrite), or null to clear it.</summary>
    void StatusMessage(string? text, DateTime? untilUtc);

    /// <summary>Graph requests made so far (each page of the calendar is one; a retry inside one isn't counted, the
    /// library logs those), for the run's done line (0.9.0).</summary>
    int Requests { get; }
}

/// <summary>Your calendar and mailbox settings through Microsoft Graph.
///
/// <para><b>Reads</b> need Calendars.ReadWrite (shared with the other calendar tools' sign-in) and MailboxSettings.Read;
/// <b>writes</b> MailboxSettings.ReadWrite, and Presence.ReadWrite for the optional Teams status message.</para></summary>
public sealed class GraphOffice(GraphClient graph, TimeZoneInfo zone) : IOffice
{
    public static readonly string[] CalendarScopes = ["Calendars.ReadWrite"];
    public static readonly string[] ReadScopes = ["MailboxSettings.Read"];
    public static readonly string[] WriteScopes = ["MailboxSettings.ReadWrite"];
    public static readonly string[] PresenceScopes = ["Presence.ReadWrite"];

    /// <summary>What each optional permission is for, for a message that says which kind of problem it is and the fix
    /// (background-tools-lib's PermissionProblems, 0.7.1).</summary>
    public static PermissionContext WriteContext { get; } = new(Cli.Prog) { Feature = "scheduling the automatic reply" };

    public static PermissionContext PresenceContext { get; } = new(Cli.Prog) { Feature = "the Teams status message" };

    /// <summary>Each optional permission, held or not, with the fix where it isn't: for `sign-in`'s summary.</summary>
    public static IReadOnlyList<string> Permissions(GraphClient graph, Config config)
    {
        var lines = new List<string>();
        foreach (var (scopes, context, used) in new[] { (WriteScopes, WriteContext, true), (PresenceScopes, PresenceContext, config.TeamsStatusMessage) })
        {
            var why = graph.ExplainMissing(scopes, context);
            lines.Add($"  {string.Join(", ", scopes)} ({context.Feature}{(used ? "" : ", not used: teams_status_message is off")}): "
                      + (why is null ? "granted" : why.Message));
        }
        return lines;
    }

    private const string Select = "subject,start,end,isAllDay,showAs,categories,isOrganizer,attendees,isCancelled,responseStatus";

    private Dictionary<string, string> Headers => new() { ["Prefer"] = $"outlook.timezone=\"{zone.Id}\"" };

    private string Utc(DateOnly day) =>
        TimeZoneInfo.ConvertTimeToUtc(day.ToDateTime(TimeOnly.MinValue), zone).ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);

    private int requests;

    public int Requests => Volatile.Read(ref requests);

    private void Counted() => Interlocked.Increment(ref requests);

    /// <summary>Every page, following @odata.nextLink as GraphClient.PagesAsync does, each page counted.</summary>
    public IReadOnlyList<CalEvent> Events(DateOnly first, DateOnly last)
    {
        var events = new List<CalEvent>();
        string? next = $"/me/calendarView?startDateTime={Utc(first)}&endDateTime={Utc(last.AddDays(1))}&$select={Select}&$top=250";
        while (!string.IsNullOrEmpty(next))
        {
            Counted();
            var page = graph.GetAsync(next, CalendarScopes, Headers).GetAwaiter().GetResult();
            if (page["value"] is JsonArray items)
                events.AddRange(items.OfType<JsonObject>().Select(ReadEvent));
            next = page["@odata.nextLink"] is JsonValue link && link.TryGetValue<string>(out var url) ? url : null;
        }
        return events;
    }

    public Setting Read()
    {
        Counted();
        var o = graph.GetAsync("/me/mailboxSettings/automaticRepliesSetting", ReadScopes).GetAwaiter().GetResult();
        return Parse(o);
    }

    public void Schedule(Reply reply, bool keepStart)
    {
        var setting = new JsonObject
        {
            ["status"] = "scheduled",
            ["scheduledEndDateTime"] = Stamp(reply.EndUtc),
            ["internalReplyMessage"] = reply.Internal,
            ["externalReplyMessage"] = reply.External,
            ["externalAudience"] = reply.Audience,
        };
        if (!keepStart)
            setting["scheduledStartDateTime"] = Stamp(reply.StartUtc);
        // Sent once: an automatic reply answers people, so a write that may have landed is never repeated blind.
        // A 5xx, a timeout or a dropped connection after sending throws GraphDeliveryUnknownException, and
        // Runner.Write reads the setting back to see whether it landed.
        Counted();
        graph.RequestAsync("/me/mailboxSettings", HttpMethod.Patch, new JsonObject { ["automaticRepliesSetting"] = setting }, WriteScopes,
            policy: GraphRetryPolicy.Write).GetAwaiter().GetResult();
    }

    /// <summary>Sent once and read back, as <see cref="Schedule"/>.</summary>
    public void Disable()
    {
        Counted();
        graph.RequestAsync("/me/mailboxSettings", HttpMethod.Patch,
            new JsonObject { ["automaticRepliesSetting"] = new JsonObject { ["status"] = "disabled" } }, WriteScopes,
            policy: GraphRetryPolicy.Write).GetAwaiter().GetResult();
    }

    public bool CanWrite()
    {
        try
        {
            graph.TokenAsync(WriteScopes, interactive: false).GetAwaiter().GetResult();
            return true;
        }
        catch (SignInNeededException)
        {
            return false;
        }
    }

    public PermissionProblem? WriteProblem()
    {
        try
        {
            graph.TokenAsync(WriteScopes, interactive: false).GetAwaiter().GetResult();
            return null;
        }
        catch (SignInNeededException error)
        {
            return graph.Explain(error, WriteScopes, WriteContext);
        }
    }

    public void StatusMessage(string? text, DateTime? untilUtc)
    {
        Counted();
        var me = graph.GetAsync("/me?$select=id", ["User.Read"]).GetAwaiter().GetResult();
        var id = me["id"]?.GetValue<string>() ?? throw new InvalidOperationException("Graph didn't say who you are.");
        var message = new JsonObject { ["message"] = new JsonObject { ["content"] = text ?? "", ["contentType"] = "text" } };
        if (text is not null && untilUtc is { } until)
            message["expiryDateTime"] = Stamp(until);
        try
        {
            // Retried as a read: setting the same status message again notifies nobody and leaves the same message.
            Counted();
            graph.RequestAsync($"/users/{Uri.EscapeDataString(id)}/presence/setStatusMessage", HttpMethod.Post,
                new JsonObject { ["statusMessage"] = message }, PresenceScopes, policy: GraphRetryPolicy.Read).GetAwaiter().GetResult();
        }
        catch (Exception error) when (error is SignInNeededException or GraphRequestException { Status: System.Net.HttpStatusCode.Unauthorized or System.Net.HttpStatusCode.Forbidden })
        {
            // Which kind, and the fix (0.7.1): Presence.ReadWrite not consented or needing an admin, or refused.
            if (graph.Explain(error, PresenceScopes, PresenceContext, "setStatusMessage") is not { } why)
                throw;
            if (why.Kind == PermissionProblemKind.RefusedByGraph)
                throw new InvalidOperationException($"The Teams status message wasn't set: {why.Message}", error);
            throw new SignInNeededException($"The Teams status message wasn't set: {why.Message}", why, error);
        }
    }

    private static JsonObject Stamp(DateTime utc) => new()
    {
        ["dateTime"] = utc.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture),
        ["timeZone"] = "UTC",
    };

    /// <summary>The setting from Graph's automaticRepliesSetting.</summary>
    internal static Setting Parse(JsonObject o) => new(
        Text(o, "status") ?? "disabled",
        When(o["scheduledStartDateTime"]), When(o["scheduledEndDateTime"]),
        Text(o, "internalReplyMessage") ?? "", Text(o, "externalReplyMessage") ?? "", Text(o, "externalAudience") ?? "none");

    /// <summary>A dateTimeTimeZone as UTC: "UTC" or a Windows (or IANA) zone name.</summary>
    internal static DateTime? When(JsonNode? node)
    {
        if (node is not JsonObject o || Text(o, "dateTime") is not { } text)
            return null;
        var local = DateTime.Parse(text[..Math.Min(19, text.Length)], CultureInfo.InvariantCulture, DateTimeStyles.None);
        var name = Text(o, "timeZone") ?? "UTC";
        if (name.Equals("UTC", StringComparison.OrdinalIgnoreCase) || name.Equals("Etc/UTC", StringComparison.OrdinalIgnoreCase))
            return DateTime.SpecifyKind(local, DateTimeKind.Utc);
        try
        {
            return TimeZoneInfo.ConvertTimeToUtc(DateTime.SpecifyKind(local, DateTimeKind.Unspecified), TimeZoneInfo.FindSystemTimeZoneById(name));
        }
        catch (Exception error) when (error is TimeZoneNotFoundException or InvalidTimeZoneException)
        {
            return DateTime.SpecifyKind(local, DateTimeKind.Utc);
        }
    }

    internal static CalEvent ReadEvent(JsonObject o) => new(
        Text(o, "subject") ?? "", Time(o["start"]), Time(o["end"]), Flag(o, "isAllDay"), Text(o, "showAs") ?? "unknown",
        (o["categories"] as JsonArray)?.Select(c => c?.GetValue<string>() ?? "").Where(c => c.Length > 0).ToList() ?? [],
        o["isOrganizer"] is not JsonValue v || !v.TryGetValue<bool>(out var organiser) || organiser,
        (o["attendees"] as JsonArray)?.OfType<JsonObject>().Count(a => Text(a, "type") != "resource") ?? 0,
        Flag(o, "isCancelled"),
        (o["responseStatus"] as JsonObject) is { } r && Text(r, "response") == "declined");

    internal static DateTime Time(JsonNode? node)
    {
        var text = (node as JsonObject) is { } o ? Text(o, "dateTime") : null;
        return text is null ? default : DateTime.Parse(text[..Math.Min(19, text.Length)], CultureInfo.InvariantCulture, DateTimeStyles.None);
    }

    internal static string? Text(JsonObject o, string key) =>
        o[key] is JsonValue v && v.TryGetValue<string>(out var s) ? s : null;

    private static bool Flag(JsonObject o, string key) =>
        o[key] is JsonValue v && v.TryGetValue<bool>(out var b) && b;

    public static GraphClient Client(Config config) => new(new GraphClientOptions
    {
        CachePath = config.MsalCache ?? M365Graph.Graph.DefaultCachePath,
        Tenant = config.Tenant,
        LoginHint = config.LoginHint,
        Scopes = CalendarScopes,
        SignInHint = "At a console, run: calendar-out-of-office sign-in",
        Log = Logger.Create(config.LogFile),
    });
}
