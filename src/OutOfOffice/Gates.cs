using System.Globalization;
using System.Net;
using System.Text.Json.Nodes;
using ActivityJournal;
using BackgroundTools.Outbound;
using BackgroundTools.WriteDoor;
using WinBackground;

namespace OutOfOffice;

/// <summary>What the write door said about one change to the automatic reply: whether it goes, the lines for the person
/// (console only: findings masked), and the door's passes, journalled by <see cref="Sent"/> after the write.</summary>
public sealed record Gate(bool Go, HoldReason Reason, IReadOnlyList<string> Lines, IReadOnlyList<DoorPass> Passes, bool FirstHold = false)
{
    /// <summary>After the write (or one that may have reached Microsoft): each override made by hand is a journal line.</summary>
    public void Sent()
    {
        foreach (var pass in Passes.Where(p => p.Go))
            pass.Sent();
    }
}

/// <summary>
/// calendar-out-of-office's write door (background-tools-lib's WriteDoor), asked before every change to the automatic
/// reply: <b>the pause</b> (<c>pause_file</c>), then, for a reply being scheduled, <b>the outbound guard</b> on its text:
/// the internal message (and a conference's Teams status message) as going to the organisation (<c>org_domains</c>),
/// the external one as going outside. Turning a reply off sends no text: the pause only.
/// <para>A run's writes are <see cref="Actor.Auto"/>; <c>apply --yes</c> and <c>clear --yes</c> are
/// <see cref="Actor.Hand"/>, which a soft pause lets through and only they may override a finding
/// (<c>--allow-term</c>, <c>--allow</c>).</para>
/// <para>The door's <c>pause/held</c> item counts each held write. A run works out the same write again every 15
/// minutes, so a write already counted in this pause is asked through a second door that raises nothing: the count is
/// of writes held, not of runs. Which ones are kept in the state file (<c>paused_held</c>), never their text.</para>
/// </summary>
public sealed class Gates
{
    public const string WhatReply = "automatic reply";
    public const string WhatOff = "automatic reply turn-off";

    private readonly Config config;
    private readonly Func<DateTime> now;
    private readonly WriteDoor counting;
    private readonly WriteDoor quiet;

    private Gates(Config config, Func<DateTime> now, WriteDoor counting, WriteDoor quiet)
    {
        this.config = config;
        this.now = now;
        this.counting = counting;
        this.quiet = quiet;
    }

    /// <summary>Opens the door for one command: the guard's tiers are read here, once (a problem holds every reply
    /// written, and is logged); the pause file is read again at each write.</summary>
    public static Gates Open(Config config, Func<DateTime> now, Action<string> log)
    {
        DoorOptions Options(bool raise) => new()
        {
            Tool = Cli.Prog,
            PauseFile = config.PauseFile,
            GuardFolder = config.Folder,
            Guard = new GuardOptions { OrgDomains = config.OrgDomains },
            Journal = config.JournalFile is { } journal ? new Journal(journal, clock: () => Offset(config, now())) : null,
            Queue = raise ? config.Review?.Open(now) : null,
            Log = log,
            Clock = () => Offset(config, now()),
            Zone = config.TimeZone,
        };
        return new Gates(config, now, WriteDoor.Open(Options(true)), WriteDoor.Open(Options(false)));
    }

    /// <summary>The guard (null without its tiers, or when they didn't read), for <c>Redact</c>.</summary>
    public OutboundGuard? Guard => counting.Guard;

    public static DateTimeOffset Offset(Config config, DateTime local) =>
        new(DateTime.SpecifyKind(local, DateTimeKind.Unspecified), config.TimeZone.GetUtcOffset(local));

    /// <summary>The pause as it stands for this tool now (for plan and a dry run's lines; a read, nothing recorded).</summary>
    public PauseGate Pause() => counting.ReadPause().For(Cli.Prog, Offset(config, now()));

    /// <summary>A reply about to be scheduled (or, <paramref name="schedule"/> false, a conference's Teams status
    /// message alone): the pause, then the guard on the internal message with <paramref name="status"/>, then the
    /// external one when anyone outside gets it.</summary>
    /// <param name="key">The write, the same on every run that would make it ("schedule:leave-2027-03-10"), for the
    /// pause's count.</param>
    public Gate Reply(Actor by, Reply reply, string? status, bool schedule, string key, JsonObject state, Allowances? allow = null)
    {
        var (door, first) = Door(by, key, state);
        var inside = config.OrgDomains.Select(d => "colleagues@" + d).ToList();
        var internalBody = (schedule ? reply.Internal : "") + (status is null ? "" : $"<p>{WebUtility.HtmlEncode(status)}</p>");
        var passes = new List<DoorPass>
        {
            door.Check(new OutboundMessage
            {
                Tool = Cli.Prog,
                Channel = "automatic-reply",
                Destination = schedule ? "the internal automatic reply" : "the Teams status message",
                Recipients = inside,
                Body = internalBody,
                BodyFormat = TextFormat.Html,
                By = by,
            }, allow, WhatReply),
        };
        if (passes[0].Go && schedule && reply.Audience != "none")
            passes.Add(door.Check(new OutboundMessage
            {
                Tool = Cli.Prog,
                Channel = "automatic-reply",
                Destination = $"the external automatic reply ({Audience.Words(reply.Audience)})",
                Recipients = null,   // anyone outside: the external profile
                Body = reply.External,
                BodyFormat = TextFormat.Html,
                By = by,
            }, allow, WhatReply));
        var held = passes.FirstOrDefault(p => !p.Go);
        return new Gate(held is null, held?.Reason ?? HoldReason.None, Lines(passes, allow), passes, first && held?.Reason is HoldReason.Paused or HoldReason.PauseUnreadable);
    }

    /// <summary>Turning a reply off: no text, so the pause only.</summary>
    public Gate Off(Actor by, string key, JsonObject state)
    {
        var (door, first) = Door(by, key, state);
        var pass = door.Check(by, WhatOff);
        return new Gate(pass.Go, pass.Reason, pass.Lines, [pass], first && !pass.Go);
    }

    /// <summary>What a reply would meet at the door, for <c>apply</c>'s preview (nothing logged or raised): the pause's
    /// line and the guard's findings, masked.</summary>
    public IReadOnlyList<string> Preview(Reply reply, string? status, bool schedule, Allowances? allow)
    {
        var lines = new List<string>();
        var gate = Pause();
        if (gate.Note(Actor.Hand, Offset(config, now()), config.TimeZone) is { } note)
            lines.Add(note);
        if (counting.GuardProblem is { } problem)
        {
            lines.Add($"Would be held: {problem}.");
            return lines;
        }
        if (counting.Guard is not { } guard)
            return lines;
        var inside = config.OrgDomains.Select(d => "colleagues@" + d).ToList();
        var verdicts = new List<Verdict>
        {
            guard.Check(new OutboundMessage
            {
                Tool = Cli.Prog, Recipients = inside, BodyFormat = TextFormat.Html, By = Actor.Hand,
                Body = (schedule ? reply.Internal : "") + (status is null ? "" : $"<p>{WebUtility.HtmlEncode(status)}</p>"),
            }),
        };
        if (schedule && reply.Audience != "none")
            verdicts.Add(guard.Check(new OutboundMessage { Tool = Cli.Prog, Body = reply.External, BodyFormat = TextFormat.Html, By = Actor.Hand }));
        lines.AddRange(Unused(verdicts.Select(v => (v.PreviewLines(allow), v.Unused(allow))).ToList()));
        return lines;
    }

    /// <summary>The door for one write: the counting one, unless it's an unattended write this pause has already
    /// counted. Out of a pause, the record of what was counted goes.</summary>
    private (WriteDoor Door, bool First) Door(Actor by, string key, JsonObject state)
    {
        if (by == Actor.Hand)
            return (counting, false);
        var gate = Pause();
        if (!gate.Holds(Actor.Auto))
        {
            state.Remove("paused_held");
            return (counting, false);
        }
        var since = gate.Problem is not null ? "unreadable"
            : $"{gate.Scope} {gate.Entry?.Since.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture)}";
        if (state["paused_held"] is not JsonObject held || held["since"]?.GetValue<string>() != since)
            state["paused_held"] = held = new JsonObject { ["since"] = since, ["writes"] = new JsonArray() };
        var writes = (JsonArray)held["writes"]!;
        if (writes.Any(w => w?.GetValue<string>() == key))
            return (quiet, false);
        writes.Add((JsonNode?)JsonValue.Create(key));
        return (counting, true);
    }

    /// <summary>The console lines of both messages' passes, with an override reported unused only if neither used it.</summary>
    private static List<string> Lines(List<DoorPass> passes, Allowances? allow) =>
        Unused(passes.Select(p => (p.Lines, (IReadOnlyList<string>)(p.Verdict?.Unused(allow) ?? []))).ToList());

    private static List<string> Unused(List<(IReadOnlyList<string> Lines, IReadOnlyList<string> Unused)> parts)
    {
        var all = parts.Count;
        var unusedEverywhere = parts.SelectMany(p => p.Unused).GroupBy(u => u).Where(g => g.Count() == all).Select(g => g.Key).ToHashSet();
        var lines = new List<string>();
        foreach (var (partLines, _) in parts)
            foreach (var line in partLines)
            {
                const string tail = ": nothing found to allow";
                if (line.EndsWith(tail, StringComparison.Ordinal) && !unusedEverywhere.Contains(line.Trim()[..^tail.Length]))
                    continue;
                if (!lines.Contains(line))
                    lines.Add(line);
            }
        return lines;
    }
}
