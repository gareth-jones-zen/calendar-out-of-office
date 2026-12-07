using System.Text.RegularExpressions;

namespace OutOfOffice.Tests;

/// <summary>0.9.0 (tool performance review, rec 11): plan reads the calendar once, show and clear don't read it, and each
/// scheduled run logs a done line with how long it took, the events read and the Graph requests made.</summary>
public sealed class ReadOnceTests : IDisposable
{
    private readonly World w = new();
    private readonly GraphMailbox mailbox = new();

    public ReadOnceTests() => w.Office.Leave("2027-03-10", "2027-03-12");   // Wed to Fri; Monday 1 March now

    public void Dispose() => w.Dispose();

    /// <summary>The real GraphOffice over a fake mailbox: three entries, two to a page, so a read is two requests.</summary>
    private void ThroughGraph()
    {
        mailbox.Event("Holiday (Example Role)", "2027-03-10T00:00:00", "2027-03-12T23:59:00");
        mailbox.Event("Team meeting", "2027-03-02T10:00:00", "2027-03-02T11:00:00");
        mailbox.Event("Design review", "2027-03-03T14:00:00", "2027-03-03T15:00:00");
        mailbox.PageSize = 2;
        w.OfficeFor = config => new GraphOffice(mailbox.Client(), config.TimeZone);
    }

    private static readonly Regex Done = new(@"done: (\d+) events? read; took \d+\.\ds, (\d+) Graph requests?\r?$", RegexOptions.Multiline);

    [Fact]
    public void Plan_reads_the_calendar_once_and_still_says_what_a_run_would_do()
    {
        Assert.Equal(0, w.Cli("plan"));
        Assert.Equal(1, w.Office.CalendarReads);
        Assert.Equal(2, w.Office.Requests);   // the calendar and the setting
        var output = w.Out.ToString();
        Assert.Contains("leave-2027-03-10: leave from Wednesday 10 March, back Monday 15 March (3 weekday(s) away)", output);
        Assert.Contains("leave-2027-03-10: to ask about: Tue 9 Mar 17:30 to Mon 15 Mar 08:00. `calendar-out-of-office apply leave-2027-03-10 --yes` schedules it.", output);
        Assert.Empty(w.Office.Writes);
        Assert.False(File.Exists(Path.Combine(w.Dir, "state.json")));
    }

    [Fact]
    public void Plan_through_graph_is_one_paged_calendar_read_and_one_setting_read()
    {
        ThroughGraph();
        Assert.Equal(0, w.Cli("plan"));
        Assert.Equal(2, mailbox.Count(GraphMailbox.CalendarView));   // one read, two pages (0.8.4: four)
        Assert.Equal(1, mailbox.Count(GraphMailbox.ReplySetting));   // (0.8.4: two)
        Assert.Contains("leave-2027-03-10: to ask about", w.Out.ToString());
    }

    [Fact]
    public void Plan_with_our_reply_on_follows_it_from_the_same_read()
    {
        w.Cli("apply", "leave-2027-03-10", "--yes");
        w.Office.Leave("2027-03-15", "2027-03-16");
        var reads = w.Office.CalendarReads;
        Assert.Equal(0, w.Cli("plan"));
        Assert.Equal(reads + 1, w.Office.CalendarReads);
        Assert.Contains("leave-2027-03-10: the period is longer, so the reply is rewritten: Tue 9 Mar 17:30 to Wed 17 Mar 08:00.", w.Out.ToString());
        Assert.Single(w.Office.Writes);   // the apply's; plan wrote nothing
    }

    [Fact]
    public void Show_reads_only_the_setting()
    {
        Assert.Equal(0, w.Cli("show"));
        Assert.Equal(0, w.Office.CalendarReads);
        Assert.Equal(1, w.Office.Requests);
        Assert.Equal("Automatic replies: disabled (off)", w.Out.ToString().Trim());

        w.Cli("apply", "leave-2027-03-10", "--yes");
        var reads = w.Office.CalendarReads;
        Assert.Equal(0, w.Cli("show"));
        Assert.Equal(reads, w.Office.CalendarReads);
        Assert.StartsWith("Automatic replies: scheduled (Tue 9 Mar 17:30 to Mon 15 Mar 08:00), written by calendar-out-of-office", w.Out.ToString());
        Assert.Contains("Last written by calendar-out-of-office: leave-2027-03-10 at", w.Out.ToString());
    }

    [Fact]
    public void Show_through_graph_makes_no_calendar_request()
    {
        ThroughGraph();
        Assert.Equal(0, w.Cli("show"));
        Assert.Equal(0, mailbox.Count(GraphMailbox.CalendarView));
        Assert.Equal(["GET /v1.0/me/mailboxSettings/automaticRepliesSetting"], mailbox.Requests);
    }

    [Fact]
    public void Clear_reads_no_calendar_and_still_knows_whose_the_reply_is()
    {
        Assert.Equal(0, w.Cli("clear", "--yes"));
        Assert.Contains("already off", w.Out.ToString());

        w.Cli("apply", "leave-2027-03-10", "--yes");
        var reads = w.Office.CalendarReads;
        Assert.Equal(0, w.Cli("clear"));
        Assert.Contains("Would turn off: scheduled, Tue 9 Mar 17:30 to Mon 15 Mar 08:00.", w.Out.ToString());
        Assert.Single(w.Office.Writes);
        Assert.Equal(0, w.Cli("clear", "--yes"));
        Assert.Equal("disable", w.Office.Writes[^1]);
        Assert.NotNull(w.State["hands_off"]!["leave-2027-03-10"]);   // ours, so that period is left alone after
        Assert.Null(w.State["written"]);
        Assert.Equal(reads, w.Office.CalendarReads);

        // One he set himself: still refused without --force, still without reading the calendar.
        w.Office.Current = new Setting("alwaysEnabled", null, null, "<p>Back soon</p>", "<p>Back soon</p>", "all");
        Assert.Equal(2, w.Cli("clear", "--yes"));
        Assert.Contains("wasn't written by calendar-out-of-office", w.Err.ToString());
        Assert.Equal(2, w.Office.Writes.Count);
        Assert.Equal(reads, w.Office.CalendarReads);
    }

    [Fact]
    public void Clear_through_graph_makes_no_calendar_request()
    {
        ThroughGraph();
        mailbox.Setting = new System.Text.Json.Nodes.JsonObject
        {
            ["status"] = "alwaysEnabled", ["externalAudience"] = "none", ["internalReplyMessage"] = "<p>mine</p>", ["externalReplyMessage"] = "",
        };
        Assert.Equal(0, w.Cli("clear", "--force"));   // his own: shown, nothing changed without --yes
        Assert.Contains("Would turn off: alwaysEnabled, on until turned off.", w.Out.ToString());
        Assert.Equal(0, mailbox.Count(GraphMailbox.CalendarView));
        Assert.Equal(["GET /v1.0/me/mailboxSettings/automaticRepliesSetting"], mailbox.Requests);
    }

    [Fact]
    public void A_scheduled_run_logs_a_done_line_with_the_events_and_requests()
    {
        ThroughGraph();
        Assert.Equal(0, w.Cli("run"));
        var done = Assert.Single(Done.Matches(w.Log));
        Assert.Equal("3", done.Groups[1].Value);
        Assert.Equal("3", done.Groups[2].Value);   // two calendar pages and the setting
        Assert.Contains(w.Items, i => i["type"]?.ToString() == "proposed");
        Assert.DoesNotContain("Holiday", w.Log);   // counts only, never a subject
    }

    [Fact]
    public void The_done_line_is_timed_awake_and_says_when_the_machine_slept_during_the_run()
    {
        // 0.9.2: on 6 Dec 2026 a run frozen by a weekend's sleep logged "done: 679 events read; took 131746.5s, 4 Graph requests".
        ThroughGraph();
        w.RunTime = () => (TimeSpan.FromSeconds(12.4), new TimeSpan(35, 31, 36));
        Assert.Equal(0, w.Cli("run"));
        Assert.EndsWith("done: 3 events read; took 12.4s, 3 Graph requests, plus 35 h 31 min asleep", w.Log.TrimEnd());
    }

    [Fact]
    public void The_done_line_is_as_it_was_when_the_machine_did_not_sleep()
    {
        ThroughGraph();
        w.RunTime = () => (TimeSpan.FromSeconds(8.14), TimeSpan.Zero);
        Assert.Equal(0, w.Cli("run"));
        Assert.EndsWith("done: 3 events read; took 8.1s, 3 Graph requests", w.Log.TrimEnd());
        Assert.Equal("done: 1 event read; took 0.5s, 1 Graph request, plus 40 s asleep",
            OutOfOffice.Cli.DoneLine(new OutOfOffice.Cli.Tally { Events = 1, Requests = 1 }, (TimeSpan.FromSeconds(0.5), TimeSpan.FromSeconds(40))));
    }

    [Fact]
    public void The_done_line_counts_a_write_and_its_read_back()
    {
        w.Cli("apply", "leave-2027-03-10", "--yes");
        w.Office.Leave("2027-03-15", "2027-03-16");
        Assert.Equal(0, w.Cli("run"));
        Assert.Equal("schedule 2027-03-09 17:30 2027-03-17 08:00", w.Office.Writes[^1]);
        var done = Assert.Single(Done.Matches(w.Log));
        Assert.Equal("2", done.Groups[1].Value);
        Assert.Equal("4", done.Groups[2].Value);   // calendar, setting, the write, its read-back
    }

    [Fact]
    public void Plan_show_a_dry_run_and_a_run_outside_the_schedule_log_no_done_line()
    {
        w.Cli("plan");
        w.Cli("show");
        w.Cli("run", "--dry-run");
        Assert.DoesNotContain("done:", w.Log);

        using var nights = new World("[schedule]\nhours = \"06:00-07:00\"");
        nights.Office.Leave("2027-03-10", "2027-03-12");
        Assert.Equal(0, nights.Cli("run"));
        Assert.Contains("outside the [schedule]", nights.Log);
        Assert.DoesNotContain("done:", nights.Log);
        Assert.Equal(0, nights.Office.CalendarReads);
    }

    [Fact]
    public void Only_a_dry_run_works_from_a_picture_already_read()
    {
        var runner = new Runner(w.Config, w.Office, w.Host);
        var state = new System.Text.Json.Nodes.JsonObject();
        var pic = runner.Look(state);
        Assert.Throws<ArgumentException>(() => runner.Run(state, dryRun: false, seen: pic));
        Assert.Throws<ArgumentException>(() => runner.Run(state, dryRun: true, seen: runner.Look(state, calendar: false)));
        Assert.Contains("leave-2027-03-10: to ask about: Tue 9 Mar 17:30 to Mon 15 Mar 08:00. `calendar-out-of-office apply leave-2027-03-10 --yes` schedules it.",
            runner.Run(state, dryRun: true, seen: pic));
        Assert.Equal(1, runner.CalendarReads);   // the second picture read only the setting
        Assert.Empty(w.Office.Writes);
    }
}
