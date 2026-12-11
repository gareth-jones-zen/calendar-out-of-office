using System.Text.Json.Nodes;
using WinBackground;

namespace OutOfOffice.Tests;

/// <summary>The write door: the pause (soft, hard, unreadable; held, counted once, raised, written on resume) and the
/// outbound guard on the reply's text (internal and external profiles, overrides by hand, held unattended), with the
/// fixture term never in any output. Made-up names and terms only.</summary>
public sealed class GateTests : IDisposable
{
    private const string Term = "Bluebell";
    private const string Alias = "code name A";

    private const string Gates = """
        pause_file = "pause.json"
        journal_file = "journal.jsonl"
        org_domains = ["example.com"]
        """;

    private const string OwnerTier = """
        [[term]]
        alias = "code name A"
        term = "Bluebell"
        heard = ["blue bell"]
        why = "A made-up need-to-know term for the tests"
        """;

    private readonly World w;

    public GateTests()
    {
        w = new World(null, World.Base.Replace("mode = \"ask\"", $"mode = \"ask\"\n{Gates}"));
        File.WriteAllText(Path.Combine(w.Dir, "outbound-guard.toml"), OwnerTier);
        w.Office.Leave("2027-03-10", "2027-03-12");   // Wed to Fri; Monday 1 March now
    }

    public void Dispose() => w.Dispose();

    private static World ActWorld(string? cover = null, string? external = null)
    {
        var settings = World.Base.Replace("mode = \"ask\"", $"mode = \"act\"\n{Gates}");
        if (cover is not null)
            settings = settings.Replace("cover = \"Alex Example\"", $"cover = \"{cover}\"");
        if (external is not null)
            settings = settings.Replace("external = \"I'm away until {return_day}.\"", $"external = \"{external}\"");
        var world = new World(null, settings);
        File.WriteAllText(Path.Combine(world.Dir, "outbound-guard.toml"), OwnerTier);
        world.Office.Leave("2027-03-10", "2027-03-12");
        world.Now = new DateTime(2027, 3, 4, 9, 0, 0);   // a Thursday: act mode writes from Tue 2 March
        return world;
    }

    private string PausePath => Path.Combine(w.Dir, "pause.json");

    private static DateTimeOffset At(World world) => new(world.Now, TimeSpan.Zero);   // March: GMT

    private static void Pause(World world, bool hard = false, string? tool = null) =>
        PauseFile.Pause(Path.Combine(world.Dir, "pause.json"), tool is null ? null : [tool], At(world).AddHours(-1), reason: "a test", hard: hard);

    private static List<JsonObject> Of(World world, string source, string type) =>
        world.Items.Where(i => i["source"]?.ToString() == source && i["type"]?.ToString() == type).ToList();

    private static string Journal(World world) =>
        File.Exists(Path.Combine(world.Dir, "journal.jsonl")) ? File.ReadAllText(Path.Combine(world.Dir, "journal.jsonl")) : "";

    /// <summary>Everything the tool wrote that anyone might see: the console, the log, the review queue, the journal,
    /// the state.</summary>
    private static string Everything(World world) =>
        world.Out.ToString() + world.Err.ToString() + world.Log + Journal(world)
        + (File.Exists(Path.Combine(world.Dir, "pending.json")) ? File.ReadAllText(Path.Combine(world.Dir, "pending.json")) : "")
        + (File.Exists(Path.Combine(world.Dir, "state.json")) ? File.ReadAllText(Path.Combine(world.Dir, "state.json")) : "");

    private static void Approve(World world)
    {
        // Act mode writes only messages approved by hand once: approve with a period, then turn it off again.
        world.Office.Leave("2027-02-03", "2027-02-05");
        var now = world.Now;
        world.Now = new DateTime(2027, 1, 25, 9, 0, 0);
        Assert.Equal(0, world.Cli("apply", "leave-2027-02-03", "--yes"));
        world.Office.Items.RemoveAll(e => e.Start.Month == 2);
        world.Office.Current = Setting.Disabled;
        world.Now = now;
        File.Delete(Path.Combine(world.Dir, "pending.json"));
        var state = world.State;
        state.Remove("written");
        State.Save(Path.Combine(world.Dir, "state.json"), state);
        world.Office.Writes.Clear();
    }

    [Fact]
    public void Capabilities_names_the_pause_and_the_guard()
    {
        Assert.Equal(0, w.Cli("capabilities"));
        Assert.Equal(["pause", "outbound-guard"], w.Out.ToString().Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
    }

    [Fact]
    public void Paused_act_mode_writes_nothing_counts_once_raises_and_writes_on_resume()
    {
        using var act = ActWorld();
        Approve(act);
        Pause(act);
        Assert.Equal(0, act.Cli("run"));
        Assert.Equal(0, act.Cli("run"));
        Assert.Equal(0, act.Cli("run"));
        Assert.Empty(act.Office.Writes);
        var held = Assert.Single(Of(act, "pause", "held"));
        Assert.Equal(1, (int)held["counts"]!["automatic reply"]!);   // three runs, one write held
        Assert.Equal("calendar-out-of-office: 1 automatic reply held while paused", held["title"]!.ToString());
        var mine = Assert.Single(Of(act, "calendar-out-of-office", "paused"));
        Assert.Contains("wasn't scheduled", mine["title"]!.ToString());
        Assert.Contains("held, nothing sent", act.Log);

        PauseFile.Resume(Path.Combine(act.Dir, "pause.json"), null, At(act));
        Assert.Equal(0, act.Cli("run"));
        Assert.Equal(["schedule 2027-03-09 17:30 2027-03-15 08:00"], act.Office.Writes);
        Assert.Empty(Of(act, "calendar-out-of-office", "paused"));   // done once written
        Assert.Null(act.State["paused_held"]);
    }

    [Fact]
    public void A_pause_of_another_tool_holds_nothing_here()
    {
        using var act = ActWorld();
        Approve(act);
        Pause(act, tool: "mail-triage");
        act.Cli("run");
        Assert.Single(act.Office.Writes);
    }

    [Fact]
    public void Paused_a_changed_period_is_raised_not_rewritten_and_a_cancelled_one_left_on()
    {
        Assert.Equal(0, w.Cli("apply", "leave-2027-03-10", "--yes"));
        w.Office.Leave("2027-03-15", "2027-03-16");
        Pause(w);
        w.Cli("run");
        w.Cli("run");
        Assert.Single(w.Office.Writes);   // only the apply
        Assert.Contains("longer now) wasn't rewritten", Assert.Single(Of(w, "calendar-out-of-office", "paused"))["title"]!.ToString());
        w.Office.Items.Clear();
        w.Cli("run");
        Assert.Single(w.Office.Writes);   // not turned off either
        Assert.Equal(2, (int)Assert.Single(Of(w, "pause", "held"))["counts"]!.AsObject().Sum(c => (int)c.Value!));
        PauseFile.Resume(PausePath, null, At(w));
        w.Cli("run");
        Assert.Equal("disable", w.Office.Writes[^1]);
    }

    [Fact]
    public void A_dry_run_says_what_a_paused_run_would_hold()
    {
        using var act = ActWorld();
        Approve(act);
        Pause(act);
        Assert.Equal(0, act.Cli("run", "--dry-run"));
        Assert.Contains("(paused: a run would hold this", act.Out.ToString());
        Assert.Empty(Of(act, "pause", "held"));
        Assert.Equal(0, act.Cli("plan"));
        Assert.Contains("Paused (all) since 08:00, until resumed: a test: held, nothing sent.", act.Out.ToString());
    }

    [Fact]
    public void By_hand_a_soft_pause_goes_and_says_so()
    {
        Pause(w);
        Assert.Equal(0, w.Cli("apply", "leave-2027-03-10", "--yes"));
        Assert.Single(w.Office.Writes);
        Assert.Contains("this goes because you ran it by hand", w.Out.ToString());
        Assert.Empty(Of(w, "pause", "held"));
        Assert.Contains("goes because it was run by hand", w.Log);
        Assert.Equal(0, w.Cli("clear", "--yes"));
        Assert.Equal("disable", w.Office.Writes[^1]);
    }

    [Fact]
    public void By_hand_a_hard_pause_refuses_with_exit_2()
    {
        Assert.Equal(0, w.Cli("apply", "leave-2027-03-10", "--yes"));
        Pause(w, hard: true);
        Assert.Equal(2, w.Cli("apply", "leave-2027-03-10", "--external-audience", "none", "--yes"));
        Assert.Contains("`right-hand resume` first", w.Err.ToString());
        Assert.Equal(2, w.Cli("clear", "--yes"));
        Assert.Single(w.Office.Writes);
        Assert.Null(w.State["writing"]);
        Assert.Empty(Of(w, "pause", "held"));   // the person is there: nothing raised
    }

    [Fact]
    public void A_pause_file_that_wont_read_holds_by_hand_too()
    {
        File.WriteAllText(PausePath, "not json");
        Assert.Equal(2, w.Cli("apply", "leave-2027-03-10", "--yes"));
        Assert.Contains("The pause file", w.Err.ToString());
        Assert.Empty(w.Office.Writes);
    }

    [Fact]
    public void A_term_in_the_internal_message_holds_apply_with_exit_2_and_masks_it()
    {
        using var g = ActWorld(cover: Term + " desk");
        Assert.Equal(0, g.Cli("apply", "leave-2027-03-10"));   // the preview shows what would hold
        Assert.Contains($"need-to-know {Alias}", g.Out.ToString());
        Assert.Contains($"--allow-term \"{Alias}\"", g.Out.ToString());
        Assert.Equal(2, g.Cli("apply", "leave-2027-03-10", "--yes"));
        Assert.Empty(g.Office.Writes);
        Assert.Null(g.State["writing"]);
        Assert.Contains("█████", g.Err.ToString());
        Assert.Empty(Of(g, "outbound", "held"));   // by hand: exit 2 tells them
        Assert.DoesNotContain(Term, Everything(g), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void An_override_by_hand_sends_once_and_is_journalled()
    {
        using var g = ActWorld(cover: Term + " desk");
        Assert.Equal(0, g.Cli("apply", "leave-2027-03-10", "--allow-term", Alias, "--yes"));
        Assert.Single(g.Office.Writes);
        var line = Assert.Single(Journal(g).Split('\n', StringSplitOptions.RemoveEmptyEntries));
        var entry = JsonNode.Parse(line)!;
        Assert.Equal("override", entry["what"]!.ToString());
        Assert.Equal("hand", entry["by"]!.ToString());
        Assert.Contains(Alias, entry["rule"]!.ToString());
        Assert.DoesNotContain(Term, Everything(g), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Unattended_a_term_holds_the_write_and_raises_outbound_held_once()
    {
        using var g = ActWorld(cover: Term + " desk");
        // Approve the messages by hand once (with the override), then let act mode meet them on its own.
        g.Office.Leave("2027-02-03", "2027-02-05");
        g.Now = new DateTime(2027, 1, 25, 9, 0, 0);
        Assert.Equal(0, g.Cli("apply", "leave-2027-02-03", "--allow-term", Alias, "--yes"));
        g.Office.Items.RemoveAll(e => e.Start.Month == 2);
        g.Office.Current = Setting.Disabled;
        var state = g.State;
        state.Remove("written");
        State.Save(Path.Combine(g.Dir, "state.json"), state);
        g.Office.Writes.Clear();
        g.Now = new DateTime(2027, 3, 4, 9, 0, 0);
        File.Delete(Path.Combine(g.Dir, "pending.json"));

        Assert.Equal(0, g.Cli("run"));
        Assert.Equal(0, g.Cli("run"));
        Assert.Empty(g.Office.Writes);
        var held = Assert.Single(Of(g, "outbound", "held"));
        Assert.Contains($"need-to-know {Alias}", held["title"]!.ToString());
        Assert.DoesNotContain(Term, Everything(g), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_proposed_items_messages_show_the_alias_not_the_term()
    {
        using var g = ActWorld(cover: Term + " desk");
        g.Cli("run");
        var item = Assert.Single(Of(g, "calendar-out-of-office", "proposed"));
        Assert.Contains($"[{Alias}]", item["internal"]!.ToString());
        Assert.DoesNotContain(Term, Everything(g), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_phone_number_holds_the_external_message_but_not_the_internal_one()
    {
        using (var inside = ActWorld(cover: "the desk on 07700 900123"))
        {
            Assert.Equal(0, inside.Cli("apply", "leave-2027-03-10", "--yes"));   // internal profile: a phone number is a signature
            Assert.Single(inside.Office.Writes);
        }
        using var outside = ActWorld(external: "Call the desk on 07700 900123.");
        Assert.Equal(2, outside.Cli("apply", "leave-2027-03-10", "--yes"));
        Assert.Contains("outbound guard (external)", outside.Err.ToString());
        Assert.Contains("--allow personal-data-1", outside.Err.ToString());
        Assert.Empty(outside.Office.Writes);
        Assert.Equal(0, outside.Cli("apply", "leave-2027-03-10", "--allow", "personal-data-1", "--yes"));
        Assert.Single(outside.Office.Writes);
        Assert.DoesNotContain("nothing found to allow", outside.Out.ToString());   // used by the external message
    }

    [Fact]
    public void No_one_outside_means_the_external_message_isnt_checked()
    {
        using var outside = ActWorld(external: "Call the desk on 07700 900123.");
        Assert.Equal(0, outside.Cli("apply", "leave-2027-03-10", "--external-audience", "none", "--yes"));
        Assert.Single(outside.Office.Writes);
    }

    [Fact]
    public void Without_the_kit_tier_every_reply_is_held()
    {
        File.Delete(Path.Combine(w.Dir, "outbound-guard-kit.toml"));
        Assert.Equal(2, w.Cli("apply", "leave-2027-03-10", "--yes"));
        Assert.Contains("outbound-guard-kit.toml", w.Err.ToString());
        Assert.Empty(w.Office.Writes);
        // Turning a reply off sends no text: the guard isn't asked.
        w.Office.Current = new Setting("alwaysEnabled", null, null, "<p>x</p>", "<p>x</p>", "all");
        Assert.Equal(0, w.Cli("clear", "--force", "--yes"));
        Assert.Equal(["disable"], w.Office.Writes);
    }

    [Fact]
    public void Config_writes_the_kit_tier_beside_a_new_settings_file()
    {
        var dir = TestTemp.NewFolder("config-guard");
        try
        {
            var path = Path.Combine(dir, "config.toml");
            var host = new CliHost { Out = new StringWriter(), Err = new StringWriter(), Env = _ => null };
            Assert.Equal(0, Cli.Run(["--config", path, "config"], host));
            Assert.Equal(BackgroundTools.Outbound.OutboundGuard.KitTierText, File.ReadAllText(Path.Combine(dir, "outbound-guard-kit.toml")));
            Assert.Contains("kit tier", host.Out.ToString());
        }
        finally
        {
            TestTemp.Delete(dir);
        }
    }
}
