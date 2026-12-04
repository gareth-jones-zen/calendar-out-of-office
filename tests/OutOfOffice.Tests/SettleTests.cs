using M365Graph;
using WinBackground;

namespace OutOfOffice.Tests;

/// <summary>The machine's wakes, made up: the last wake and no logon.</summary>
internal sealed class FakeWakes(Func<DateTime?> wake) : IWakeSource
{
    public DateTime? LastWakeUtc() => wake();
    public DateTime? LogonUtc() => null;
}

/// <summary>Settling.Window is one per process (from settle_minutes), so these run on their own.</summary>
[CollectionDefinition("Settling", DisableParallelization = true)]
public sealed class SettlingCollection;

/// <summary>A run just after a wake or logon (background-tools-lib's Settle): a network or sign-in failure is tried
/// again quietly within settle_minutes, and counted only once they've passed.</summary>
[Collection("Settling")]
public sealed class SettleTests : IDisposable
{
    /// <summary>For tests that aren't about settling: never a window, whatever the machine did a moment ago.</summary>
    internal static readonly SettleOptions Off = new() { Window = TimeSpan.Zero };

    private World w = new();
    private DateTime utc = new(2027, 3, 1, 9, 0, 0, DateTimeKind.Utc);
    private readonly List<TimeSpan> waits = [];

    public void Dispose() => w.Dispose();

    private string Log => File.Exists(Path.Combine(w.Dir, "ooo.log")) ? File.ReadAllText(Path.Combine(w.Dir, "ooo.log")) : "";

    /// <param name="sleep">Asleep this long in the first wait (the machine's clock runs on, its time awake doesn't, and
    /// the System log has the wake at its end); the run's time is then an AwakeClock's, as a scheduled run's is.</param>
    private int Run(DateTime? wokeUtc = null, int clearAfter = int.MaxValue, bool taskLimit = false, TimeSpan? sleep = null)
    {
        var woke = wokeUtc ?? utc.AddMinutes(-1);
        var elapsed = TimeSpan.Zero;
        var monotonic = TimeSpan.Zero;
        using var clock = new AwakeClock(() => monotonic, tick: TimeSpan.Zero);
        var settling = new Settling(new FakeWakes(() => woke), () => utc, TimeSpan.Zero);
        Task Delay(TimeSpan wait, CancellationToken cancel)
        {
            waits.Add(wait);
            if (sleep is { } asleep && waits.Count == 1)
            {
                utc += asleep;
                monotonic += asleep;
                woke = utc;
            }
            for (var second = TimeSpan.Zero; second < wait; second += TimeSpan.FromSeconds(1))
            {
                monotonic += TimeSpan.FromSeconds(1);
                _ = clock.Elapsed;   // the clock's own tick
            }
            utc += wait;
            elapsed += wait;
            if (waits.Count >= clearAfter)
                w.Office.EventsFail = null;
            return Task.CompletedTask;
        }
        w.Settle = taskLimit
            ? OutOfOffice.Cli.RunSettle(OutOfOffice.Cli.TaskTimeLimit, sleep is null ? () => elapsed : () => clock.Elapsed, settling, Delay)
            : new SettleOptions { What = "run", Settling = settling, Delay = Delay };
        return w.Cli("run");
    }

    [Fact]
    public void A_run_that_slept_85_minutes_mid_retry_is_settled_from_the_new_wake_not_failed()
    {
        // 3 Dec 2026, 18:05: a run started in a battery-budget blip, failed, slept 85 minutes in its 15-second wait,
        // and on waking got "no such host": logged "run failed" and counted, because the guard's Stopwatch counted the
        // sleep. 0.9.1: the guard counts time awake (as Task Scheduler's limit does) and Settle settles again from the
        // new wake.
        w.Office.Leave("2027-03-10", "2027-03-12");
        w.Office.EventsFail = new HttpRequestException(HttpRequestError.NameResolutionError, "No such host is known. (graph.microsoft.com:443)");
        Assert.Equal(0, Run(wokeUtc: utc.AddSeconds(-4), clearAfter: 2, taskLimit: true, sleep: TimeSpan.FromMinutes(85)));
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Contains("settle: the machine slept during the retries and woke at", Log);
        Assert.Contains("settle: run worked on try 3", Log);
        Assert.DoesNotContain("run failed:", Log);
        Assert.Empty(w.Notified);
        Assert.Contains(w.Items, i => i["type"]?.ToString() == "proposed");
    }

    [Fact]
    public void Retries_stop_in_time_for_the_last_try_to_finish_inside_the_tasks_time_limit()
    {
        // The task stops a run after 5 minutes: nothing is held once 3 minutes (less the next wait) have gone.
        w.Dispose();
        w = new World(settings: "settle_minutes = 10\n" + World.Base);
        w.Office.EventsFail = new SignInNeededException("No cached sign-in.");
        Assert.Equal(2, Run(taskLimit: true));
        Assert.Equal([15, 30, 30, 30, 30, 30], waits.Select(x => (int)x.TotalSeconds));
        Assert.Contains("run failed: SignInNeededException: No cached sign-in. (also failing since", Log);
        Assert.Single(w.Notified);
    }

    [Fact]
    public void A_network_failure_just_after_waking_is_retried_quietly_and_the_run_goes_through()
    {
        w.Office.Leave("2027-03-10", "2027-03-12");
        w.Office.EventsFail = new HttpRequestException(HttpRequestError.NameResolutionError, "No such host is known. (graph.microsoft.com:443)");
        Assert.Equal(0, Run(clearAfter: 2));
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Contains("settle: held, not notified: run failed", Log);
        Assert.Contains("settle: run worked on try 3", Log);
        Assert.DoesNotContain("run failed:", Log);
        Assert.Empty(w.Notified);
        Assert.Contains(w.Items, i => i["type"]?.ToString() == "proposed");
        // One done line for the run, its requests added up over the tries: two failed calendar reads, then the
        // calendar and the setting (0.9.0).
        Assert.Matches(@"done: 1 event read; took \d+\.\ds, 4 Graph requests", Log);
        Assert.Single(Log.Split('\n'), l => l.Contains("done:", StringComparison.Ordinal));
    }

    [Fact]
    public void Graph_throttling_just_after_waking_is_held_and_the_run_goes_through()
    {
        // 0.8.3 (background-tools-lib e359e59): a 429 on the calendar read, as on a wake when every tool runs at once,
        // is held like the network; through the task limit's Settle options, as a scheduled run has them.
        w.Office.Leave("2027-03-10", "2027-03-12");
        w.Office.EventsFail = new GraphRequestException(System.Net.HttpStatusCode.TooManyRequests, "GET", "/me/calendarView",
            """{"error":{"code":"TooManyRequests","message":"ApplicationThrottled"}}""", TimeSpan.FromSeconds(10));
        Assert.Equal(0, Run(clearAfter: 2, taskLimit: true));
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Contains("settle: held, not notified: run failed", Log);
        Assert.Contains("(throttled: ", Log);
        Assert.Contains("settle: run worked on try 3", Log);
        Assert.DoesNotContain("run failed:", Log);
        Assert.Empty(w.Notified);
        Assert.Contains(w.Items, i => i["type"]?.ToString() == "proposed");
    }

    [Fact]
    public void A_sign_in_still_failing_after_the_window_is_notified_once_with_when_it_started()
    {
        w.Office.EventsFail = new SignInNeededException("No cached sign-in.");
        Assert.Equal(2, Run());
        Assert.True(utc >= new DateTime(2027, 3, 1, 9, 4, 0, DateTimeKind.Utc), "kept trying until the window had passed");
        Assert.Contains("run failed: SignInNeededException: No cached sign-in. (also failing since", Log);
        Assert.Contains("No cached sign-in. (also failing since", Assert.Single(w.Notified));
    }

    [Fact]
    public void Outside_the_window_a_failure_is_counted_at_once_and_settle_minutes_0_turns_it_off()
    {
        w.Office.EventsFail = new HttpRequestException(HttpRequestError.NameResolutionError, "no network");
        Assert.Equal(1, Run(wokeUtc: utc.AddMinutes(-20)));
        Assert.Empty(waits);
        Assert.Contains("run failed: HttpRequestException: no network", Log);

        w.Dispose();
        w = new World(settings: "settle_minutes = 0\n" + World.Base);
        w.Office.EventsFail = new HttpRequestException(HttpRequestError.NameResolutionError, "no network");
        Assert.Equal(1, Run());
        Assert.Empty(waits);
    }

    [Fact]
    public void Settle_minutes_out_of_range_is_a_settings_error()
    {
        w.Dispose();
        w = new World(settings: "settle_minutes = 61\n" + World.Base);
        Assert.Equal(2, Run());
        Assert.Contains("settle_minutes should be a whole number of minutes from 0 to 60", w.Err.ToString());
    }
}
