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

    private int Run(DateTime? wokeUtc = null, int clearAfter = int.MaxValue)
    {
        var woke = wokeUtc ?? utc.AddMinutes(-1);
        w.Settle = new SettleOptions
        {
            What = "run",
            Settling = new Settling(new FakeWakes(() => woke), () => utc, TimeSpan.Zero),
            Delay = (wait, _) =>
            {
                waits.Add(wait);
                utc += wait;
                if (waits.Count >= clearAfter)
                    w.Office.EventsFail = null;
                return Task.CompletedTask;
            },
        };
        return w.Cli("run");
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
