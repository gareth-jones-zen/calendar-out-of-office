using WinBackground;

namespace OutOfOffice.Tests;

/// <summary>The task's schedule: [schedule] (background-tools-lib's shared keys), the old top-level keys, and drift.</summary>
public sealed class ScheduleTests
{
    private sealed class RecordingTask(string? description = null) : ITask
    {
        public TaskSchedule? Schedule { get; private set; }
        public string Name => "calendar-out-of-office run";
        public string Enable(string exe, IReadOnlyList<string> args, string? workingDir) => throw new NotSupportedException();
        public string Enable(string exe, IReadOnlyList<string> args, string? workingDir, TaskSchedule schedule)
        {
            Schedule = schedule;
            return exe;
        }
        public bool Disable() => true;
        public bool Stop() => true;
        public IReadOnlyDictionary<string, string>? Status() => description is null ? null : new Dictionary<string, string>
        {
            ["state"] = "Ready", ["command"] = "x", ["description"] = description,
        };
    }

    private static (int Code, string Out, string Err) Cmd(World w, ITask task, params string[] args)
    {
        var output = new StringWriter { NewLine = "\n" };
        var errors = new StringWriter { NewLine = "\n" };
        var code = Cli.Run(["--config", w.ConfigPath, .. args], new CliHost
        {
            Out = output, Err = errors, Now = () => w.Now, Office = _ => w.Office, Notify = (_, _) => { }, Lock = false, Settle = SettleTests.Off,
            Env = name => name == "LOCALAPPDATA" ? w.Dir : null, Task = () => task, ProgramDir = w.Dir,
        });
        return (code, output.ToString(), errors.ToString());
    }

    /// <summary>A task whose every change Task Scheduler refuses.</summary>
    private sealed class RefusingTask(TaskChangeException refusal) : ITask
    {
        public string Name => "calendar-out-of-office run";
        public string Enable(string exe, IReadOnlyList<string> args, string? workingDir) => throw refusal;
        public string Enable(string exe, IReadOnlyList<string> args, string? workingDir, TaskSchedule schedule) => throw refusal;
        public bool Disable() => throw refusal;
        public bool Stop() => throw refusal;
        public bool Restart() => throw refusal;
        public IReadOnlyDictionary<string, string>? Status() => null;
    }

    [Fact]
    public void A_refused_autostart_on_is_one_line_and_exit_1()
    {
        using var w = new World();
        var (code, output, error) = Cmd(w, new RefusingTask(new TaskChangeException("Couldn't create the task: Access is denied", retry: true)), "autostart", "on");
        Assert.Equal(1, code);
        Assert.Equal("", output);
        Assert.Equal("Couldn't create the task: Access is denied. Run `autostart on` again in a minute.\n", error);
    }

    [Fact]
    public void Another_copys_task_and_a_refused_off_or_restart_are_one_line_too()
    {
        using var w = new World();
        var elsewhere = new TaskOwnedElsewhereException("calendar-out-of-office run", "\\", @"C:\other\calendar-out-of-office.exe", "It runs another copy's exe.");
        var (code, _, error) = Cmd(w, new RefusingTask(elsewhere), "autostart", "on");
        Assert.Equal((1, "It runs another copy's exe.\n"), (code, error));
        var busy = new RefusingTask(new TaskChangeException("Couldn't remove the task: busy", retry: true));
        (code, _, error) = Cmd(w, busy, "autostart", "off");
        Assert.Equal((1, "Couldn't remove the task: busy. Run `autostart off` again in a minute.\n"), (code, error));
        (code, _, error) = Cmd(w, busy, "autostart", "restart");
        Assert.Equal((1, "Couldn't remove the task: busy. Run `autostart restart` again in a minute.\n"), (code, error));
    }

    [Fact]
    public void Without_a_schedule_section_the_task_is_as_before_and_its_fingerprint_recorded()
    {
        using var w = new World();
        var task = new RecordingTask();
        var (code, output, error) = Cmd(w, task, "autostart", "on");
        Assert.True(code == 0, error);
        Assert.True(task.Schedule!.AtLogon);
        Assert.Equal(TimeSpan.FromMinutes(15), task.Schedule.Every);
        Assert.Equal(TimeSpan.FromMinutes(1), task.Schedule.AfterUnlock);
        Assert.Equal("v1 job every=15 daily=- logon=yes unlock=1", task.Schedule.Fingerprint);
        Assert.Contains("runs every 15 minutes, at logon, 1 minute(s) after each unlock, and has run now", output);
    }

    [Fact]
    public void The_schedule_section_sets_the_task()
    {
        using var w = new World("[schedule]\nevery_minutes = 30\nafter_unlock_minutes = 0\n");
        var task = new RecordingTask();
        var (code, output, error) = Cmd(w, task, "autostart", "on");
        Assert.True(code == 0, error);
        Assert.Equal(TimeSpan.FromMinutes(30), task.Schedule!.Every);
        Assert.Null(task.Schedule.AfterUnlock);
        Assert.Contains("runs every 30 minutes, at logon, and has run now", output);
    }

    [Fact]
    public void The_old_top_level_keys_still_work_and_are_logged_as_deprecated()
    {
        using var w = new World(null, "every_minutes = 20\nafter_unlock_minutes = 0\n" + World.Base);
        var task = new RecordingTask();
        var (code, _, error) = Cmd(w, task, "autostart", "on");
        Assert.True(code == 0, error);
        Assert.Equal(TimeSpan.FromMinutes(20), task.Schedule!.Every);
        Assert.Null(task.Schedule.AfterUnlock);
        Assert.Equal(["every_minutes", "after_unlock_minutes"], w.Config.DeprecatedScheduleKeys);
        Assert.Equal(0, w.Cli("run"));
        Assert.Contains("every_minutes and after_unlock_minutes at the top level are deprecated: move them to [schedule]",
            File.ReadAllText(Path.Combine(w.Dir, "ooo.log")));
    }

    [Theory]
    [InlineData("every_minutes = 20\n", "[schedule]\nevery_minutes = 15\n", "every_minutes and [schedule] are both given")]
    [InlineData("", "[schedule]\ncolour = 1\n", "unknown setting colour")]
    [InlineData("", "[schedule]\nevery_minutes = 15\ndaily_at = \"07:00\"\n", "set every_minutes or daily_at, not both")]
    public void A_bad_schedule_is_refused(string top, string extra, string message)
    {
        using var w = new World(extra, top + World.Base);
        Assert.Contains(message, Assert.Throws<UsageException>(() => w.Config).Message);
    }

    [Fact]
    public void Status_says_when_the_task_no_longer_matches_its_schedule()
    {
        using var same = new World();
        var registered = new RecordingTask("calendar-out-of-office run (schedule: v1 job every=15 daily=- logon=yes unlock=1)");
        Assert.DoesNotContain("settings changed", Cmd(same, registered, "autostart", "status").Out);
        using var changed = new World("[schedule]\nafter_unlock_minutes = 0\n");
        Assert.Contains("settings changed since this task was registered: run `calendar-out-of-office autostart on`",
            Cmd(changed, registered, "autostart", "status").Out);
        Assert.Contains("registered before its schedule was recorded",
            Cmd(same, new RecordingTask("calendar-out-of-office run"), "autostart", "status").Out);
    }

    [Fact]
    public void A_run_outside_the_schedule_does_nothing()
    {
        using var w = new World("[schedule]\nend_date = \"2027-02-01\"\n");
        Assert.Equal(0, w.Cli("run"));
        Assert.Contains("outside the [schedule] (", File.ReadAllText(Path.Combine(w.Dir, "ooo.log")));
        Assert.Empty(w.Items);
    }
}
