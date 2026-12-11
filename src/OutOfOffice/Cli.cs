using System.Globalization;
using System.Reflection;
using System.Text.Json.Nodes;
using M365Graph;
using WinBackground;

namespace OutOfOffice;

/// <summary>Everything the command line touches outside itself, so tests can give it fakes.</summary>
public sealed class CliHost
{
    public TextWriter Out { get; init; } = Console.Out;
    public TextWriter Err { get; init; } = Console.Error;
    public Func<string, string?> Env { get; init; } = Config.Environment;
    public Func<DateTime> Now { get; init; } = () => DateTime.Now;
    public Func<Config, IOffice> Office { get; init; } = config => new GraphOffice(GraphOffice.Client(config), config.TimeZone);
    public Action<Config> SignIn { get; init; } = config =>
    {
        var graph = GraphOffice.Client(config);
        graph.TokenAsync(GraphOffice.CalendarScopes, true).GetAwaiter().GetResult();
        // The optional ones are each asked for, and a refusal ("Approval required") doesn't fail the sign-in: the
        // summary after it says which kind of problem it is and the fix (0.7.1).
        string[][] optional = config.TeamsStatusMessage ? [GraphOffice.WriteScopes, GraphOffice.PresenceScopes] : [GraphOffice.WriteScopes];
        foreach (var scopes in optional)
        {
            try
            {
                graph.TokenAsync(scopes, true).GetAwaiter().GetResult();
            }
            catch (SignInNeededException)
            {
            }
        }
    };

    /// <summary>After a sign-in, a line for each optional permission: granted, or what's missing and the fix (0.7.1).</summary>
    public Func<Config, IReadOnlyList<string>> Permissions { get; init; } = config => GraphOffice.Permissions(GraphOffice.Client(config), config);
    public Action<string, IEnumerable<string>> Notify { get; init; } = Toast.Notify;
    public Func<ITask> Task { get; init; } = () => new ScheduledTask(Cli.TaskName,
        "Schedules your Outlook automatic replies from your calendar's leave and conferences (calendar-out-of-office run).");
    public string ProgramDir { get; init; } = AppContext.BaseDirectory;
    public bool Lock { get; init; } = true;
    /// <summary>How a run retries just after a wake or logon (background-tools-lib's Settle): the machine's own wakes,
    /// within the task's time limit.</summary>
    public SettleOptions Settle { get; init; } = Cli.RunSettle(Cli.TaskTimeLimit);
    /// <summary>The run's time awake and asleep so far, for its done line (0.9.2); null: background-tools-lib's AwakeClock,
    /// started when the run starts. Tests give fixed times.</summary>
    public Func<(TimeSpan Awake, TimeSpan Asleep)>? RunTime { get; init; }
}

/// <summary>calendar-out-of-office: your Outlook automatic replies scheduled from your calendar. Exit codes: 0 done; 1 failed;
/// 2 settings, arguments or sign-in.</summary>
public static class Cli
{
    public const string Prog = "calendar-out-of-office";
    public const string TaskName = "calendar-out-of-office run";
    public const string BackgroundExe = "calendar-out-of-office-background.exe";

    private const string Usage = "usage: calendar-out-of-office [-h] [--version] [--config CONFIG] {plan,show,apply,audience,clear,run,autostart,sign-in,config,capabilities} ...";

    // Explicit "\n" throughout (a raw literal would take the .cs file's line endings).
    public const string Help =
        Usage + "\n\n" +
        "calendar-out-of-office: your Outlook automatic replies, scheduled from your calendar: leave of a few days or more, and\n" +
        "conferences, on the evening before and off the morning you're back. Teams shows them too. It never touches a\n" +
        "reply you set yourself, and in ask mode (the default) writes nothing without `apply ... --yes`.\n\n" +
        "    calendar-out-of-office plan                 each period away, its window and messages, and what a run would do\n" +
        "    calendar-out-of-office show                 your automatic replies now, and what calendar-out-of-office last wrote\n" +
        "    calendar-out-of-office apply ID [--yes]     schedule one period's reply (without --yes: show it, change nothing);\n" +
        "                                                --external-audience none|contactsOnly|all: who outside gets one, for this period;\n" +
        "                                                --allow-term ALIAS, --allow ID: send past one outbound guard finding (with --yes)\n" +
        "    calendar-out-of-office audience ID VALUE    choose who outside gets a period's reply ahead (none, contactsOnly, all;\n" +
        "                                                default: back to the settings); local only, a written reply changes only by apply\n" +
        "    calendar-out-of-office clear [--yes]        turn off the reply it wrote (--force: whoever wrote it)\n" +
        "    calendar-out-of-office run [--dry-run]      what the scheduled task does: propose, adjust, or (act mode) write\n" +
        "    calendar-out-of-office autostart on         run every few minutes, at logon and after unlocking (off, restart, status)\n" +
        "    calendar-out-of-office sign-in              sign in to Microsoft, asking for the permissions it needs\n" +
        "    calendar-out-of-office config               create the settings file (if missing) and say where it is\n" +
        "    calendar-out-of-office capabilities         what this version honours: pause, outbound-guard\n\n" +
        "options:\n" +
        "  -h, --help       show this help message and exit\n" +
        "  --version        show program's version number and exit\n" +
        "  --config CONFIG  settings file (default %APPDATA%\\calendar-out-of-office\\config.toml)\n";

    private static readonly string[] Commands = ["plan", "show", "apply", "audience", "clear", "run", "autostart", "sign-in", "config", "capabilities"];

    public static string Version =>
        typeof(Cli).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";

    internal sealed class Options
    {
        public string? Config;
        public string Command = "";
        public List<string> Args = [];
        public bool DryRun;
        public bool Yes;
        public bool Force;
        public string? Audience;
        public List<string> AllowTerms = [];
        public List<string> Allow = [];
    }

    private sealed class ArgumentsException(string message) : Exception(message);

    /// <summary>How long the scheduled task lets a run take before Task Scheduler stops it.</summary>
    public static readonly TimeSpan TaskTimeLimit = TimeSpan.FromMinutes(5);

    /// <summary>Settle's options for a run: no try is held once the run has gone on for two minutes less than the task's
    /// time limit (less the next wait), so the last try, and its notification, finish before Task Scheduler stops the run.
    /// Without it a failure that lasts the whole settling window (an expired sign-in at logon) could be stopped
    /// mid-run and never notified. The run's time is its time awake, as Task Scheduler's limit is (0.9.1,
    /// background-tools-lib's SettleOptions.ForRun and AwakeClock): on 3 Dec 2026 a run slept 85 minutes in the
    /// middle of its retries, a Stopwatch counted them, and a passing "no such host" on waking was notified.</summary>
    /// <param name="elapsed">The run's time awake so far; an AwakeClock started now when null (tests give their own).</param>
    public static SettleOptions RunSettle(TimeSpan taskLimit, Func<TimeSpan>? elapsed = null, Settling? settling = null,
        Func<TimeSpan, CancellationToken, Task>? delay = null) =>
        SettleOptions.ForRun(taskLimit, "run", elapsed, settling, delay);

    public static int Run(IReadOnlyList<string> argv, CliHost? host = null)
    {
        host ??= new CliHost();
        Options options;
        try
        {
            var parsed = Parse(argv, host);
            if (parsed is null)
                return 0;
            options = parsed;
        }
        catch (ArgumentsException error)
        {
            host.Err.WriteLine(Usage);
            host.Err.WriteLine($"{Prog}: error: {error.Message}");
            return 2;
        }

        Config? config = null;
        try
        {
            if (options.Command == "config")
            {
                var created = OutOfOffice.Config.CreateDefault(options.Config ?? host.Env(OutOfOffice.Config.EnvConfig), host.Env);
                host.Out.WriteLine(created);
                if (OutOfOffice.Config.EnsureGuardKitTier(created) is { } kit)
                    host.Out.WriteLine($"Wrote the outbound guard's kit tier beside it: {kit}");
                return 0;
            }
            if (options.Command == "capabilities")
            {
                // For right-hand's pause status: the tools that honour the pause, and those whose sends run the guard.
                foreach (var capability in BackgroundTools.WriteDoor.WriteDoor.Capabilities)
                    host.Out.WriteLine(capability);
                return 0;
            }
            config = OutOfOffice.Config.Load(options.Config, host.Env, DateOnly.FromDateTime(host.Now()));
            switch (options.Command)
            {
                case "sign-in":
                    host.SignIn(config);
                    host.Out.WriteLine("Signed in. The optional permissions:");
                    foreach (var line in host.Permissions(config))
                        host.Out.WriteLine(line);
                    return 0;
                case "autostart":
                    return Autostart(config, options.Args[0], host);
            }
            var loaded = config;
            // Time awake, not a Stopwatch (0.9.2): on 6 Dec 2026 a run frozen by a weekend's sleep logged "took 131746.5s".
            using var awake = AwakeClock.StartNew();
            var runTime = host.RunTime ?? (() => (awake.Elapsed, awake.Asleep));
            var tally = new Tally();
            int Work()
            {
                // The lock is taken, and the state read, inside: the lock is free while Settle waits between tries,
                // and each try starts from what the last one saved.
                using var held = host.Lock ? Locks.Exclusive("calendar-out-of-office-" + Locks.Key(loaded.Path), 300) : null;
                var office = host.Office(loaded);
                var runner = new Runner(loaded, office, host);
                var before = office.Requests;
                try
                {
                    var state = State.Load(loaded.StateFile);
                    return options.Command switch
                    {
                        "plan" => Plan(loaded, runner, office, state, host),
                        "show" => Show(loaded, runner, office, state, host),
                        "apply" => runner.Apply(state, options.Args[0], options.Yes, options.Audience,
                            BackgroundTools.Outbound.Allowances.From(options.AllowTerms, options.Allow)),
                        "audience" => runner.SetAudience(state, options.Args[0], options.Args[1]),
                        "clear" => runner.Clear(state, options.Yes, options.Force),
                        _ => RunOnce(loaded, runner, state, host, options.DryRun),
                    };
                }
                finally
                {
                    tally.Add(runner, office.Requests - before);
                }
            }
            // A run just after a wake or logon that fails on the network or the sign-in is tried again quietly (after
            // 15 s, then every 30 s) until settle_minutes have passed, and only then counted as a failure. A write whose
            // answer was lost is never transient, so it is never resent.
            var code = options.Command == "run" && !options.DryRun
                ? Settle.Run(Work, Logger.Create(config.LogFile, null, clock: host.Now), host.Settle)
                : Work();
            if (options.Command == "run" && !options.DryRun)
            {
                // A done line for each scheduled run that read the mailbox (0.9.0), so a quiet run's time and load are
                // in the log, not only in Task Scheduler's history.
                if (tally.CalendarReads > 0)
                    Logger.Create(config.LogFile, null, clock: host.Now)(DoneLine(tally, runTime()));
                ForgetFailure(config);
            }
            return code;
        }
        catch (Exception error) when (error is UsageException or SignInNeededException)
        {
            host.Err.WriteLine(error.Message);
            if (options.Command == "run" && config is not null && !options.DryRun)
                Failed(config, host, error);
            return 2;
        }
        catch (Exception error)
        {
            host.Err.WriteLine($"{error.GetType().Name}: {error.Message}");
            if (options.Command == "run" && config is not null && !options.DryRun)
                Failed(config, host, error);
            return 1;
        }
    }

    /// <summary>What a run's tries read, added up across Settle's tries (each has its own office and runner).</summary>
    internal sealed class Tally
    {
        public int CalendarReads;
        public int Events;
        public int Requests;

        public void Add(Runner runner, int requests)
        {
            CalendarReads += runner.CalendarReads;
            Events += runner.EventsRead;
            Requests += requests;
        }
    }

    /// <summary>"done: 686 events read; took 8.1s, 4 Graph requests" (0.9.0). Counts only: no subject or message. The time
    /// is the run's time awake, with ", plus 35 h 31 min asleep" on the end when the machine slept during it (0.9.2).</summary>
    internal static string DoneLine(Tally tally, (TimeSpan Awake, TimeSpan Asleep) time) =>
        $"done: {tally.Events} event{(tally.Events == 1 ? "" : "s")} read; "
        + $"took {time.Awake.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture)}s, {tally.Requests} Graph request{(tally.Requests == 1 ? "" : "s")}"
        + AwakeClock.AsleepNote(time.Asleep);

    private static int RunOnce(Config config, Runner runner, JsonObject state, CliHost host, bool dryRun)
    {
        var said = runner.Run(state, dryRun);
        if (dryRun)
        {
            foreach (var line in said)
                host.Out.WriteLine(runner.Safe(line));
            host.Out.WriteLine("(nothing changed)");
        }
        return 0;
    }

    private static int Plan(Config config, Runner runner, IOffice office, JsonObject state, CliHost host)
    {
        var pic = runner.Look(state);
        host.Out.WriteLine($"Mode: {config.Mode.ToString().ToLowerInvariant()}. Automatic replies now: {pic.Setting.Status} ({runner.SettingWindow(pic.Setting)})"
                           + pic.Owner switch { Owner.Ours => ", written by calendar-out-of-office.", Owner.Theirs => ", set outside calendar-out-of-office (left alone).", _ => "." });
        // A pause holds a run's writes (a command run by hand goes through a soft one): said first.
        if (runner.PauseNow().Note(Actor.Auto, Gates.Offset(config, host.Now()), config.TimeZone) is { } paused)
            host.Out.WriteLine(paused + " A run writes nothing while it lasts.");
        if (pic.Periods.Count == 0)
            host.Out.WriteLine($"No leave or conference in the next {config.DaysAhead} days that needs a reply.");
        foreach (var p in pic.Periods)
        {
            host.Out.WriteLine("");
            host.Out.WriteLine(runner.Preview(p, runner.Want(p, pic), runner.AudienceOf(p, pic)));
            host.Out.WriteLine(runner.Safe($"  days      {string.Join(", ", p.Days.Select(d => $"{d.Date:ddd d}: {Short(d.Kind)}" + (d.Kind == Kind.Conference ? $" ({d.Why})" : "")))}"));
            if (runner.Refused(p, state) is { } why)
                host.Out.WriteLine($"  not written: {why}");
        }
        host.Out.WriteLine("");
        // What a run would do, from the same picture: the calendar is read once (0.9.0; it was read twice).
        foreach (var line in runner.Run(state, dryRun: true, seen: pic))
            host.Out.WriteLine(runner.Safe(line));
        host.Out.WriteLine(office.WriteProblem() is { } cant
            ? $"A write would need MailboxSettings.ReadWrite: {cant.Message}."
            : "Writing is possible (MailboxSettings.ReadWrite is in the sign-in).");
        return 0;
    }

    private static string Short(Kind kind) => kind switch
    {
        Kind.Weekend => "weekend",
        Kind.BankHoliday => "bank holiday",
        Kind.HalfDay => "half day",
        Kind.Leave => "leave",
        Kind.Conference => "conference",
        _ => "working",
    };

    private static int Show(Config config, Runner runner, IOffice office, JsonObject state, CliHost host)
    {
        // The setting and the state are all show prints, so the calendar isn't read (0.9.0).
        var pic = runner.Look(state, calendar: false);
        var s = pic.Setting;
        host.Out.WriteLine($"Automatic replies: {s.Status} ({runner.SettingWindow(s)})"
                           + pic.Owner switch { Owner.Ours => ", written by calendar-out-of-office", Owner.Theirs => ", set outside calendar-out-of-office", _ => "" });
        if (s.Status != "disabled" || s.Internal.Length > 0)
        {
            host.Out.WriteLine($"  external to   {s.Audience} ({Audience.Words(s.Audience)})");
            host.Out.WriteLine($"  internal      {runner.Safe(Planner.Plain(s.Internal))}");
            host.Out.WriteLine($"  external      {runner.Safe(Planner.Plain(s.External))}");
        }
        if (state["written"] is JsonObject w)
            host.Out.WriteLine($"Last written by calendar-out-of-office: {w["period"]} at {w["at"]} (UTC)"
                               + (w["audience"]?.ToString() is { } chosen ? $", to {Audience.Words(chosen)} outside (chosen for that period)." : "."));
        if (state["audience"] is JsonObject chosenAhead)
            foreach (var (id, node) in chosenAhead.Where(kv => kv.Key != (state["written"]?["period"]?.ToString() ?? "")))
                if (State.ChoiceValue(node) is { } value)
                    host.Out.WriteLine($"Chosen for {id}: {Audience.Words(value)} outside ({value}).");
        if (state["writing"] is JsonObject wr)
            host.Out.WriteLine($"A write for {wr["period"]} hasn't been confirmed yet; the next run reads it back.");
        return 0;
    }

    /// <summary>A run that failed: logged, and notified on the third in a row (at once for a sign-in), once until a run
    /// succeeds again.</summary>
    private static void Failed(Config config, CliHost host, Exception error)
    {
        try
        {
            Logger.Create(config.LogFile, null, clock: host.Now)($"run failed: {FailureText.Line(error)}{Settle.Note(error)}");
            var state = State.Load(config.StateFile);
            var failures = (state["failures"]?.GetValue<int>() ?? 0) + 1;
            state["failures"] = failures;
            if (state["failure_notified"] is null && (failures >= 3 || error is SignInNeededException))
            {
                if (config.Notify)
                    host.Notify("calendar-out-of-office couldn't run", [error.Message + Settle.Note(error), $"Log: {config.LogFile}"]);
                state["failure_notified"] = State.Stamp(host.Now());
            }
            State.Save(config.StateFile, state);
        }
        catch (Exception)
        {
            // nothing more can be done: the exit code says it failed
        }
    }

    private static void ForgetFailure(Config config)
    {
        var state = State.Load(config.StateFile);
        if (state.Remove("failures") | state.Remove("failure_notified"))
            State.Save(config.StateFile, state);
    }

    private static int Autostart(Config config, string action, CliHost host)
    {
        // A change Task Scheduler refused (or another copy's task) is one line, with "run it again in a minute" where
        // that may help, never a stack trace.
        try
        {
            return AutostartAction(config, action, host);
        }
        catch (TaskChangeException error)
        {
            return TaskChangeException.Report(error, host.Err, $"autostart {action}");
        }
    }

    private static int AutostartAction(Config config, string action, CliHost host)
    {
        var task = host.Task();
        switch (action)
        {
            case "on":
                var background = Path.Combine(host.ProgramDir, BackgroundExe);
                var exe = File.Exists(background) ? background : Path.Combine(host.ProgramDir, "calendar-out-of-office.exe");
                var schedule = config.Schedule.ToTaskSchedule(TaskKind.Job, TaskTimeLimit);
                var line = task.Enable(exe, ["--config", config.Path, "run"], Path.GetDirectoryName(config.Path), schedule);
                host.Out.WriteLine($"Autostart is on: '{TaskName}' runs {Describe(config.Schedule)}, and has run now.\n  {line}");
                return 0;
            case "off":
                host.Out.WriteLine(task.Disable() ? "Autostart is off." : "Autostart was already off.");
                return 0;
            case "restart":
                try
                {
                    host.Out.WriteLine(task.Restart() ? $"Started '{TaskName}' now." : "Autostart is off, so there's nothing to restart.");
                }
                catch (InvalidOperationException error) when (error is not TaskChangeException)
                {
                    host.Err.WriteLine(error.Message);
                    return 1;
                }
                return 0;
            default:
                var info = task.Status();
                if (info is null)
                    host.Out.WriteLine("Autostart is off. `calendar-out-of-office autostart on` turns it on.");
                else
                {
                    host.Out.WriteLine($"Autostart is on ('{TaskName}').");
                    foreach (var name in new[] { "state", "last_run", "last_result", "next_run", "command" })
                        host.Out.WriteLine($"  {name.Replace('_', ' '),-12} {info.GetValueOrDefault(name, "")}");
                    if (ScheduleDrift.Advice(ScheduleDrift.Check(info, config.Schedule.Fingerprint(TaskKind.Job)), "calendar-out-of-office") is { } advice)
                        host.Out.WriteLine($"  {advice}");
                }
                return 0;
        }
    }

    /// <summary>The task's triggers in words: "every 15 minutes, at logon, 1 minute(s) after each unlock".</summary>
    internal static string Describe(ScheduleSettings s)
    {
        var parts = new List<string>();
        if (s.EveryMinutes is > 0 and var m)
            parts.Add($"every {m} minutes");
        else if (s.DailyAt is { } at)
            parts.Add($"daily at {at}");
        if (s.AtLogon)
            parts.Add("at logon");
        if (s.AfterUnlockMinutes > 0)
            parts.Add($"{s.AfterUnlockMinutes} minute(s) after each unlock");
        return string.Join(", ", parts);
    }

    /// <summary>none, contactsOnly or all (any case, as Graph spells them), or default where allowed.</summary>
    private static string AudienceArgument(string text, string what, bool withDefault)
    {
        if (withDefault && text.Equals("default", StringComparison.OrdinalIgnoreCase))
            return "default";
        return Audience.Parse(text)
               ?? throw new ArgumentsException($"{what}: invalid choice: '{text}' (choose from 'none', 'contactsOnly', 'all'{(withDefault ? ", 'default'" : "")})");
    }

    private static Options? Parse(IReadOnlyList<string> argv, CliHost host)
    {
        var options = new Options();
        var i = 0;
        for (; i < argv.Count && argv[i].StartsWith('-'); i++)
        {
            var arg = argv[i];
            if (arg is "-h" or "--help")
            {
                host.Out.Write(Help);
                return null;
            }
            if (arg == "--version")
            {
                host.Out.WriteLine(Version);
                return null;
            }
            if (arg == "--config")
            {
                if (++i >= argv.Count)
                    throw new ArgumentsException("argument --config: expected one argument");
                options.Config = argv[i];
            }
            else if (arg.StartsWith("--config=", StringComparison.Ordinal))
                options.Config = arg["--config=".Length..];
            else
                throw new ArgumentsException($"unrecognized arguments: {arg}");
        }
        if (i >= argv.Count)
            throw new ArgumentsException("the following arguments are required: command");
        options.Command = argv[i++];
        if (!Commands.Contains(options.Command))
            throw new ArgumentsException($"argument command: invalid choice: '{options.Command}' (choose from {string.Join(", ", Commands.Select(c => $"'{c}'"))})");
        for (; i < argv.Count; i++)
        {
            var arg = argv[i];
            switch (options.Command, arg)
            {
                case (_, "-h" or "--help"):
                    host.Out.Write(Help);
                    return null;
                case ("run", "--dry-run"):
                    options.DryRun = true;
                    break;
                case ("apply" or "clear", "--yes"):
                    options.Yes = true;
                    break;
                case ("clear", "--force"):
                    options.Force = true;
                    break;
                case ("apply", "--external-audience"):
                    if (++i >= argv.Count)
                        throw new ArgumentsException("argument --external-audience: expected one argument (none, contactsOnly or all)");
                    options.Audience = AudienceArgument(argv[i], "argument --external-audience", withDefault: false);
                    break;
                case ("apply", _) when arg.StartsWith("--external-audience=", StringComparison.Ordinal):
                    options.Audience = AudienceArgument(arg["--external-audience=".Length..], "argument --external-audience", withDefault: false);
                    break;
                // An override of one outbound guard finding, for this send only, by hand: the alias a need-to-know term
                // is shown by, or a finding's id (secret-1, personal-data-2, draft). Never from the settings.
                case ("apply", "--allow-term" or "--allow"):
                    if (++i >= argv.Count)
                        throw new ArgumentsException($"argument {arg}: expected one argument ({(arg == "--allow" ? "a finding's id, such as personal-data-1" : "a need-to-know term's alias")})");
                    (arg == "--allow" ? options.Allow : options.AllowTerms).Add(argv[i]);
                    break;
                case ("apply", _) when arg.StartsWith("--allow-term=", StringComparison.Ordinal):
                    options.AllowTerms.Add(arg["--allow-term=".Length..]);
                    break;
                case ("apply", _) when arg.StartsWith("--allow=", StringComparison.Ordinal):
                    options.Allow.Add(arg["--allow=".Length..]);
                    break;
                default:
                    if (arg.StartsWith('-') && arg != "-")
                        throw new ArgumentsException($"unrecognized arguments: {arg}");
                    options.Args.Add(arg);
                    break;
            }
        }
        var max = options.Command is "autostart" or "apply" ? 1 : options.Command == "audience" ? 2 : 0;
        if (options.Command == "autostart" && options.Args.Count == 0)
            throw new ArgumentsException("the following arguments are required: action");
        if (options.Command == "apply" && options.Args.Count == 0)
            throw new ArgumentsException("the following arguments are required: id (from `calendar-out-of-office plan`)");
        if (options.Command == "audience" && options.Args.Count < 2)
            throw new ArgumentsException("the following arguments are required: " + (options.Args.Count == 0 ? "id, " : "")
                                         + "audience (none, contactsOnly, all or default)");
        if (options.Args.Count > max)
            throw new ArgumentsException($"unrecognized arguments: {string.Join(" ", options.Args.Skip(max))}");
        if (options.Command == "audience")
            options.Args[1] = AudienceArgument(options.Args[1], "argument audience", withDefault: true);
        if (options.Command == "autostart" && options.Args[0] is not ("on" or "off" or "restart" or "status"))
            throw new ArgumentsException($"argument action: invalid choice: '{options.Args[0]}' (choose from 'on', 'off', 'restart', 'status')");
        return options;
    }
}
