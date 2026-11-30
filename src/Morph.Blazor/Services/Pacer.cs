/// <summary>
/// Has long work take turns with whatever else wants its thread. The browser's runtime has one, and
/// nothing is drawn, scrolled or typed while work holds it: <c>Task.Run</c> only queues the work on that
/// same thread. So work that can be left part way says so (<see cref="StepAsync"/>) as often as it likes,
/// and once it has had its turn it waits there on a pause that lets the browser in.
///
/// Where there are other threads the work is on one of them and holds nobody up (<see cref="None"/>).
/// It then runs to its end without once waiting, so a caller that cannot wait can have the result too.
/// </summary>
sealed class Pacer(TimeSpan turn, Func<Task> pause)
{
    long started = Stopwatch.GetTimestamp();

    /// <summary>
    /// How long a turn is in the browser: half of what a browser counts a long task (50ms), so that
    /// typing and scrolling are not felt to wait and a step that runs over the turn still ends short of
    /// one. The pause is a message and not a timer (<c>ViewerHandle.PauseAsync</c>), and costs too little
    /// for a longer turn to be worth having: 750 pages of text opened in the same 12.2s with a turn of
    /// 16, 25 and 50ms, of which 1.9s was in long tasks at 16 and at 25ms, and 11.5s at 50ms.
    /// </summary>
    public static TimeSpan BrowserTurn { get; } = TimeSpan.FromMilliseconds(25);

    /// <summary>The pacer of work that is never left part way.</summary>
    public static Pacer None { get; } = new(Timeout.InfiniteTimeSpan, () => Task.CompletedTask);

    /// <summary>A place the work can be left, which it is when its turn is over. What the pause throws ends it.</summary>
    public ValueTask StepAsync()
    {
        if (turn < TimeSpan.Zero ||
            Stopwatch.GetElapsedTime(started) < turn)
        {
            return default;
        }

        return PauseAsync();
    }

    async ValueTask PauseAsync()
    {
        await pause();
        started = Stopwatch.GetTimestamp();
    }
}
