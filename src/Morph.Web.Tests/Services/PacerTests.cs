// Long work leaves its thread to the browser between its turns, and only then.

public class PacerTests
{
    [Test]
    public async Task ATurnThatIsOver_Pauses()
    {
        var pauses = 0;
        var pacer = new Pacer(
            TimeSpan.Zero,
            () =>
            {
                pauses++;
                return Task.CompletedTask;
            });

        await pacer.StepAsync();
        await pacer.StepAsync();

        await Assert.That(pauses).IsEqualTo(2);
    }

    [Test]
    public async Task WithinItsTurn_TheWorkGoesOn()
    {
        var pacer = new Pacer(TimeSpan.FromHours(1), () => throw new("Paused."));

        await Assert.That(pacer.StepAsync().IsCompletedSuccessfully).IsTrue();
    }

    // A pause can be long, and the work has the whole of its next turn after it.
    [Test]
    public async Task ATurn_BeginsWhenThePauseEnds()
    {
        var pauses = 0;
        var pacer = new Pacer(
            TimeSpan.FromMilliseconds(400),
            () =>
            {
                pauses++;
                return Task.Delay(600);
            });

        await Task.Delay(500);
        await pacer.StepAsync();
        await pacer.StepAsync();

        await Assert.That(pauses).IsEqualTo(1);
    }

    // The turn of work that has a thread of its own: however long it goes on, its pause is not asked for.
    [Test]
    public async Task AnEndlessTurn_NeverPauses()
    {
        var pacer = new Pacer(Timeout.InfiniteTimeSpan, () => throw new("Paused."));
        await Task.Delay(50);

        await Assert.That(pacer.StepAsync().IsCompletedSuccessfully).IsTrue();
    }

    // What lets a caller that cannot wait take the result at once.
    [Test]
    public async Task None_NeverWaits()
    {
        await Task.Delay(50);

        await Assert.That(Pacer.None.StepAsync().IsCompletedSuccessfully).IsTrue();
    }

    [Test]
    public async Task WhatThePauseThrows_EndsTheWork()
    {
        var pacer = new Pacer(TimeSpan.Zero, () => throw new OperationCanceledException());

        await Assert.That(async () => await pacer.StepAsync()).Throws<OperationCanceledException>();
    }
}
