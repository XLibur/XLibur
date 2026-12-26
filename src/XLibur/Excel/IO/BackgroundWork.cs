using System;
using System.Runtime.ExceptionServices;
using System.Threading;

namespace XLibur.Excel.IO;

/// <summary>
/// One piece of a save's work, offered to the thread pool while the save goes on. The saving thread
/// calls <see cref="Finish"/>, which does the work itself when no pool thread has started it, so a
/// save never waits for a pool that has no thread to spare.
/// </summary>
internal sealed class BackgroundWork
{
    /// <summary>Null once started, so a finished item still queued in a busy pool keeps no workbook in memory.</summary>
    private Action? _work;
    private readonly object _gate = new();
    private int _claimed;
    private bool _done;
    private ExceptionDispatchInfo? _failure;

    private BackgroundWork(Action work) => _work = work;

    internal static BackgroundWork Start(Action work) =>
        Start(work, static w => ThreadPool.UnsafeQueueUserWorkItem(static w => w.RunOnce(), w, preferLocal: false));

    /// <summary>Starts work that <paramref name="offer"/> hands to another thread, which may never run it.</summary>
    internal static BackgroundWork Start(Action work, Action<BackgroundWork> offer)
    {
        var background = new BackgroundWork(work);
        offer(background);
        return background;
    }

    /// <summary>
    /// Runs <paramref name="work"/> on this thread beside <paramref name="background"/>, and finishes
    /// the background work whether or not <paramref name="work"/> throws: a save that fails closes its
    /// package, which gives back the memory the background work writes to.
    /// </summary>
    internal static void FinishAfter(BackgroundWork? background, Action work)
    {
        try
        {
            work();
        }
        finally
        {
            background?.Finish();
        }
    }

    /// <summary>Returns once the work is done and nothing it uses is in use, and throws what it threw.</summary>
    internal void Finish()
    {
        RunOnce();
        lock (_gate)
        {
            while (!_done)
                Monitor.Wait(_gate);
        }

        _failure?.Throw();
    }

    /// <summary>Does the work, unless a thread has already started it.</summary>
    internal void RunOnce()
    {
        if (Interlocked.Exchange(ref _claimed, 1) != 0)
            return;

        var work = _work!;
        _work = null;
        try
        {
            work();
        }
        catch (Exception failure)
        {
            _failure = ExceptionDispatchInfo.Capture(failure);
        }

        lock (_gate)
        {
            _done = true;
            Monitor.PulseAll(_gate);
        }
    }
}
