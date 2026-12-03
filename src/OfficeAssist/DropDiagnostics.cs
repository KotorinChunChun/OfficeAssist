namespace OfficeAssist;

internal enum DropStage
{
    MouseHook, MousePoll, MouseRawInput, SourceUnknown, ExcelDetected, OleEnter, OleUnsupported, OleLeave, OleDrop,
    NoOleDrop, Escape, FormDrop, ClipboardPaste, Paused, Busy, NoExcel, CaptureFailed,
    Accepted, ExcelLost, Completed, Cancelled, Failed
}

internal sealed class DropDiagnostics
{
    const int FileLimit = 64 * 1024;
    readonly string path;
    readonly Queue<string> pending = new();
    bool writing;
    Task writer = Task.CompletedTask;
    int sequence;

    internal DropDiagnostics(string path) => this.path = path;
    internal int NewAttempt() => ++sequence;

    internal void Record(int attempt, DropStage stage)
    {
        if (attempt == 0) return;
        lock (pending)
        {
            if (pending.Count == 128) pending.Dequeue();
            pending.Enqueue($"{DateTimeOffset.Now:O}\t{Environment.ProcessId}:{attempt}\t{stage}");
            if (writing) return;
            writing = true;
            writer = Task.Run(Write);
        }
    }

    internal Task FlushAsync() { lock (pending) return writer; }

    void Write()
    {
        while (true)
        {
            string[] lines;
            lock (pending)
            {
                if (pending.Count == 0) { writing = false; return; }
                lines = pending.ToArray();
                pending.Clear();
            }
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                var file = new FileInfo(path);
                if (file.Exists && file.Length >= FileLimit) File.Move(path, path + ".1", overwrite: true);
                File.AppendAllLines(path, lines);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
    }
}
