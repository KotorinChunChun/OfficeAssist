using KotorinToys.Integration;
using System.IO.Pipes;
using System.Text.Json;

internal static partial class Program
{
    static void CheckManagementReleaseVersion(string version)
    {
        using var dispatcher = new Control();
        using var context = new ApplicationContext();
        string id = "office-assist-version-test-" + Guid.NewGuid().ToString("N");
        using var endpoint = new ManagementEndpoint(id, dispatcher, () => { }, context.ExitThread);

        var result = Task.Run(async () =>
        {
            try
            {
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
                using var pipe = new NamedPipeClientStream(".", ManagementEndpoint.PipeName(id),
                    PipeDirection.InOut, PipeOptions.Asynchronous);
                await pipe.ConnectAsync(timeout.Token);
                using var writer = new StreamWriter(pipe, leaveOpen: true) { AutoFlush = true };
                using var reader = new StreamReader(pipe, leaveOpen: true);
                await writer.WriteLineAsync("status".AsMemory(), timeout.Token);
                using var response = JsonDocument.Parse(await reader.ReadLineAsync(timeout.Token) ?? "");
                var status = response.RootElement;
                return status.GetProperty("protocolVersion").GetInt32() == 2 &&
                    status.GetProperty("ready").GetBoolean() &&
                    status.GetProperty("pid").GetInt32() == Environment.ProcessId &&
                    status.GetProperty("version").GetString() == version;
            }
            finally { dispatcher.BeginInvoke(context.ExitThread); }
        });

        Application.Run(context);
        Check(result.GetAwaiter().GetResult(), "管理IPCの応答に対象プロセスの版を含める");
    }
}
