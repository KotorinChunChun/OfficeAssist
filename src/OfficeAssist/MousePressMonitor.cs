using System.Runtime.InteropServices;

namespace OfficeAssist;

// ExcelとのCOM処理中も入力を止めないよう、フックは短時間で応答する専用スレッドで動かす。
internal sealed class MousePressMonitor : IDisposable
{
    const int LowLevelMouse = 14;
    const int LowLevelKeyboard = 13;
    const int LeftButtonDown = 0x0201, LeftButtonUp = 0x0202;
    const int MouseMove = 0x0200;
    const int KeyDown = 0x0100, KeyUp = 0x0101, SystemKeyUp = 0x0105;
    const uint Quit = 0x0012;
    readonly Thread worker;
    readonly DropGesture gesture;
    readonly Func<int, bool>? paste;
    readonly Action? wakeDrag;
    bool pasteHeld;
    uint threadId;
    internal bool Installed => threadId != 0 && worker.IsAlive;
    internal bool UsesRawMouse { get; private set; }

    internal MousePressMonitor(DropGesture gesture, Func<int, bool>? paste = null, Action? wakeDrag = null)
    {
        this.gesture = gesture;
        this.paste = paste;
        this.wakeDrag = wakeDrag;
        var ready = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        worker = new Thread(() => Run(ready)) { IsBackground = true, Name = "OfficeAssist.MousePress" };
        worker.Start();
        ready.Task.GetAwaiter().GetResult();
    }

    void Run(TaskCompletionSource ready)
    {
        HookProcedure callback = OnMouse;
        HookProcedure keyboard = OnKeyboard;
        nint hook = 0, keyboardHook = 0;
        using var rawMouse = new RawMouseInput(gesture, wakeDrag);
        try
        {
            // PostThreadMessageを受け取れるよう、先にこのスレッドのキューを作る。
            PeekMessage(out _, 0, 0, 0, 0);
            UsesRawMouse = rawMouse.Register();
            hook = SetWindowsHookEx(LowLevelMouse, callback, GetModuleHandle(null), 0);
            if (paste is not null) keyboardHook = SetWindowsHookEx(LowLevelKeyboard, keyboard, GetModuleHandle(null), 0);
            if (UsesRawMouse || hook != 0 || keyboardHook != 0) threadId = GetCurrentThreadId();
        }
        finally { ready.SetResult(); }

        // フックが利用できない環境では、サービスが押下を従来のタイマーで補う。
        if (threadId == 0) return;
        try { while (GetMessage(out var message, 0, 0, 0) > 0) DispatchMessage(ref message); }
        finally
        {
            if (keyboardHook != 0) UnhookWindowsHookEx(keyboardHook);
            if (hook != 0) UnhookWindowsHookEx(hook);
            GC.KeepAlive(keyboard);
            GC.KeepAlive(callback);
        }
    }

    nint OnKeyboard(int code, nint message, nint data)
    {
        const int vKey = 0x56;
        if (paste is not null && code == 0 && Marshal.ReadInt32(data) == vKey)
        {
            if (message == KeyUp || message == SystemKeyUp)
            {
                if (pasteHeld) { pasteHeld = false; return 1; }
            }
            else if (message == KeyDown)
            {
                if (pasteHeld) return 1;
                if ((Native.GetAsyncKeyState(0x11) & 0x8000) != 0 && (Native.GetAsyncKeyState(0x12) & 0x8000) == 0 &&
                    (Native.GetAsyncKeyState(0x5B) & 0x8000) == 0 && (Native.GetAsyncKeyState(0x5C) & 0x8000) == 0 &&
                    paste((Native.GetAsyncKeyState(0x10) & 0x8000) != 0 ? 4 : 0))
                { pasteHeld = true; return 1; }
            }
        }
        return CallNextHookEx(0, code, message, data);
    }

    nint OnMouse(int code, nint message, nint data)
    {
        // Raw Inputと物理マウスのフックを二重処理しない。合成入力と登録失敗時はフックを使う。
        if (code == 0 && UsesRawMouse && (Marshal.ReadInt32(data, 12) & 1) == 0)
            return CallNextHookEx(0, code, message, data);
        if (code == 0 && message == LeftButtonDown)
        {
            // MSLLHOOKSTRUCTの先頭はスクリーン座標のPOINT。
            var position = new Point(Marshal.ReadInt32(data), Marshal.ReadInt32(data, sizeof(int)));
            gesture.RecordPress(position, Native.WindowFromPoint(position));
            wakeDrag?.Invoke();
        }
        else if (code == 0 && message == LeftButtonUp) { gesture.RecordRelease(); wakeDrag?.Invoke(); }
        else if (wakeDrag is not null && code == 0 && message == MouseMove && (Native.GetAsyncKeyState(1) & 0x8000) != 0) wakeDrag();
        return CallNextHookEx(0, code, message, data);
    }

    public void Dispose()
    {
        if (Installed) PostThreadMessage(threadId, Quit, 0, 0);
        worker.Join(1000);
    }

    [StructLayout(LayoutKind.Sequential)]
    struct NativeMessage
    {
        internal nint Window;
        internal uint Message;
        internal nuint WParam;
        internal nint LParam;
        internal uint Time;
        internal Point Position;
        internal uint Private;
    }

    delegate nint HookProcedure(int code, nint message, nint data);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("kernel32.dll", EntryPoint = "GetModuleHandleW", CharSet = CharSet.Unicode)] static extern nint GetModuleHandle(string? name);
    [DllImport("user32.dll", EntryPoint = "SetWindowsHookExW")] static extern nint SetWindowsHookEx(int id, HookProcedure callback, nint module, uint thread);
    [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(nint hook);
    [DllImport("user32.dll")] static extern nint CallNextHookEx(nint hook, int code, nint message, nint data);
    [DllImport("user32.dll", EntryPoint = "PeekMessageW")] static extern bool PeekMessage(out NativeMessage message, nint window, uint min, uint max, uint remove);
    [DllImport("user32.dll", EntryPoint = "GetMessageW")] static extern int GetMessage(out NativeMessage message, nint window, uint min, uint max);
    [DllImport("user32.dll", EntryPoint = "DispatchMessageW")] static extern nint DispatchMessage(ref NativeMessage message);
    [DllImport("user32.dll", EntryPoint = "PostThreadMessageW")] static extern bool PostThreadMessage(uint thread, uint message, nint wParam, nint lParam);
}
