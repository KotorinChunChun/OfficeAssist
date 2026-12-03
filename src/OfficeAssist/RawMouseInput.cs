using System.ComponentModel;
using System.Runtime.InteropServices;

namespace OfficeAssist;

// UIや低レベルフックが遅れても、別スレッドで実際のマウスの押下と解放を捕捉する。
internal sealed class RawMouseInput(DropGesture gesture, Action? wakeDrag) : NativeWindow, IDisposable
{
    const int WindowInput = 0x00FF;
    const ushort LeftDown = 0x0001, LeftUp = 0x0002;
    static readonly uint headerSize = (uint)Marshal.SizeOf<InputHeader>();
    static readonly uint inputSize = (uint)Marshal.SizeOf<MouseInput>();
    static readonly uint deviceSize = (uint)Marshal.SizeOf<InputDevice>();
    bool registered, tracking;

    internal bool Register()
    {
        try { CreateHandle(new CreateParams { Parent = new nint(-3) }); } // HWND_MESSAGE
        catch (Exception ex) when (ex is Win32Exception or InvalidOperationException) { return false; }
        registered = RegisterRawInputDevices([new(1, 2, 0x00000100, Handle)], 1, deviceSize); // RIDEV_INPUTSINK
        return registered;
    }

    protected override void WndProc(ref Message message)
    {
        if (message.Msg == WindowInput)
        {
            uint size = inputSize;
            if (GetRawInputData(message.LParam, 0x10000003, out var input, ref size, headerSize) == inputSize && input.Header.Type == 0)
            {
                ushort flags = input.ButtonFlags;
                if ((flags & LeftUp) != 0) { tracking = false; gesture.RecordRelease(); }
                if ((flags & LeftDown) != 0)
                {
                    tracking = true;
                    var point = MessagePosition(GetMessagePos());
                    gesture.RecordPress(point, Native.WindowFromPoint(point), DropPressSource.RawInput);
                }
                if (tracking || (flags & LeftUp) != 0) wakeDrag?.Invoke();
            }
        }
        base.WndProc(ref message);
    }

    internal static Point MessagePosition(uint position) => new(unchecked((short)position), unchecked((short)(position >> 16)));

    public void Dispose()
    {
        if (registered) RegisterRawInputDevices([new(1, 2, 1, 0)], 1, deviceSize); // RIDEV_REMOVE
        if (Handle != 0) DestroyHandle();
    }

    [StructLayout(LayoutKind.Sequential)]
    struct InputDevice(ushort usagePage, ushort usage, uint flags, nint target)
    {
        internal ushort UsagePage = usagePage, Usage = usage;
        internal uint Flags = flags;
        internal nint Target = target;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct InputHeader { internal uint Type, Size; internal nint Device, Parameter; }

    [StructLayout(LayoutKind.Sequential)]
    struct MouseInput
    {
        internal InputHeader Header;
        internal ushort Flags, Padding, ButtonFlags, ButtonData;
        internal uint RawButtons;
        internal int LastX, LastY;
        internal uint ExtraInformation;
    }

    [DllImport("user32.dll")] static extern bool RegisterRawInputDevices([In] InputDevice[] devices, uint count, uint size);
    [DllImport("user32.dll")] static extern uint GetRawInputData(nint input, uint command, out MouseInput data, ref uint size, uint headerBytes);
    [DllImport("user32.dll")] static extern uint GetMessagePos();
}
