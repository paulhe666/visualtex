using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace VisualTeX.WordVsto;

/// <summary>
/// A dialog that stays open beside the document (not modal) runs on Word's thread, and Word's message loop does not
/// give a WinForms window its keys first the way WinForms' own loop does: Tab, Enter, Esc and Alt+letter did nothing
/// in it. While the dialog is open, a message hook on that thread (this thread only, never a system-wide one) hands
/// each key message for the dialog's windows to WinForms' dialog-key processing; a key that processing takes is
/// turned into WM_NULL, as WinForms' own loop drops it.
/// </summary>
internal sealed class ModelessDialogKeys : IDisposable
{
    private const int WhGetMessage = 3;
    private const int PmRemove = 1;
    private const uint WmKeyFirst = 0x0100;
    private const uint WmKeyLast = 0x0109;

    private readonly Form _form;
    private HookProc? _callback;
    private IntPtr _hook;

    internal ModelessDialogKeys(Form form)
    {
        _form = form ?? throw new ArgumentNullException(nameof(form));
        _callback = Callback;
        _hook = SetWindowsHookEx(WhGetMessage, _callback, IntPtr.Zero, GetCurrentThreadId());
        if (_hook == IntPtr.Zero)
            WordDoubleClickHook.TraceMessage(
                $"modeless-dialog-keys-unavailable error={new Win32Exception(Marshal.GetLastWin32Error()).Message}");
    }

    private IntPtr Callback(int code, IntPtr wParam, IntPtr lParam)
    {
        if (code >= 0 && wParam.ToInt64() == PmRemove && !_form.IsDisposed)
        {
            try
            {
                var message = Marshal.PtrToStructure<NativeMessage>(lParam);
                if (message.Message >= WmKeyFirst && message.Message <= WmKeyLast)
                {
                    var control = Control.FromChildHandle(message.Window);
                    if (control is not null && (control == _form || _form.Contains(control)))
                    {
                        var winForms = Message.Create(message.Window, unchecked((int)message.Message), message.WParam, message.LParam);
                        if (control.PreProcessControlMessage(ref winForms) == PreProcessControlState.MessageProcessed)
                        {
                            message.Message = 0;
                            Marshal.StructureToPtr(message, lParam, false);
                        }
                    }
                }
            }
            catch (Exception error)
            {
                WordDoubleClickHook.TraceMessage($"modeless-dialog-keys-error {error.GetType().Name}:{error.Message}");
            }
        }
        return CallNextHookEx(_hook, code, wParam, lParam);
    }

    public void Dispose()
    {
        if (_hook != IntPtr.Zero)
        {
            try { UnhookWindowsHookEx(_hook); } catch (Exception ignored) { IgnoredErrors.Ignore(ignored); }
            _hook = IntPtr.Zero;
        }
        _callback = null;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct NativeMessage
    {
        public IntPtr Window;
        public uint Message;
        public IntPtr WParam;
        public IntPtr LParam;
        public uint Time;
        public int X;
        public int Y;
    }

    private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetWindowsHookEx(int idHook, HookProc callback, IntPtr module, uint threadId);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool UnhookWindowsHookEx(IntPtr hook);

    [DllImport("user32.dll")]
    private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();
}
