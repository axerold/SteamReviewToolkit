using System;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace SteamReviewToolkit.AddIn
{
    // Word's KeyBindings collection can bind built-in commands and macros, but does not expose
    // VSTO Ribbon callbacks as commands. This UI-thread hook is scoped to Word's editor surface.
    internal sealed class CopyShortcutHook : IDisposable
    {
        private const int WhGetMessage = 3;
        private const int WmKeyDown = 0x0100;
        private const int WmKeyUp = 0x0101;
        private const int WmSysKeyDown = 0x0104;
        private const int WmSysKeyUp = 0x0105;
        private const int WmNull = 0;
        private const int PmRemove = 1;
        private const int VkC = 0x43;
        private const int VkControl = 0x11;
        private const int VkShift = 0x10;
        private const int VkMenu = 0x12;
        private const uint GaRoot = 2;

        private readonly HookProcedure procedure;
        private readonly Action copyBbCode;
        private readonly ShortcutDispatcher dispatcher;
        private IntPtr hook;
        private bool chordHandled;

        public CopyShortcutHook(Action copyBbCode)
        {
            this.copyBbCode = copyBbCode ?? throw new ArgumentNullException(nameof(copyBbCode));
            dispatcher = new ShortcutDispatcher(DispatchCopy);
            procedure = OnMessage;
            hook = SetWindowsHookEx(WhGetMessage, procedure, IntPtr.Zero, GetCurrentThreadId());
            if (hook == IntPtr.Zero)
            {
                dispatcher.Dispose();
                throw new InvalidOperationException("Не удалось зарегистрировать горячую клавишу Steam.");
            }
        }

        private IntPtr OnMessage(int code, IntPtr messageType, IntPtr messagePointer)
        {
            if (code >= 0 && messagePointer != IntPtr.Zero && messageType.ToInt32() == PmRemove)
            {
                var message = (NativeMessage)Marshal.PtrToStructure(messagePointer, typeof(NativeMessage));
                if (message.Message == WmKeyUp || message.Message == WmSysKeyUp)
                {
                    if (message.WParam.ToInt32() == VkC)
                        chordHandled = false;
                }
                else if ((message.Message == WmKeyDown || message.Message == WmSysKeyDown) &&
                    message.WParam.ToInt32() == VkC && HasChordModifiers() && IsWordEditorFocused())
                {
                    if (!chordHandled)
                    {
                        if (!dispatcher.PostCopy())
                            return CallNextHookEx(hook, code, messageType, messagePointer);
                        chordHandled = true;
                    }
                    message.Message = WmNull;
                    message.WParam = IntPtr.Zero;
                    message.LParam = IntPtr.Zero;
                    Marshal.StructureToPtr(message, messagePointer, false);
                    return IntPtr.Zero;
                }
            }

            return CallNextHookEx(hook, code, messageType, messagePointer);
        }

        private static bool HasChordModifiers() =>
            IsDown(VkControl) && IsDown(VkShift) && IsDown(VkMenu);

        private static bool IsDown(int key) => (GetKeyState(key) & 0x8000) != 0;

        private static bool IsWordEditorFocused()
        {
            var focus = GetFocus();
            if (focus == IntPtr.Zero || GetAncestor(focus, GaRoot) != GetForegroundWindow())
                return false;

            var current = focus;
            var className = new StringBuilder(128);
            while (current != IntPtr.Zero)
            {
                className.Clear();
                GetClassName(current, className, className.Capacity);
                if (string.Equals(className.ToString(), "_WwG", StringComparison.OrdinalIgnoreCase))
                    return true;
                current = GetParent(current);
            }

            return false;
        }

        private void DispatchCopy() => copyBbCode();

        public void Dispose()
        {
            if (hook != IntPtr.Zero)
            {
                UnhookWindowsHookEx(hook);
                hook = IntPtr.Zero;
            }
            dispatcher.Dispose();
        }

        private sealed class ShortcutDispatcher : NativeWindow, IDisposable
        {
            private const int WmAppCopy = 0x8000 + 73;
            private readonly Action callback;

            public ShortcutDispatcher(Action callback)
            {
                this.callback = callback;
                var parameters = new CreateParams { Caption = "SteamReviewToolkit.CopyShortcut" };
                CreateHandle(parameters);
            }

            public bool PostCopy() => PostMessage(Handle, WmAppCopy, IntPtr.Zero, IntPtr.Zero);

            protected override void WndProc(ref Message message)
            {
                if (message.Msg == WmAppCopy)
                {
                    callback();
                    return;
                }
                base.WndProc(ref message);
            }

            public void Dispose() => DestroyHandle();
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeMessage
        {
            public IntPtr HWnd;
            public int Message;
            public IntPtr WParam;
            public IntPtr LParam;
            public uint Time;
            public int PointX;
            public int PointY;
        }

        private delegate IntPtr HookProcedure(int code, IntPtr messageType, IntPtr messagePointer);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProcedure callback, IntPtr module, uint threadId);
        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr messageType, IntPtr messagePointer);
        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")]
        private static extern short GetKeyState(int virtualKey);
        [DllImport("user32.dll")]
        private static extern IntPtr GetFocus();
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr window, uint flags);
        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder className, int maxCount);
        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PostMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
    }
}
