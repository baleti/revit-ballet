using System;
using System.Windows.Forms;
namespace GridLab { internal sealed class Win32Owner : IWin32Window { public IntPtr Handle { get; private set; } public Win32Owner(IntPtr h) { Handle = h; } } }
