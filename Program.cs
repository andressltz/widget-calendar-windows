using System;
using System.Runtime.InteropServices;
using System.Threading;
using UnifiedCalendarWidget.Widgets;

namespace UnifiedCalendarWidget
{
    public static class Program
    {
        private static readonly Guid WidgetProviderClsid = new("3F173B08-8C37-4D9A-B23B-D57B4A346C8E");
        private static uint _cookie;

        [STAThread]
        public static void Main(string[] args)
        {
            // Inicializa o threading model como MTA (requisito para COM de Widgets do Windows)
            CoInitializeEx(IntPtr.Zero, COINIT_MULTITHREADED);

            var classFactory = new WidgetProviderClassFactory();
            int hr = CoRegisterClassObject(
                WidgetProviderClsid,
                classFactory,
                CLSCTX_LOCAL_SERVER,
                REGCLS_MULTIPLEUSE,
                out _cookie);

            if (hr < 0)
            {
                Marshal.ThrowExceptionForHR(hr);
                return;
            }

            // Mantém o processo ativo enquanto o painel de widgets estiver utilizando
            var exitEvent = new ManualResetEvent(false);
            Console.CancelKeyPress += (_, e) =>
            {
                e.Cancel = true;
                exitEvent.Set();
            };

            exitEvent.WaitOne();

            CoRevokeClassObject(_cookie);
            CoUninitialize();
        }

        #region P/Invoke COM Registrations

        private const uint CLSCTX_LOCAL_SERVER = 4;
        private const uint REGCLS_MULTIPLEUSE = 1;
        private const uint COINIT_MULTITHREADED = 0x0;

        [DllImport("ole32.dll")]
        private static extern int CoInitializeEx(IntPtr pvReserved, uint dwCoInit);

        [DllImport("ole32.dll")]
        private static extern void CoUninitialize();

        [DllImport("ole32.dll")]
        private static extern int CoRegisterClassObject(
            [MarshalAs(UnmanagedType.LPStruct)] Guid rclsid,
            [MarshalAs(UnmanagedType.IUnknown)] object pUnk,
            uint dwClsContext,
            uint flags,
            out uint lpdwRegister);

        [DllImport("ole32.dll")]
        private static extern int CoRevokeClassObject(uint dwRegister);

        #endregion
    }

    [ComVisible(true)]
    public class WidgetProviderClassFactory : IClassFactory
    {
        public int CreateInstance(IntPtr pUnkOuter, ref Guid riid, out IntPtr ppvObject)
        {
            ppvObject = IntPtr.Zero;
            if (pUnkOuter != IntPtr.Zero)
            {
                return CLASS_E_NOAGGREGATION;
            }

            var provider = new CalendarWidgetProvider();
            var pIUnknown = Marshal.GetIUnknownForObject(provider);
            int hr = Marshal.QueryInterface(pIUnknown, ref riid, out ppvObject);
            Marshal.Release(pIUnknown);
            return hr;
        }

        public int LockServer(bool fLock) => 0;

        private const int CLASS_E_NOAGGREGATION = unchecked((int)0x80040110);
    }

    [ComImport]
    [Guid("00000001-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IClassFactory
    {
        [PreserveSig]
        int CreateInstance(IntPtr pUnkOuter, ref Guid riid, out IntPtr ppvObject);

        [PreserveSig]
        int LockServer(bool fLock);
    }
}
