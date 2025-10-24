using System;
using System.Runtime.InteropServices;

namespace MS_Lib_d7.Custom
{
    /// <summary>
    /// Реализация одного метода из Marshal
    /// Минимум для .NET 6 метода GetActiveObject() из Marshal уже нет
    /// </summary>
    public static class Marshal2
    {
        internal const string OLEAUT32 = "oleaut32.dll";
        internal const string OLE32 = "ole32.dll";

        public static object GetActiveObject(string progID)
        {
            if (string.IsNullOrEmpty(progID))
                throw new ArgumentNullException(nameof(progID));

            Guid clsid;

            try { CLSIDFromProgIDEx(progID, out clsid); }
            catch { CLSIDFromProgID(progID, out clsid); }

            GetActiveObject(ref clsid, IntPtr.Zero, out object obj);
            return obj;
        }

        [DllImport(OLE32, PreserveSig = false)]
        private static extern void CLSIDFromProgIDEx(
            [MarshalAs(UnmanagedType.LPWStr)] string progId,
            out Guid clsid);

        [DllImport(OLE32, PreserveSig = false)]
        private static extern void CLSIDFromProgID(
            [MarshalAs(UnmanagedType.LPWStr)] string progId,
            out Guid clsid);

        [DllImport(OLEAUT32, PreserveSig = false)]
        private static extern void GetActiveObject(
            ref Guid rclsid,
            IntPtr reserved,
            [MarshalAs(UnmanagedType.Interface)] out object ppunk);
    }
}
