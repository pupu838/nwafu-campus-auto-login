using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace Campus
{
    internal sealed class Settings
    {
        public int Interval { get; set; } = 60;
        public bool Monitoring { get; set; }

        public static Settings Read(string directory)
        {
            string path = Path.Combine(directory, "client.json");
            var json = new JavaScriptSerializer();
            if (File.Exists(path))
            {
                var saved = json.Deserialize<Settings>(File.ReadAllText(path));
                if (saved == null || saved.Interval < 5 || saved.Interval > 86400)
                    throw new InvalidDataException();
                return saved;
            }
            var result = new Settings();
            try
            {
                string legacy = File.ReadAllText(Path.Combine(directory, "config.json"));
                var values = json.DeserializeObject(legacy) as System.Collections.Generic.Dictionary<string, object>;
                if (values != null && values.TryGetValue("auth_probe_interval_sec", out var seconds)
                    && int.TryParse(Convert.ToString(seconds), out int interval) && interval >= 5 && interval <= 86400)
                    result.Interval = interval;
            }
            catch (Exception ex) when (ex is IOException || ex is ArgumentException || ex is InvalidOperationException) { }
            return result;
        }

        public void Save(string directory)
        {
            Directory.CreateDirectory(directory);
            string file = Path.Combine(directory, "client.json");
            string tmp = file + ".tmp";
            File.WriteAllText(tmp, new JavaScriptSerializer().Serialize(this));
            if (File.Exists(file)) File.Replace(tmp, file, null);
            else File.Move(tmp, file);
        }
    }

    internal static class Startup
    {
        const string Key = @"Software\Microsoft\Windows\CurrentVersion\Run";
        const string Name = "NWAFUAutoLogin";
        static string Script => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Startup), Name + ".vbs");
        internal static string Command(string exe) => "\"" + exe + "\" --autostart";
        internal static string Registered => Registry.GetValue(@"HKEY_CURRENT_USER\" + Key, Name, null) as string;
        public static bool Enabled => !string.IsNullOrWhiteSpace(Registered) || File.Exists(Script);

        public static void Set(bool enable, string exe)
        {
            string command = Command(exe);
            if (enable && command.Length > 260) throw new IOException("启动路径过长");
            if (enable || Registered != null)
            {
                using (var key = Registry.CurrentUser.CreateSubKey(Key))
                {
                    if (enable) key.SetValue(Name, command, RegistryValueKind.String);
                    else key.DeleteValue(Name, false);
                }
            }
            if (File.Exists(Script)) File.Delete(Script);
            if (enable ? Registered != command : Enabled) throw new IOException();
        }
    }

    internal sealed class Account
    {
        public readonly string User, Password;
        public Account(string user, string password) { User = user; Password = password; }
    }

    internal static class Vault
    {
        const string Legacy = "NWAFUAutoLogin";
        const string Target = Legacy + "/client";
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct Credential
        {
            public uint Flags, Type;
            public string TargetName, Comment;
            public System.Runtime.InteropServices.ComTypes.FILETIME LastWritten;
            public int Size;
            public IntPtr Blob;
            public uint Persist, AttributesCount;
            public IntPtr Attributes;
            public string Alias, User;
        }
        [DllImport("advapi32", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CredRead(string name, uint type, uint flags, out IntPtr data);
        [DllImport("advapi32", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CredWrite(ref Credential data, uint flags);
        [DllImport("advapi32", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CredDelete(string name, uint type, uint flags);
        [DllImport("advapi32")] static extern void CredFree(IntPtr data);

        internal static Account Read(string target)
        {
            if (!CredRead(target, 1, 0, out IntPtr data))
            {
                int error = Marshal.GetLastWin32Error();
                if (error == 1168) return null;
                throw new Win32Exception(error);
            }
            try
            {
                var c = Marshal.PtrToStructure<Credential>(data);
                return new Account(c.User, Marshal.PtrToStringUni(c.Blob, c.Size / 2));
            }
            finally { CredFree(data); }
        }

        public static Account Load()
        {
            var current = Read(Target);
            if (current != null) return current;
            // Python keyring splits the old username/password into two generic credentials.
            var primary = Read(Legacy);
            string user = (primary?.User == "username" ? primary : Read("username@" + Legacy))?.Password;
            string pass = (primary?.User == "password" ? primary : Read("password@" + Legacy))?.Password;
            return string.IsNullOrEmpty(user) || string.IsNullOrEmpty(pass) ? null : new Account(user, pass);
        }

        public static void Save(Account value, string target = Target)
        {
            var c = new Credential { Type = 1, TargetName = target, User = value.User, Persist = 2,
                Size = value.Password.Length * 2, Blob = Marshal.StringToCoTaskMemUni(value.Password) };
            try { if (!CredWrite(ref c, 0)) throw new Win32Exception(Marshal.GetLastWin32Error()); }
            finally { Marshal.ZeroFreeCoTaskMemUnicode(c.Blob); }
        }

        internal static void Remove(string name)
        {
            if (CredDelete(name, 1, 0)) return;
            int error = Marshal.GetLastWin32Error();
            if (error != 1168) throw new Win32Exception(error);
        }

        public static void Forget()
        {
            foreach (var name in new[] { "username@" + Legacy, "password@" + Legacy, Legacy, Target })
                Remove(name);
        }
    }

    internal static class Wifi
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct Adapter
        {
            public Guid Id;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string Description;
            public int State;
        }
        // Prefix of WLAN_CONNECTION_ATTRIBUTES through wlanAssociationAttributes.dot11Ssid.
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct Connection
        {
            public int State, Mode;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)] public string Profile;
            public uint Length;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)] public byte[] Ssid;
        }
        [DllImport("wlanapi")] static extern int WlanOpenHandle(int version, IntPtr reserved, out int used, out IntPtr handle);
        [DllImport("wlanapi")] static extern int WlanEnumInterfaces(IntPtr handle, IntPtr reserved, out IntPtr list);
        [DllImport("wlanapi")] static extern int WlanQueryInterface(IntPtr handle, ref Guid id, int opcode, IntPtr reserved,
            out int size, out IntPtr data, IntPtr type);
        [DllImport("wlanapi")] static extern void WlanFreeMemory(IntPtr data);
        [DllImport("wlanapi")] static extern int WlanCloseHandle(IntPtr handle, IntPtr reserved);

        static void Check(int error) { if (error != 0) throw new Win32Exception(error); }
        public static bool OnCampus()
        {
            var zero = IntPtr.Zero;
            Check(WlanOpenHandle(2, zero, out _, out IntPtr handle));
            try
            {
                Check(WlanEnumInterfaces(handle, zero, out IntPtr list));
                try
                {
                    for (int i = 0; i < Marshal.ReadInt32(list); i++)
                    {
                        var adapter = Marshal.PtrToStructure<Adapter>(list + 8 + i * Marshal.SizeOf<Adapter>());
                        if (adapter.State != 1) continue;
                        int error = WlanQueryInterface(handle, ref adapter.Id, 7, zero, out int size, out IntPtr data, zero);
                        if (error == 5023) continue;
                        Check(error);
                        try
                        {
                            if (size < Marshal.SizeOf<Connection>()) continue;
                            var c = Marshal.PtrToStructure<Connection>(data);
                            if (c.State == 1 && c.Length == 5 && Encoding.ASCII.GetString(c.Ssid, 0, 5) == "NWAFU")
                                return true;
                        }
                        finally { WlanFreeMemory(data); }
                    }
                    return false;
                }
                finally { WlanFreeMemory(list); }
            }
            finally { WlanCloseHandle(handle, zero); }
        }
    }
}
