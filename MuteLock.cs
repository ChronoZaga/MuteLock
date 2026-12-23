using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.ServiceProcess;
using System.Threading;
using Microsoft.Win32;

[assembly: AssemblyTitle("MuteLock")]
[assembly: AssemblyProduct("MuteLock")]
[assembly: AssemblyDescription("Mutes the sound on lock, unlock, log off, restart and shutdown")]
[assembly: AssemblyCompany("ChronoZaga")]
[assembly: ComVisible(false)]

namespace MuteLock
{
    internal static class Program
    {
        private const string ServiceName = "MuteLock";

        private static int Main(string[] args)
        {
            if (!Environment.UserInteractive)
            {
                ServiceBase.Run(new MuteLockService());
                return 0;
            }

            if (args.Length > 0)
            {
                switch (args[0].ToLowerInvariant())
                {
                    case "/installservice":
                        return InstallService() ? 0 : 1;
                    case "/uninstallservice":
                        ShowUninstallInstructions();
                        return 0;
                }
            }

            return RunInBackground();
        }

        private static int RunInBackground()
        {
            bool createdNew;
            using (new Mutex(true, "MuteLock_SingleInstance", out createdNew))
            {
                if (!createdNew)
                {
                    return 0;
                }

                Audio.Mute();

                // Main has no [STAThread], so SystemEvents runs its own message loop thread.
                SystemEvents.SessionSwitch += OnSessionSwitch;
                SystemEvents.SessionEnded += OnSessionEnded;

                while (true)
                {
                    Thread.Sleep(Timeout.Infinite);
                }
            }
        }

        private static void OnSessionSwitch(object sender, SessionSwitchEventArgs e)
        {
            if (e.Reason == SessionSwitchReason.SessionLock || e.Reason == SessionSwitchReason.SessionUnlock)
            {
                Audio.Mute();
            }
        }

        private static void OnSessionEnded(object sender, SessionEndedEventArgs e)
        {
            Audio.Mute();
        }

        private static bool InstallService()
        {
            // The escaped inner quotes are stored with the path, so folders with spaces are safe.
            string binPath = "\"\\\"" + ExePath + "\\\"\"";

            if (!RunSc("create " + ServiceName + " binPath= " + binPath + " start= auto"))
            {
                return false;
            }

            RunSc("description " + ServiceName + " \"Mutes audio on lock, unlock, and session end events.\"");
            return RunSc("start " + ServiceName);
        }

        private static void ShowUninstallInstructions()
        {
            // A windowed app starts without a console: use the caller's, or open a new one.
            bool ownConsole = !AttachConsole(AttachParentProcess);
            if (ownConsole)
            {
                AllocConsole();
            }

            Console.WriteLine();
            Console.WriteLine("To uninstall the MuteLock service, run these commands as administrator:");
            Console.WriteLine();
            Console.WriteLine("  sc.exe stop " + ServiceName);
            Console.WriteLine("  sc.exe delete " + ServiceName);
            Console.WriteLine();
            Console.WriteLine("If the first command says the service has not been started, run the second one anyway.");

            if (ownConsole)
            {
                Console.WriteLine();
                Console.WriteLine("Press any key to close this window.");
                Console.ReadKey(true);
            }
        }

        private const int AttachParentProcess = -1;

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool AttachConsole(int processId);

        [DllImport("kernel32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool AllocConsole();

        private static bool RunSc(string arguments)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo();
                info.FileName = Path.Combine(Environment.SystemDirectory, "sc.exe");
                info.Arguments = arguments;
                info.UseShellExecute = false;
                info.CreateNoWindow = true;

                using (Process process = Process.Start(info))
                {
                    process.WaitForExit();
                    return process.ExitCode == 0;
                }
            }
            catch (Exception)
            {
                return false;
            }
        }

        private static string ExePath
        {
            get { return Assembly.GetExecutingAssembly().Location; }
        }
    }

    internal sealed class MuteLockService : ServiceBase
    {
        public MuteLockService()
        {
            ServiceName = "MuteLock";
            CanHandleSessionChangeEvent = true;
            CanShutdown = true;
        }

        protected override void OnStart(string[] args)
        {
            Audio.Mute();
        }

        protected override void OnSessionChange(SessionChangeDescription change)
        {
            if (change.Reason == SessionChangeReason.SessionLock ||
                change.Reason == SessionChangeReason.SessionUnlock ||
                change.Reason == SessionChangeReason.SessionLogoff)
            {
                Audio.Mute();
            }
        }

        protected override void OnShutdown()
        {
            Audio.Mute();
        }
    }

    internal static class Audio
    {
        private const int DataFlowRender = 0;
        private const int RoleMultimedia = 1;
        private const int ClsCtxAll = 0x17;

        // Sets the default playback device to volume 0 and mutes it.
        public static void Mute()
        {
            object enumerator = null;
            IMMDevice device = null;
            object endpoint = null;

            try
            {
                enumerator = new MMDeviceEnumerator();
                ((IMMDeviceEnumerator)enumerator).GetDefaultAudioEndpoint(DataFlowRender, RoleMultimedia, out device);

                Guid iid = typeof(IAudioEndpointVolume).GUID;
                device.Activate(ref iid, ClsCtxAll, IntPtr.Zero, out endpoint);

                IAudioEndpointVolume volume = (IAudioEndpointVolume)endpoint;
                Guid context = Guid.Empty;
                volume.SetMasterVolumeLevelScalar(0f, ref context);
                volume.SetMute(true, ref context);
            }
            catch (Exception)
            {
                // No playback device, or the audio service is not running: nothing to mute.
            }
            finally
            {
                Release(endpoint);
                Release(device);
                Release(enumerator);
            }
        }

        private static void Release(object comObject)
        {
            if (comObject != null)
            {
                Marshal.ReleaseComObject(comObject);
            }
        }
    }

    // Windows Core Audio interfaces. Method order must match the Windows headers.

    [ComImport, Guid("BCDE0395-E52F-467C-8E3D-C4579291692E")]
    internal class MMDeviceEnumerator
    {
    }

    [ComImport, Guid("A95664D2-9614-4F35-A746-DE8DB63617E6"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IMMDeviceEnumerator
    {
        void EnumAudioEndpoints(int dataFlow, int stateMask, out IntPtr devices);
        void GetDefaultAudioEndpoint(int dataFlow, int role, out IMMDevice device);
    }

    [ComImport, Guid("D666063F-1587-4E43-81F1-B948E807363F"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IMMDevice
    {
        void Activate(ref Guid iid, int clsCtx, IntPtr activationParams, [MarshalAs(UnmanagedType.IUnknown)] out object instance);
    }

    [ComImport, Guid("5CDF2C82-841E-4546-9722-0CF74078229A"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IAudioEndpointVolume
    {
        void RegisterControlChangeNotify(IntPtr notify);
        void UnregisterControlChangeNotify(IntPtr notify);
        void GetChannelCount(out uint count);
        [PreserveSig] int SetMasterVolumeLevel(float levelDb, ref Guid eventContext);
        [PreserveSig] int SetMasterVolumeLevelScalar(float level, ref Guid eventContext);
        void GetMasterVolumeLevel(out float levelDb);
        void GetMasterVolumeLevelScalar(out float level);
        [PreserveSig] int SetChannelVolumeLevel(uint channel, float levelDb, ref Guid eventContext);
        [PreserveSig] int SetChannelVolumeLevelScalar(uint channel, float level, ref Guid eventContext);
        void GetChannelVolumeLevel(uint channel, out float levelDb);
        void GetChannelVolumeLevelScalar(uint channel, out float level);
        [PreserveSig] int SetMute([MarshalAs(UnmanagedType.Bool)] bool mute, ref Guid eventContext);
    }
}
