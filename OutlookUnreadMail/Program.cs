using System;
using System.Threading;
using Microsoft.CommandPalette.Extensions;
using Shmuelie.WinRTServer;
using Shmuelie.WinRTServer.CsWinRT;

namespace OutlookUnreadMailExtension;

class Program
{
    [MTAThread]
    public static void Main(string[] args)
    {
        if (args.Length == 0 || args[0] != "-RegisterProcessAsComServer")
        {
            Console.WriteLine("Ce programme est activé par Command Palette via COM.");
            return;
        }
        ComServer server = new();
        ManualResetEvent exitEvent = new(false);

        // Une seule instance partagée — CmdPal la réutilise à chaque activation
        OutlookUnreadMailExtension extensionInstance = new(exitEvent);
        server.RegisterClass<OutlookUnreadMailExtension, IExtension>(() => extensionInstance);
        server.Start();

        // Bloque jusqu'à ce que CmdPal libère l'extension (appelle Dispose)
        exitEvent.WaitOne();

        server.Stop();
        server.UnsafeDispose();
    }
}
