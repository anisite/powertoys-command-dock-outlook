using System;
using System.Runtime.InteropServices;

namespace OutlookTest
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("Test d'accès aux propriétés Outlook...");

            try
            {
                // Essayer de créer une instance Outlook
                Type? outlookType = Type.GetTypeFromProgID("Outlook.Application");
                if (outlookType == null)
                {
                    Console.WriteLine("Outlook n'est pas installé");
                    return;
                }

                dynamic outlook = Activator.CreateInstance(outlookType);
                dynamic ns = outlook.GetNamespace("MAPI");

                try
                {
                    ns.Logon(Type.Missing, Type.Missing, false, true);
                }
                catch { }

                dynamic inbox = ns.GetDefaultFolder(6); // olFolderInbox
                dynamic items = inbox.Items;

                Console.WriteLine($"Nombre d'éléments dans la boîte de réception: {items.Count}");

                if (items.Count > 0)
                {
                    // Prendre le premier email
                    dynamic mail = items[1]; // Index 1-based dans Outlook

                    Console.WriteLine("\nTest des propriétés de l'email:");

                    TestProperty(mail, "Subject", () => mail.Subject);
                    TestProperty(mail, "SenderName", () => mail.SenderName);
                    TestProperty(mail, "SenderEmailAddress", () => mail.SenderEmailAddress);
                    TestProperty(mail, "From", () => mail.From);
                    TestProperty(mail, "Sender.Name", () => mail.Sender?.Name);
                    TestProperty(mail, "ReceivedTime", () => mail.ReceivedTime);
                    TestProperty(mail, "UnRead", () => mail.UnRead);
                    TestProperty(mail, "EntryID", () => mail.EntryID);

                    // Test des autres propriétés possibles
                    TestProperty(mail, "SenderEmailType", () => mail.SenderEmailType);
                    TestProperty(mail, "SentOnBehalfOfName", () => mail.SentOnBehalfOfName);
                }
                else
                {
                    Console.WriteLine("Aucun email dans la boîte de réception");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Erreur: {ex.Message}");
                Console.WriteLine($"Type: {ex.GetType().Name}");
            }
        }

        static void TestProperty(dynamic mail, string propertyName, Func<object> getter)
        {
            try
            {
                var value = getter();
                Console.WriteLine($"{propertyName}: '{value}' (OK)");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"{propertyName}: ERREUR - {ex.GetType().Name}: {ex.Message}");
            }
        }
    }
}