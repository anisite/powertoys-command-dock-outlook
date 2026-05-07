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

                    TestProperty(mail, "Subject");
                    TestProperty(mail, "SenderName");
                    TestProperty(mail, "SenderEmailAddress");
                    TestProperty(mail, "From");
                    TestProperty(mail, "Sender.Name");
                    TestProperty(mail, "ReceivedTime");
                    TestProperty(mail, "UnRead");
                    TestProperty(mail, "EntryID");

                    // Test des autres propriétés possibles
                    TestProperty(mail, "SenderEmailType");
                    TestProperty(mail, "SentOnBehalfOfName");

                    // Test des propriétés MAPI
                    Console.WriteLine("\nTest des propriétés MAPI:");
                    TestMAPIProperty(mail, "PR_SENDER_NAME", "http://schemas.microsoft.com/mapi/proptag/0x0C1A001F");
                    TestMAPIProperty(mail, "PR_SENT_REPRESENTING_NAME", "http://schemas.microsoft.com/mapi/proptag/0x0065001F");
                    TestMAPIProperty(mail, "PR_SENDER_NAME_W", "http://schemas.microsoft.com/mapi/proptag/0x0C19001F");
                    TestMAPIProperty(mail, "PR_SENT_REPRESENTING_NAME_W", "http://schemas.microsoft.com/mapi/proptag/0x0042001F");

                    // Test d'autres propriétés DASL
                    TestMAPIProperty(mail, "Sender SMTP Address", "http://schemas.microsoft.com/mapi/proptag/0x5D01001F");
                    TestMAPIProperty(mail, "Sender Name DASL", "http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/sendername");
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

        static void TestProperty(dynamic mail, string propertyName)
        {
            try
            {
                object value = null;
                switch (propertyName)
                {
                    case "Subject": value = mail.Subject; break;
                    case "SenderName": value = mail.SenderName; break;
                    case "SenderEmailAddress": value = mail.SenderEmailAddress; break;
                    case "From": value = mail.From; break;
                    case "Sender.Name": value = mail.Sender?.Name; break;
                    case "ReceivedTime": value = mail.ReceivedTime; break;
                    case "UnRead": value = mail.UnRead; break;
                    case "EntryID": value = mail.EntryID; break;
                    case "SenderEmailType": value = mail.SenderEmailType; break;
                    case "SentOnBehalfOfName": value = mail.SentOnBehalfOfName; break;
                }
                Console.WriteLine($"{propertyName}: '{value}' (OK)");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"{propertyName}: ERREUR - {ex.GetType().Name}: {ex.Message}");
            }
        }

        static void TestMAPIProperty(dynamic mail, string propertyName, string daslProperty)
        {
            try
            {
                dynamic accessor = mail.PropertyAccessor;
                object value = accessor.GetProperty(daslProperty);
                Console.WriteLine($"{propertyName}: '{value}' (OK)");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"{propertyName}: ERREUR - {ex.GetType().Name}: {ex.Message}");
            }
        }
    }
}
