using System;
using System.Linq;
using Microsoft.CommandPalette.Extensions;
using Microsoft.CommandPalette.Extensions.Toolkit;
using OutlookUnreadMailExtension.Commands;

namespace OutlookUnreadMailExtension.Pages;

public sealed partial class UnreadEmailsPage : ListPage
{
    private readonly OutlookService _outlookService;

    public UnreadEmailsPage(OutlookService outlookService)
    {
        _outlookService = outlookService;
        Name = "Courriels récents — Outlook";
        Icon = new IconInfo("");
    }

    public override IListItem[] GetItems()
    {
        // Force un refresh synchrone à chaque ouverture de la liste pour avoir l'état réel d'Outlook
        _outlookService.RefreshAsync().GetAwaiter().GetResult();

        var count  = _outlookService.UnreadCount;
        var emails = _outlookService.RecentEmails;

        if (count < 0)
        {
            var errorDetail = _outlookService.LastError ?? "Vérifiez qu'Outlook est installé et que vous êtes connecté";
            return
            [
                new ListItem(new NoOpCommand())
                {
                    Title    = "Outlook est indisponible",
                    Subtitle = errorDetail,
                    Icon     = new IconInfo(""),
                },
                new ListItem(new RefreshCommand(_outlookService))
                {
                    Title = "Réessayer",
                    Icon  = new IconInfo(""),
                },
            ];
        }

        if (emails.Count == 0)
        {
            string title    = count == 0
                ? "Aucun courriel récent"
                : $"{count} courriel(s) non lu(s) — liste indisponible";
            string subtitle = count == 0
                ? "Votre boîte de réception est à jour"
                : (_outlookService.LastError ?? "Outlook bloque la lecture de la liste (Object Model Guard)");
            return
            [
                new ListItem(new NoOpCommand())
                {
                    Title    = title,
                    Subtitle = subtitle,
                    Icon     = new IconInfo(count == 0 ? "" : ""),
                },
                new ListItem(new RefreshCommand(_outlookService))
                {
                    Title = "Actualiser",
                    Icon  = new IconInfo(""),
                },
            ];
        }

        return emails
            .Select(email => new ListItem(new OpenEmailCommand(email))
            {
                Title    = email.Subject,
                Subtitle = $"{email.SenderName}  •  {FormatDate(email.Received)}",
                Icon     = new IconInfo(email.IsUnread ? "●" : "○"),
            })
            .Append(new ListItem(new RefreshCommand(_outlookService))
            {
                Title    = "Actualiser",
                Subtitle = "Interroger Outlook à nouveau",
                Icon     = new IconInfo(""),
            })
            .Cast<IListItem>()
            .ToArray();
    }

    private static string FormatDate(DateTime dt)
    {
        var now = DateTime.Now;
        if (dt.Date == now.Date)             return $"Aujourd'hui {dt:HH:mm}";
        if (dt.Date == now.Date.AddDays(-1)) return $"Hier {dt:HH:mm}";
        return dt.ToString("ddd d MMM, HH:mm");
    }
}
