using Microsoft.CommandPalette.Extensions;
using Microsoft.CommandPalette.Extensions.Toolkit;
using OutlookUnreadMailExtension.Commands;
using OutlookUnreadMailExtension.Pages;

namespace OutlookUnreadMailExtension;

public sealed partial class OutlookUnreadMailCommandProvider : CommandProvider
{
    private readonly OutlookService _outlookService;
    private readonly UnreadEmailsPage _page;
    private readonly OutlookDockBand _bandItem;
    private readonly CommandItem _outlookCommand;
    private bool _disposed;

    public OutlookUnreadMailCommandProvider()
    {
        Id          = "com.outlook.unread.provider";
        DisplayName = "Outlook - Courriels non lus";
        Icon        = new IconInfo("");

        _outlookService = new OutlookService();
        _page     = new UnreadEmailsPage(_outlookService);
        _bandItem = new OutlookDockBand(_page);

        _outlookCommand = new CommandItem(_page)
        {
            Title    = "Outlook — Courriels non lus",
            Subtitle = DescribeCount(-1),
            Icon     = new IconInfo(""),
        };

        _outlookService.UnreadCountChanged += OnCountChanged;
        _outlookService.NewEmailsArrived   += OnNewEmailsArrived;
        _ = _outlookService.RefreshAsync();
    }

    private void OnCountChanged(int count)
    {
        _bandItem.UpdateCount(count);
        _outlookCommand.Subtitle = DescribeCount(count);
    }

    private void OnNewEmailsArrived(int delta)
    {
        var newestUnread = _outlookService.RecentEmails.FirstOrDefault(e => e.IsUnread);
        _bandItem.NotifyNewEmail(_outlookService.UnreadCount, newestUnread);
    }

    public override ICommandItem[] TopLevelCommands()
    {
        return
        [
            _outlookCommand,
            new CommandItem(new RefreshCommand(_outlookService))
            {
                Title    = "Actualiser",
                Subtitle = "Interroger Outlook maintenant",
                Icon     = new IconInfo(""),
            },
        ];
    }

    public override ICommandItem[] GetDockBands()
    {
        return [new WrappedDockItem([_bandItem], "com.outlook.unread.dockBand", "Outlook")
        {
            Icon = new IconInfo(""),
        }];
    }

    private static string DescribeCount(int count) => count switch
    {
        < 0 => "Outlook indisponible",
        0   => "Aucun courriel non lu",
        1   => "1 courriel non lu",
        _   => $"{count} courriels non lus",
    };

    public override void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _outlookService.UnreadCountChanged -= OnCountChanged;
        _outlookService.NewEmailsArrived   -= OnNewEmailsArrived;
        _outlookService.Dispose();
    }
}
