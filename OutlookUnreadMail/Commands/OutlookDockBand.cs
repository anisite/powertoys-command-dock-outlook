using Microsoft.CommandPalette.Extensions.Toolkit;
using OutlookUnreadMailExtension.Pages;

namespace OutlookUnreadMailExtension.Commands;

// ListItem (pas CommandItem) : seul type dont PropertyChanged est observé par le framework
// pour les dock band items. Pattern identique au TimeDate extension de PowerToys.
internal sealed partial class OutlookDockBand : ListItem
{
    public OutlookDockBand(UnreadEmailsPage page)
    {
        Command = page;  // clic → navigation vers la page des courriels
        Title = "Outlook";
        Icon = new IconInfo("");
    }

    public void UpdateCount(int count)
    {
        Title = count <= 0 ? "Outlook" : $"Outlook ({count})";
    }
}
