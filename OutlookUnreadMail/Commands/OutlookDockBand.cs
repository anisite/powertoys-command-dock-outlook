using Microsoft.CommandPalette.Extensions.Toolkit;
using OutlookUnreadMailExtension.Pages;

namespace OutlookUnreadMailExtension.Commands;

// ListItem (pas CommandItem) : seul type dont PropertyChanged est observé par le framework
// pour les dock band items. Pattern identique au TimeDate extension de PowerToys.
internal sealed partial class OutlookDockBand : ListItem
{
    private int _lastCount;
    private CancellationTokenSource? _animCts;

    public OutlookDockBand(UnreadEmailsPage page)
    {
        Command = page;
        Title = "Outlook";
        Icon = new IconInfo("📧");
    }

    public void UpdateCount(int count)
    {
        _lastCount = count;
        // Ne pas écraser le titre si une animation de notification est en cours
        if (_animCts is null || _animCts.IsCancellationRequested)
            Title = count <= 0 ? "Outlook" : $"Outlook ({count})";
    }

    public void NotifyNewEmail(int totalCount, EmailInfo? email)
    {
        _lastCount = totalCount;

        // Annule l'animation précédente si elle tourne encore
        _animCts?.Cancel();
        _animCts = new CancellationTokenSource();
        var token = _animCts.Token;

        // Titre informatif : sujet si disponible, sinon compteur (sans emoji — l'icône animée suffit)
        bool hasSender = email?.SenderName is { Length: > 0 } s
                         && s != "Expéditeur inconnu";
        Title = email is not null
            ? (hasSender
                ? $"{Clip(email.SenderName, 12)}: {Clip(email.Subject, 22)}"
                : Clip(email.Subject, 35))
            : "Nouveau courriel non lu";

        _ = Task.Run(async () =>
        {
            try
            {
                string[] frames = ["🔔", "📬"];
                for (int i = 0; i < 60; i++)          // 30 secondes
                {
                    token.ThrowIfCancellationRequested();
                    Icon = new IconInfo(frames[i % 2]);
                    await Task.Delay(500, token);
                }
            }
            catch (OperationCanceledException) { return; }

            // Retour à l'état normal
            Title = _lastCount <= 0 ? "Outlook" : $"Outlook ({_lastCount})";
            Icon  = new IconInfo("📧");
            _animCts = null;
        });
    }

    private static string Clip(string? s, int max)
    {
        if (string.IsNullOrEmpty(s)) return "";
        return s.Length <= max ? s : s[..(max - 1)] + "…";
    }
}
