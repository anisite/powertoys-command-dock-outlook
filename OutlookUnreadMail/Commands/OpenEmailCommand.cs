using System;
using System.Diagnostics;
using Microsoft.CommandPalette.Extensions;
using Microsoft.CommandPalette.Extensions.Toolkit;

namespace OutlookUnreadMailExtension.Commands;

public sealed partial class OpenEmailCommand : InvokableCommand
{
    private readonly EmailInfo _email;

    public override string Name => _email.Subject;
    public override IconInfo Icon => new(_email.IsUnread ? "●" : "○");

    public OpenEmailCommand(EmailInfo email)
    {
        _email = email;
    }

    public override ICommandResult Invoke()
    {
        var url = !string.IsNullOrEmpty(_email.OwaUrl)
            ? _email.OwaUrl
            : $"https://outlook.office.com/mail/search?q={Uri.EscapeDataString(_email.Subject)}";

        Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        return CommandResult.Dismiss();
    }
}
