using Microsoft.CommandPalette.Extensions;
using Microsoft.CommandPalette.Extensions.Toolkit;

namespace OutlookUnreadMailExtension.Commands;

public sealed partial class RefreshCommand : InvokableCommand
{
    private readonly OutlookService _outlookService;

    public override string Name => "Actualiser";
    public override IconInfo Icon => new("");  // Sync U+E72C

    public RefreshCommand(OutlookService outlookService)
    {
        _outlookService = outlookService;
    }

    public override ICommandResult Invoke()
    {
        _ = _outlookService.RefreshAsync();
        return CommandResult.KeepOpen();
    }
}
