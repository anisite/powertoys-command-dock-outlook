using System;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.CommandPalette.Extensions;

namespace OutlookUnreadMailExtension;

[ComVisible(true)]
[Guid("C8E3F7A2-1D4B-4E9C-8F2A-7B5D9E3C6A8F")]
[ComDefaultInterface(typeof(IExtension))]
public sealed partial class OutlookUnreadMailExtension : IExtension, IDisposable
{
    private readonly ManualResetEvent _exitEvent;
    private readonly OutlookUnreadMailCommandProvider _provider;

    public OutlookUnreadMailExtension(ManualResetEvent exitEvent)
    {
        _exitEvent = exitEvent;
        _provider = new OutlookUnreadMailCommandProvider();
    }

    public object GetProvider(ProviderType providerType)
    {
        return providerType == ProviderType.Commands ? _provider : null!;
    }

    public void Dispose()
    {
        _provider.Dispose();
        _exitEvent.Set();
    }
}
