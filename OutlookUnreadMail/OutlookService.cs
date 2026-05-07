using System.Runtime.InteropServices;

namespace OutlookUnreadMailExtension;

public sealed class OutlookService : IDisposable
{
    public event Action<int>? UnreadCountChanged;
    public event Action<int>?  NewEmailsArrived;   // delta (nb de nouveaux non-lus)

    public int UnreadCount { get; private set; } = -1;
    private int _previousUnreadCount = -1;
    public string? LastError { get; private set; }
    public IReadOnlyList<EmailInfo> RecentEmails { get; private set; } = [];

    private bool _disposed;
    private SemaphoreSlim _refreshLock = new(1, 1);
    private readonly System.Timers.Timer _timer;

    // Items COM objects kept alive to prevent GC from dropping event sinks
    private readonly List<object> _watchedItems = [];
    private bool _eventsSubscribed;

    // {00063075-0000-0000-C000-000000000046} = Outlook ItemsEvents dispinterface
    private static readonly Guid ItemsEventsIid = new("00063075-0000-0000-C000-000000000046");
    private const int DispidItemAdd    = 0xF001;
    private const int DispidItemChange = 0xF002;

    public async Task RefreshAsync()
    {
        if (_disposed) return;
        if (!await _refreshLock.WaitAsync(0))
            return;
        try
        {
            var (count, emails, error) = await Task.Run(QueryOutlook).ConfigureAwait(false);
            int prev = _previousUnreadCount;
            UnreadCount = count;
            _previousUnreadCount = count;
            RecentEmails = emails;
            LastError = error;
            UnreadCountChanged?.Invoke(count);

            if (count >= 0 && prev >= 0 && count > prev)
                NewEmailsArrived?.Invoke(count - prev);

            if (count >= 0 && !_eventsSubscribed)
                await Task.Run(SubscribeInboxEvents).ConfigureAwait(false);
        }
        finally
        {
            _refreshLock.Release();
        }
    }

    private void SubscribeInboxEvents()
    {
        try
        {
            dynamic? outlook = TryGetRunningOutlook();
            if (outlook is null) return;

            dynamic ns = outlook.GetNamespace("MAPI");
            dynamic stores = ns.Stores;
            int storeCount = (int)stores.Count;

            Action<object> handler = _item => { _ = RefreshAsync(); };

            void WatchInbox(dynamic inbox)
            {
                dynamic items = inbox.Items;
                _watchedItems.Add(items);
                ComEventsHelper.Combine(items, ItemsEventsIid, DispidItemAdd,    handler);
                ComEventsHelper.Combine(items, ItemsEventsIid, DispidItemChange, handler);
            }

            if (storeCount == 0)
            {
                WatchInbox(ns.GetDefaultFolder(6));
            }
            else
            {
                for (int i = 1; i <= storeCount; i++)
                {
                    try { WatchInbox(stores[i].GetDefaultFolder(6)); } catch { }
                }
            }

            _eventsSubscribed = true;
        }
        catch { }
    }

    private static (int count, List<EmailInfo> emails, string? error) QueryOutlook()
    {
        try
        {
            dynamic? outlook = TryGetRunningOutlook();

            if (outlook is null)
            {
                var t = Type.GetTypeFromProgID("Outlook.Application");
                if (t is null) return (-1, [], "Outlook n'est pas installé (ProgID introuvable)");
                outlook = Activator.CreateInstance(t)!;
                try
                {
                    dynamic ns0 = outlook.GetNamespace("MAPI");
                    ns0.Logon(Type.Missing, Type.Missing, false, true);
                }
                catch { }
            }

            dynamic ns = outlook.GetNamespace("MAPI");

            int totalUnread = 0;
            var emails = new List<EmailInfo>();
            var errors = new List<string>();

            dynamic stores = ns.Stores;
            int storeCount = (int)stores.Count;

            if (storeCount == 0)
            {
                dynamic inbox = ns.GetDefaultFolder(6);
                totalUnread += CountAndCollect(inbox, emails, errors, "Boîte par défaut");
            }
            else
            {
                for (int i = 1; i <= storeCount; i++)
                {
                    string storeName = $"Boîte {i}";
                    try
                    {
                        dynamic store = stores[i];
                        try { storeName = (string)store.DisplayName; } catch { }

                        dynamic inbox;
                        try { inbox = store.GetDefaultFolder(6); }
                        catch { continue; }

                        totalUnread += CountAndCollect(inbox, emails, errors, storeName);
                    }
                    catch (Exception ex)
                    {
                        errors.Add($"{storeName}: {ex.GetType().Name}");
                    }
                }
            }

            emails.Sort((a, b) => b.Received.CompareTo(a.Received));
            if (emails.Count > 25) emails = emails.Take(25).ToList();

            string? errorMsg = errors.Count > 0 ? string.Join(" | ", errors) : null;
            return (totalUnread, emails, errorMsg);
        }
        catch (Exception ex) when (
            ex is COMException
            || ex is InvalidComObjectException
            || ex is TypeLoadException)
        {
            return (-1, [], $"{ex.GetType().Name}: {ex.Message}");
        }
    }

    // UnReadItemCount pour le comptage (non bloqué par l'OMG).
    // Restrict uniquement pour la liste d'affichage.
    private static int CountAndCollect(dynamic inbox, List<EmailInfo> emails, List<string> errors, string storeName)
    {
        int unread = 0;
        try
        {
            unread = (int)inbox.UnReadItemCount;
        }
        catch (Exception ex)
        {
            errors.Add($"{storeName} (comptage): {ex.GetType().Name}: {ex.Message}");
            return 0;
        }

        if (emails.Count < 25)
        {
            try
            {
                dynamic items = inbox.Items;
                items.Sort("[ReceivedTime]", true);
                foreach (dynamic mail in items)
                {
                    if (emails.Count >= 25) break;
                    try
                    {
                        string entryId     = SafeGet(() => (string)mail.EntryID,              "");
                        if (entryId.Length == 0) continue;

                        string subject     = NonEmpty(SafeGet(() => (string?)mail.Subject,     null), "(Aucun objet)");
                        string senderName  = GetSenderName(mail);
                        string senderEmail = SafeGet(() => (string?)mail.SenderEmailAddress, null) ?? "";
                        DateTime received  = SafeGet(() => (DateTime)mail.ReceivedTime, DateTime.MinValue);
                        bool isUnread      = SafeGet(() => (bool)mail.UnRead,           false);

                        emails.Add(new EmailInfo
                        {
                            EntryId     = entryId,
                            Subject     = subject,
                            SenderName  = senderName,
                            SenderEmail = senderEmail,
                            Received    = received,
                            IsUnread    = isUnread,
                        });
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                errors.Add($"{storeName} (liste): {ex.GetType().Name}: {ex.Message}");
            }
        }

        return unread;
    }


    private static string GetOwaUrl(dynamic mail)
    {
        string[] daslProps =
        [
            "http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/OWAUrl",
            "http://schemas.microsoft.com/mapi/string/{4CDA5F33-7E4F-4B87-8B40-BC35AEF3428A}/OWAUrl",
        ];
        try
        {
            dynamic accessor = mail.PropertyAccessor;
            foreach (var prop in daslProps)
            {
                string? url = SafeGet(() => (string?)accessor.GetProperty(prop), null);
                if (!string.IsNullOrEmpty(url)) return url;
            }
        }
        catch { }
        return "";
    }

    private static T SafeGet<T>(Func<T> getter, T fallback)
    {
        try { return getter(); }
        catch { return fallback; }
    }

    private static string GetSenderName(dynamic mail)
    {
        // Try multiple properties that might contain sender information
        string[] possibleNames = [
            SafeGet(() => (string?)mail.SenderName, null),
            SafeGet(() => (string?)mail.From, null),
            SafeGet(() => mail.Sender?.Name, null),
            SafeGet(() => (string?)mail.SentOnBehalfOfName, null),
            SafeGet(() => (string?)mail.ReplyRecipientNames, null),
        ];

        foreach (var name in possibleNames)
        {
            if (!string.IsNullOrWhiteSpace(name))
                return name.Trim();
        }

        // Try to extract sender from email address if available
        string senderEmail = SafeGet(() => (string?)mail.SenderEmailAddress, null) ?? "";
        if (!string.IsNullOrWhiteSpace(senderEmail))
        {
            // Extract name from email address (before @)
            int atIndex = senderEmail.IndexOf('@');
            if (atIndex > 0)
            {
                string possibleName = senderEmail.Substring(0, atIndex);
                // Clean up common prefixes/suffixes
                possibleName = possibleName.Replace('.', ' ').Replace('_', ' ').Replace('-', ' ');
                // Capitalize first letter of each word
                possibleName = CapitalizeWords(possibleName);
                if (possibleName.Length > 0)
                    return possibleName;
            }
            // If we can't extract a name, at least show the domain
            int dotIndex = senderEmail.LastIndexOf('.');
            if (dotIndex > 0 && dotIndex < senderEmail.Length - 1)
            {
                return senderEmail.Substring(dotIndex + 1).ToUpper();
            }
        }

        // Try other properties that might give us a clue about the sender
        string[] otherClues = [
            SafeGet(() => (string?)mail.ConversationTopic, null),
            SafeGet(() => (string?)mail.ConversationIndex, null),
        ];

        foreach (var clue in otherClues)
        {
            if (!string.IsNullOrWhiteSpace(clue))
            {
                // If it's a conversation topic, try to extract a name from it
                if (clue.Contains(" - ") || clue.Contains(": "))
                {
                    var parts = clue.Split(new[] { " - ", ": " }, StringSplitOptions.None);
                    if (parts.Length > 1 && parts[0].Length > 0)
                    {
                        return parts[0].Trim();
                    }
                }
            }
        }

        // Last resort: try to get info from recipients (might indicate internal sender)
        try
        {
            dynamic recipients = mail.Recipients;
            if (recipients != null && recipients.Count > 0)
            {
                // Check if this is an internal email by looking at recipient domains
                for (int i = 1; i <= Math.Min(recipients.Count, 3); i++)
                {
                    try
                    {
                        dynamic recipient = recipients[i];
                        string recipientAddress = SafeGet(() => (string?)recipient.Address, null);
                        if (!string.IsNullOrWhiteSpace(recipientAddress) && recipientAddress.Contains("@"))
                        {
                            // If recipient is internal, sender might be internal too
                            if (IsInternalDomain(recipientAddress))
                            {
                                return "Expéditeur interne";
                            }
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        return "Expéditeur inconnu";
    }

    private static string CapitalizeWords(string input)
    {
        if (string.IsNullOrEmpty(input)) return input;

        var words = input.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < words.Length; i++)
        {
            if (words[i].Length > 0)
            {
                words[i] = char.ToUpper(words[i][0]) + words[i].Substring(1).ToLower();
            }
        }
        return string.Join(" ", words);
    }

    private static bool IsInternalDomain(string email)
    {
        if (string.IsNullOrEmpty(email)) return false;

        int atIndex = email.IndexOf('@');
        if (atIndex <= 0) return false;

        string domain = email.Substring(atIndex + 1).ToLower();
        // Common internal domains - you might want to customize this
        string[] internalDomains = ["company.com", "internal.local", "exchange.local"];
        return internalDomains.Any(d => domain.Contains(d));
    }

    private static string NonEmpty(string? value, string fallback)
        => string.IsNullOrWhiteSpace(value) ? fallback : value.Trim();

    private static string TruncateBody(string? body)
    {
        if (string.IsNullOrEmpty(body)) return "";
        var clean = body.Replace("\r\n", " ").Replace('\n', ' ').Trim();
        return clean.Length > 120 ? clean[..117] + "…" : clean;
    }

    private static readonly Guid OutlookClsid = new("0006F03A-0000-0000-C000-000000000046");

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(ref Guid rclsid, nint pvReserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    private static dynamic? TryGetRunningOutlook()
    {
        var clsid = OutlookClsid;
        return GetActiveObject(ref clsid, 0, out var obj) == 0 ? obj : null;
    }

    public OutlookService()
    {
        _timer = new System.Timers.Timer(TimeSpan.FromMinutes(2).TotalMilliseconds);
        _timer.Elapsed += (_, _) => _ = RefreshAsync();
        _timer.AutoReset = true;
        _timer.Start();
    }

    public void Dispose()
    {
        _disposed = true;
        _timer.Dispose();
        _refreshLock.Dispose();
        _watchedItems.Clear();
    }
}

public sealed record EmailInfo
{
    public string EntryId     { get; init; } = "";
    public string Subject     { get; init; } = "";
    public string SenderName  { get; init; } = "";
    public string SenderEmail { get; init; } = "";
    public DateTime Received  { get; init; }
    public string Preview     { get; init; } = "";
    public bool   IsUnread    { get; init; }
    public string OwaUrl      { get; init; } = "";
}
