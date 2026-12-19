namespace Morph;

/// <summary>
/// Opens the file a WOPI host launched Morph for, and saves it back to the host. It is the root component
/// of the WebAssembly app that an ASP.NET Core application serves with Morph.Wopi: the host posts an access
/// token to the action URL, Morph.Wopi writes the file to open into the editor's page, and this reads it.
///
/// A Word document opened where Morph.Wopi coauthors (<see cref="Coauthor"/>) joins the file's session, and
/// is edited with everyone else in it: the session holds the file's lock and saves it, and the bar shows who
/// else is in. Elsewhere, a Word document opened to edit is locked while it is open, the lock refreshed as
/// WOPI asks, and Save puts it back over itself. A lock that lapsed is taken again; one someone else took is
/// not, and the page saves no more. A file the user may not save, or that someone else has locked, opens
/// read only, as do a workbook and a deck, and a file opened to view. The host's breadcrumb and its Close
/// link go over the editor. Everything goes through Morph.Wopi, which signs it for the host.
///
/// A host the page can reach itself passes its own <see cref="Connection"/> in place of the launch: the file
/// is then the connection's, opened for <see cref="Action"/>, and edited on its own under its lock.
/// </summary>
public partial class MorphWopi : IAsyncDisposable
{
    /// <summary>
    /// The host to open the file from and save it to, in place of the launch Morph.Wopi writes into the page.
    /// A file it opens is never coauthored: it is edited on its own, under the connection's lock.
    /// </summary>
    [Parameter]
    public IWopiConnection? Connection { get; set; }

    /// <summary>
    /// With <see cref="Connection"/>, what the file is opened for: <c>edit</c>, where the user may save it and
    /// it is a Word document, or <c>view</c>. A launch says its own.
    /// </summary>
    [Parameter]
    public string Action { get; set; } = "edit";

    /// <summary>
    /// Whether an unexpected failure offers a pre-filled GitHub issue link against the Morph repository.
    /// </summary>
    [Parameter]
    public bool ShowIssueLink { get; set; } = true;

    /// <summary>Extra CSS classes for the root element, alongside the <c>wopi</c> class.</summary>
    [Parameter]
    public string? Class { get; set; }

    /// <summary>Any other attribute, splatted onto the root element.</summary>
    [Parameter(CaptureUnmatchedValues = true)]
    public IReadOnlyDictionary<string, object>? AdditionalAttributes { get; set; }

    [Inject]
    HttpClient Http { get; set; } = null!;

    [Inject]
    MorphInterop Interop { get; set; } = null!;

    [Inject]
    TimeProvider Time { get; set; } = null!;

    const string unreachable = "The host of the file could not be reached.";

    readonly CancelSource lifetime = new();
    IWopiConnection? session;
    Coauthor? coauthor;
    bool coauthorAttached;
    MorphEditor? editorComponent;
    MorphViewer? viewerComponent;
    WopiFileInfo? info;
    byte[]? bytes;
    bool editing;
    bool readOnly;
    string? lockId;
    string? problem;
    string? status;

    // Why the lock is someone else's, once the host says it is. From then on the page neither keeps it nor takes
    // it again, even once they let it go: they may have saved over what the page opened by then.
    string? lost;

    // The paragraph open for typing holds typing the file does not have yet (MorphViewer.OnTypingChanged).
    bool typing;

    // The connection the page's leaving beacon names, coauthoring.
    string? leaveUrl;

    // The bar's status: never "Saved" while there is typing that save has not had. The session's state
    // says "Saved" until a handed-in edit reaches it, and a paragraph is handed in only when the reader
    // leaves it, pauses or saves, so its keystrokes would otherwise sit under a "Saved" they are not in.
    string? ShownStatus
    {
        get
        {
            if (typing && status == "Saved")
            {
                return null;
            }

            return status;
        }
    }

    EventCallback<byte[]> SaveCallback
    {
        get
        {
            if (coauthor is {Joined.CanWrite: true})
            {
                return EventCallback.Factory.Create<byte[]>(this, SaveCoauthoredAsync);
            }

            if (lockId is null)
            {
                return default;
            }

            return EventCallback.Factory.Create<byte[]>(this, SaveAsync);
        }
    }

    // The others in the session, for the bar: everyone but this page.
    IEnumerable<CoauthorPresence> Others =>
        coauthor?.State?.Users.Where(_ => _.Connection != coauthor.Joined?.Connection) ?? [];

    protected override async Task OnAfterRenderAsync(bool firstRender)
    {
        if (firstRender)
        {
            await OpenAsync();
            StateHasChanged();
            return;
        }

        // The editor or viewer showing the session's document edits through the session from here on.
        if (coauthor != null &&
            !coauthorAttached &&
            ((MorphViewer?) editorComponent ?? viewerComponent) is { } shown)
        {
            coauthorAttached = true;
            shown.Coauthor(coauthor);
        }
    }

    async Task OpenAsync()
    {
        WopiLaunchInfo? launch = null;
        IWopiConnection opened;
        string action;
        if (Connection is { } given)
        {
            opened = given;
            action = Action;
        }
        else
        {
            launch = WopiLaunchInfo.Parse(await Interop.WopiLaunchAsync());
            if (launch is null)
            {
                problem = "This page opens a file for the place it is kept. Open the file from there.";
                return;
            }

            opened = new WopiSession(Http, launch);
            action = launch.Action;
        }

        session = opened;
        try
        {
            var file = await opened.CheckFileInfoAsync(lifetime.Token);
            info = file;
            var word = ConversionService.Detect(file.BaseFileName)?.Format == InputFormat.Docx;
            editing = action == "edit" &&
                      word;
            // Only Morph.Wopi's launch has a session to join: a connection's file is edited on its own.
            if (word &&
                launch is not null &&
                await JoinAsync(launch) is { } shared)
            {
                bytes = shared;
                return;
            }

            var content = await opened.GetFileAsync(lifetime.Token);
            if (editing)
            {
                await LockAsync(opened, file);
            }

            bytes = content;
        }
        catch (HttpRequestException exception)
        {
            problem = exception.Message;
        }
    }

    // The file's coauthoring session, joined: its document, or null where Morph.Wopi has no sessions and the
    // page edits the file on its own.
    async Task<byte[]?> JoinAsync(WopiLaunchInfo launch)
    {
        var joining = new Coauthor(new(Http, launch), TimeProvider.System);
        var document = await joining.StartAsync(lifetime.Token);
        if (document == null)
        {
            await joining.DisposeAsync();
            return null;
        }

        coauthor = joining;
        coauthor.StateChanged += OnSessionChanged;
        readOnly = !joining.Joined!.CanWrite;
        if (readOnly &&
            editing)
        {
            status = "Read-only";
        }

        // The page leaving leaves the session at once, rather than once its events have stopped a while.
        leaveUrl = joining.LeaveUrl;
        await Interop.UnlockOnLeaveAsync(new(leaveUrl));
        return document;
    }

    void OnSessionChanged()
    {
        if (coauthor?.State is { } state)
        {
            status = state.Problem ?? state.Saved;
        }

        // Joined again under a new connection, as after the session lost the page: the beacon names it.
        if (coauthor is { } joined &&
            joined.LeaveUrl != leaveUrl)
        {
            leaveUrl = joined.LeaveUrl;
            var url = leaveUrl;
            _ = InvokeAsync(() => Interop.UnlockOnLeaveAsync(new(url)));
        }

        _ = InvokeAsync(StateHasChanged);
    }

    // Save, coauthoring: the session saves the document as everyone in it has left it.
    async Task SaveCoauthoredAsync(byte[] _)
    {
        status = "Saving…";
        StateHasChanged();
        if (await coauthor!.SaveAsync() is { } problem)
        {
            status = "Not saved";
            throw new InvalidOperationException(problem);
        }

        status = "Saved";
    }

    // Takes the file's lock, without which it opens read only: the user may not save it, or someone else
    // has it open.
    async Task LockAsync(IWopiConnection opened, WopiFileInfo file)
    {
        if (!file.Editable)
        {
            readOnly = true;
            status = "Read-only";
            return;
        }

        // Kept every third of how long the host keeps it, so it outlasts two refreshes that go unanswered.
        // Checked before the lock is taken, as a lock the page could not keep would be the host's to time out.
        var every = opened.LockLasts / 3;
        if (every <= TimeSpan.Zero)
        {
            throw new InvalidOperationException($"The connection's LockLasts must be positive, not {opened.LockLasts}.");
        }

        var id = Guid.NewGuid().ToString("N");
        var reply = await opened.LockAsync(id, lifetime.Token);
        if (!reply.Succeeded)
        {
            readOnly = true;
            status = $"Read-only: {Problem(reply)}";
            return;
        }

        lockId = id;
        await LeaveAsync(opened, id, lifetime.Token);
        _ = RefreshAsync(opened, id, every, lifetime.Token);
    }

    // What lets the lock go as the page goes away, asked of the host again each time the lock is kept, so
    // what it carries that expires is current.
    async Task LeaveAsync(IWopiConnection opened, string id, Cancel cancel)
    {
        if (await opened.LeaveAsync(id, cancel) is { } leave)
        {
            await Interop.UnlockOnLeaveAsync(leave);
        }
    }

    async Task RefreshAsync(IWopiConnection opened, string id, TimeSpan every, Cancel cancel)
    {
        using var timer = new PeriodicTimer(every, Time);
        try
        {
            while (await timer.WaitForNextTickAsync(cancel))
            {
                try
                {
                    var reply = await opened.RefreshLockAsync(id, cancel);
                    // The lock lapsed, as while the computer slept: take it again.
                    if (reply.Unlocked)
                    {
                        reply = await opened.LockAsync(id, cancel);
                    }

                    if (reply.Succeeded)
                    {
                        await LeaveAsync(opened, id, cancel);
                        if (status == unreachable)
                        {
                            status = null;
                            await InvokeAsync(StateHasChanged);
                        }
                    }
                    else
                    {
                        // Someone else's lock is kept no more, so not taken again once they let it go.
                        var reason = Problem(reply);
                        if (Elsewhere(reply))
                        {
                            lost = reason;
                        }

                        // The page going must not let the lock go. A host without lock ids, as one that locks by
                        // checking the file out, could not tell theirs from this page's.
                        await Interop.ForgetLeaveAsync();
                        status = $"The file's lock is lost: {reason}";
                        await InvokeAsync(StateHasChanged);
                        if (lost != null)
                        {
                            return;
                        }
                    }
                }
                catch (HttpRequestException)
                {
                    // Tried again at the next tick: a lock lasts three of them, and one that lapsed meanwhile
                    // is taken again then.
                    status = unreachable;
                    await InvokeAsync(StateHasChanged);
                }
            }
        }
        catch (OperationCanceledException)
        {
        }
    }

    // A refusal naming a lock: the file is someone else's, where a 409 naming none is a lock that lapsed.
    static bool Elsewhere(WopiReply reply) =>
        reply is
        {
            Status: 409,
            Unlocked: false
        };

    // Puts the file back over itself, under the lock; the editor shows what is thrown.
    async Task SaveAsync(byte[] file)
    {
        if (session is not { } opened ||
            lockId is not { } id)
        {
            return;
        }

        if (lost is { } reason)
        {
            status = "Not saved";
            throw new InvalidOperationException($"The file's lock is lost: {reason}");
        }

        status = "Saving…";
        StateHasChanged();
        WopiReply reply;
        try
        {
            reply = await opened.PutFileAsync(file, id, lifetime.Token);
            if (reply.Unlocked &&
                (await opened.LockAsync(id, lifetime.Token)).Succeeded)
            {
                reply = await opened.PutFileAsync(file, id, lifetime.Token);
            }
        }
        catch (HttpRequestException)
        {
            status = "Not saved";
            throw new InvalidOperationException(WopiSession.Problem(503));
        }

        if (!reply.Succeeded)
        {
            status = "Not saved";
            throw new InvalidOperationException(Problem(reply));
        }

        status = "Saved";
    }

    void OnChanged(byte[] _) =>
        status = null;

    void OnTyping(bool value) =>
        typing = value;

    static string Problem(WopiReply reply)
    {
        if (reply is
            {
                Status: 409,
                Reason: {Length: > 0} reason
            })
        {
            return reason;
        }

        return WopiSession.Problem(reply.Status);
    }

    // The editor's page goes, and the leave request unlocks the file; a prompt for unsaved edits may stop it.
    Task CloseAsync()
    {
        if (info?.CloseUrl is { } url)
        {
            return Interop.NavigateTopAsync(url);
        }

        return Task.CompletedTask;
    }

    /// <summary>Leaves the session, or stops refreshing the lock and unlocks the file.</summary>
    public async ValueTask DisposeAsync()
    {
        await lifetime.CancelAsync();
        if (coauthor is { } joined)
        {
            coauthor = null;
            joined.StateChanged -= OnSessionChanged;
            try
            {
                await Interop.ForgetLeaveAsync();
            }
            catch (Exception exception)
                when (exception is
                          JSException or
                          JSDisconnectedException)
            {
            }

            await joined.DisposeAsync();
        }

        // A lock that is someone else's now is theirs to let go.
        if (session is { } opened &&
            lockId is { } id &&
            lost is null)
        {
            lockId = null;
            try
            {
                await Interop.ForgetLeaveAsync();
                await opened.UnlockAsync(id);
            }
            catch (Exception exception)
                when (exception is
                          HttpRequestException or
                          JSException or
                          JSDisconnectedException)
            {
            }
        }

        lifetime.Dispose();
        GC.SuppressFinalize(this);
    }
}
