using static WopiHostTests;

// A page's side of coauthoring (Coauthor) over a real session, with an editor that stands in for MorphViewer:
// each edit committed as it is made, others' versions shown when the editor is ready for them, an edit
// refused where someone else has the paragraph open, and edits made while a commit was in flight kept.
public class CoauthorTests
{
    // An editor: its document, what it was told, and whether it is ready for a version from the session.
    sealed class Editor : ICoauthorEditor
    {
        public byte[]? Current { get; set; }

        public bool Ready { get; set; } = true;

        public List<string> Notes { get; } = [];

        public List<byte[]> Accepted { get; } = [];

        public List<byte[]> Saved { get; } = [];

        public CoauthorState? State { get; private set; }

        // An edit made just as a version is shown: the editor's document changes, and the version is not shown.
        public Func<byte[], byte[]>? EditFirst { get; set; }

        public Task<bool> AdoptAsync(byte[] expected, byte[] next)
        {
            if (EditFirst is { } edit)
            {
                EditFirst = null;
                Current = edit(Current!);
                return Task.FromResult(false);
            }

            if (!ReferenceEquals(Current, expected))
            {
                return Task.FromResult(false);
            }

            Current = next;
            return Task.FromResult(true);
        }

        public Task AcceptedAsync(byte[] document)
        {
            Accepted.Add(document);
            return Task.CompletedTask;
        }

        public Task SavedAsync(byte[] document)
        {
            Saved.Add(document);
            return Task.CompletedTask;
        }

        public Task<bool> ReadyAsync() =>
            Task.FromResult(Ready);

        public void Note(string message) =>
            Notes.Add(message);

        public Task PresenceAsync(CoauthorState state, string self)
        {
            State = state;
            return Task.CompletedTask;
        }
    }

    sealed class Page(Coauthor coauthor, Editor editor) : IAsyncDisposable
    {
        public Coauthor Coauthor => coauthor;
        public Editor Editor => editor;

        // Edits the editor's document, and tells coauthoring, as MorphViewer does after every edit.
        public Task EditAsync(Func<byte[], byte[]> edit)
        {
            editor.Current = edit(editor.Current!);
            coauthor.Changed();
            return coauthor.SyncAsync();
        }

        public ValueTask DisposeAsync() =>
            coauthor.DisposeAsync();
    }

    // Fails the session's saves while On, as a host that is down does.
    sealed class Refusal
    {
        public bool On { get; set; }
    }

    sealed class RefusingSaves(Refusal refusal) : DelegatingHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, Cancel cancel)
        {
            if (refusal.On &&
                request.Headers.TryGetValues("X-WOPI-Override", out var values) &&
                values.Contains("PUT"))
            {
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.ServiceUnavailable));
            }

            return base.SendAsync(request, cancel);
        }
    }

    static async Task<Page> JoinAsync(Server server, string user)
    {
        var (_, launch) = await PostAsync(server.Client(), await server.LaunchAsync(user: user));
        var coauthor = new Coauthor(new(server.Client(), launch!), TimeProvider.System);
        var editor = new Editor
        {
            Current = await coauthor.StartAsync()
        };
        coauthor.Attach(editor);
        return new(coauthor, editor);
    }

    // The session's own timers never fire: it autosaves only when asked to save.
    static Task<Server> StartAsync(Refusal? refusal = null) =>
        WopiHostTests.StartAsync(configure: services =>
        {
            services.AddSingleton<TimeProvider>(new FakeTimeProvider(DateTimeOffset.UtcNow));
            if (refusal != null)
            {
                services.AddHttpClient(WopiProxy.ClientName).AddHttpMessageHandler(() => new RefusingSaves(refusal));
            }
        });

    static List<EditParagraph> Editable(byte[] document) =>
        [.. DocumentOutline.Read(document).Paragraphs.Where(_ => _.Part == ReviewPart.Body && _.Units.Any(unit => unit.Editable))];

    // The body's n-th paragraph with text added to, found in the document edited.
    static Func<byte[], byte[]> Typing(int index, string added) =>
        document =>
        {
            var paragraph = Editable(document)[index < 0 ? Editable(document).Count + index : index];
            var first = paragraph.Units.First(_ => _.Editable);
            var content = new NewParagraph([.. paragraph.Units.Select((unit, at) => Item(unit, at, first, added))]);
            using var stamping = ParagraphIds.Stamping();
            return DocumentEditor.Rewrite(document, paragraph.Ordinal, [content], new("Ann", DateTimeOffset.UtcNow, false)).Document;
        };

    static NewItem Item(EditUnit unit, int index, EditUnit first, string added)
    {
        if (!unit.Editable)
        {
            return new(index, null);
        }

        if (ReferenceEquals(unit, first))
        {
            return new(index, unit.Text + added);
        }

        return new(index, unit.Text);
    }

    static string Text(byte[] document) =>
        string.Join('\n', DocumentOutline.Read(document).Paragraphs.Select(_ => string.Concat(_.Units.Select(unit => unit.Text))));

    static async Task Eventually(Func<bool> condition)
    {
        for (var tries = 0; tries < 200 && !condition(); tries++)
        {
            await Task.Delay(50);
        }
    }

    [Test]
    public async Task AnEdit_ReachesTheOtherPage()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");

        await ann.EditAsync(Typing(0, " — Ann"));
        await Eventually(() => Text(bob.Editor.Current!).Contains(" — Ann"));

        await Assert.That(Text(bob.Editor.Current!)).Contains(" — Ann");
        await Assert.That(ann.Editor.Accepted.Last()).IsSameReferenceAs(ann.Editor.Current);
        await Assert.That(bob.Coauthor.Version).IsEqualTo(ann.Coauthor.Version);
    }

    [Test]
    public async Task EditsMadeAtOnce_AreBothShownToBoth()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");
        bob.Editor.Ready = false;

        await ann.EditAsync(Typing(0, " — Ann"));
        await bob.EditAsync(Typing(-1, " — Bob"));
        // The answer to Bob's commit waits until his editor is ready for it.
        bob.Editor.Ready = true;
        await bob.Coauthor.SyncAsync();
        await Eventually(() => Text(ann.Editor.Current!).Contains(" — Bob"));

        await Assert.That(Text(bob.Editor.Current!)).Contains(" — Ann");
        await Assert.That(Text(bob.Editor.Current!)).Contains(" — Bob");
        await Assert.That(Text(ann.Editor.Current!)).IsEqualTo(Text(bob.Editor.Current!));
    }

    // Bob is typing: Ann's edit waits until Bob's editor is ready for it.
    [Test]
    public async Task AVersion_WaitsUntilTheEditorIsReady()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");
        bob.Editor.Ready = false;
        var before = bob.Editor.Current;

        await ann.EditAsync(Typing(0, " — Ann"));
        await Eventually(() => bob.Editor.State?.Version == ann.Coauthor.Version);
        await bob.Coauthor.SyncAsync();
        await Assert.That(bob.Editor.Current).IsSameReferenceAs(before);

        bob.Editor.Ready = true;
        await bob.Coauthor.SyncAsync();
        await Assert.That(Text(bob.Editor.Current!)).Contains(" — Ann");
    }

    [Test]
    public async Task AnEditToAParagraphSomeoneHasOpen_IsTakenBack()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");
        var paragraph = Editable(bob.Editor.Current!)[0];
        var original = ann.Editor.Current;

        var entered = await bob.Coauthor.EnterAsync(paragraph.Id!);
        await ann.EditAsync(Typing(0, " — Ann"));

        await Assert.That(entered.Result).IsEqualTo("granted");
        await Assert.That(ann.Editor.Current).IsSameReferenceAs(original);
        await Assert.That(ann.Editor.Notes.Last()).IsEqualTo("Bob is editing that paragraph, so that edit was not made.");
    }

    // Asking for a paragraph changed since the editor's version shows the change first, then gives it.
    [Test]
    public async Task EnteringAParagraphChangedSince_ShowsTheChangeFirst()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");
        bob.Editor.Ready = false;
        var paragraph = Editable(bob.Editor.Current!)[0];
        await ann.EditAsync(Typing(0, " — Ann"));
        bob.Editor.Ready = true;

        var entered = await bob.Coauthor.EnterAsync(paragraph.Id!);

        await Assert.That(entered.Result).IsEqualTo("granted");
        await Assert.That(Text(bob.Editor.Current!)).Contains(" — Ann");
    }

    // An edit made while the answer to the last commit was on its way is made to the merged version too.
    [Test]
    public async Task AnEditMadeWhileACommitWasAnswered_IsKept()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");
        bob.Editor.Ready = false;
        await ann.EditAsync(Typing(0, " — Ann"));

        bob.Editor.EditFirst = Typing(1, " — Bob again");
        await bob.EditAsync(Typing(-1, " — Bob"));
        bob.Editor.Ready = true;
        await bob.Coauthor.SyncAsync();

        var text = Text(bob.Editor.Current!);
        await Assert.That(text).Contains(" — Ann");
        await Assert.That(text).Contains(" — Bob");
        await Assert.That(text).Contains(" — Bob again");
        await Eventually(() => Text(ann.Editor.Current!).Contains(" — Bob again"));
        await Assert.That(Text(ann.Editor.Current!)).IsEqualTo(text);
    }

    // The session lost the page, as when the server restarted or the page was away longer than the session
    // waits: the page joins again, under a new connection, and the edit it made meanwhile reaches the session.
    [Test]
    public async Task APageTheSessionLost_JoinsAgain_AndItsEditReachesIt()
    {
        await using var server = await StartAsync();
        var (_, launch) = await PostAsync(server.Client(), await server.LaunchAsync(user: "ann"));
        var client = new CoauthorClient(server.Client(), launch!);
        // The page's own clock stands still, so its listener, whose stream the leave closes, does not read
        // again and find the session has lost the page before the edit does: found that way, the page joins
        // again without ever having been offline, and says nothing.
        var coauthor = new Coauthor(client, new FakeTimeProvider(DateTimeOffset.UtcNow));
        var editor = new Editor
        {
            Current = await coauthor.StartAsync()
        };
        coauthor.Attach(editor);
        await using var ann = new Page(coauthor, editor);
        // And its stream is open before it leaves: a first read that reached the session after the leave
        // would find the page lost too.
        await Eventually(() => editor.State != null);
        await Assert.That(editor.State).IsNotNull();
        var first = coauthor.Joined!.Connection;
        await client.LeaveAsync();

        await ann.EditAsync(Typing(0, " — Ann"));
        var stored = "";
        for (var tries = 0; tries < 200 && !stored.Contains(" — Ann"); tries++)
        {
            await Task.Delay(50);
            if (coauthor.Joined!.Connection != first)
            {
                stored = Text((await client.DocumentAsync()).Document);
            }
        }

        await Assert.That(coauthor.Joined!.Connection).IsNotEqualTo(first);
        await Assert.That(stored).Contains(" — Ann");
        await Eventually(() => editor.Notes.Any(_ => _.StartsWith("Connected again")));
        await Assert.That(editor.Notes.Any(_ => _.StartsWith("Connected again"))).IsTrue();
    }

    // The session has the edit as soon as it takes it, but only the host keeps it: until the session saves,
    // the edit is unsaved on the page that made it.
    [Test]
    public async Task AnEdit_IsSaved_OnceTheHostHasIt()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");

        await ann.EditAsync(Typing(0, " — Ann"));
        await Eventually(() => ann.Editor.State?.Version == ann.Coauthor.Version);
        await ann.Coauthor.SyncAsync();
        await Assert.That(ann.Editor.Accepted.Last()).IsSameReferenceAs(ann.Editor.Current);
        await Assert.That(ann.Editor.Saved).IsEmpty();

        await Assert.That(await ann.Coauthor.SaveAsync()).IsNull();
        await Eventually(() => ann.Editor.Saved.Count > 0);

        await Assert.That(ann.Editor.Saved.Single()).IsSameReferenceAs(ann.Editor.Current);
    }

    // Another's edit saved is not this page's to wait for: its own, made before, is saved with it.
    [Test]
    public async Task AnotherPagesEdit_IsSavedWithThisPagesOwn()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        await using var bob = await JoinAsync(server, "bob");

        await ann.EditAsync(Typing(0, " — Ann"));
        // Bob types once Ann's edit is shown to him: this editor's edits are not ordered with the versions
        // shown to it, as MorphViewer's are.
        await Eventually(() => Text(bob.Editor.Current!).Contains(" — Ann"));
        await bob.EditAsync(Typing(-1, " — Bob"));
        await Assert.That(await bob.Coauthor.SaveAsync()).IsNull();
        await Eventually(() => ann.Editor.Saved.Count > 0 && Text(ann.Editor.Current!).Contains(" — Bob"));

        await Assert.That(Text(ann.Editor.Saved.Last())).Contains(" — Ann");
        await Assert.That(ann.Editor.Saved.Last()).IsSameReferenceAs(ann.Editor.Current);
    }

    // The session closed without saving, as when the server stopped while the host was down: the page joins
    // the session opened in its place, which has the file as the host has it, and the edit the old session
    // took and never saved is made again to that, and saved.
    [Test]
    public async Task AnEditTheSessionClosedWithoutSaving_ReachesTheNextSession()
    {
        var refusal = new Refusal();
        await using var server = await StartAsync(refusal);
        var (_, launch) = await PostAsync(server.Client(), await server.LaunchAsync(user: "ann"));
        var client = new CoauthorClient(server.Client(), launch!);
        var coauthor = new Coauthor(client, TimeProvider.System);
        var editor = new Editor
        {
            Current = await coauthor.StartAsync()
        };
        coauthor.Attach(editor);
        await using var ann = new Page(coauthor, editor);
        var first = coauthor.Joined!.Session;
        await ann.EditAsync(Typing(0, " — Ann"));
        await Assert.That(editor.Accepted.Last()).IsSameReferenceAs(editor.Current);

        refusal.On = true;
        await server.App.Services.GetRequiredService<CoauthorSessions>().CloseAllAsync(Cancel.None);
        var stored = "";
        for (var tries = 0; tries < 200 && !stored.Contains(" — Ann"); tries++)
        {
            await Task.Delay(50);
            if (coauthor.Joined!.Session != first)
            {
                stored = Text((await client.DocumentAsync()).Document);
            }
        }

        await Assert.That(coauthor.Joined!.Session)!.IsNotEqualTo(first);
        await Assert.That(stored).Contains(" — Ann");
        await Assert.That(editor.Saved).IsEmpty();

        refusal.On = false;
        await Assert.That(await coauthor.SaveAsync()).IsNull();
        var file = await File.ReadAllBytesAsync(Path.Combine(server.Storage.Root, "Report.docx"));
        await Assert.That(Text(file)).Contains(" — Ann");
        await Eventually(() => editor.Saved.Count > 0);
        await Assert.That(editor.Saved.Last()).IsSameReferenceAs(editor.Current);
    }

    [Test]
    public async Task Save_CommitsThenSaves()
    {
        await using var server = await StartAsync();
        await using var ann = await JoinAsync(server, "ann");
        ann.Editor.Current = Typing(0, " — Ann")(ann.Editor.Current!);

        var problem = await ann.Coauthor.SaveAsync();

        await Assert.That(problem).IsNull();
        var stored = await File.ReadAllBytesAsync(Path.Combine(server.Storage.Root, "Report.docx"));
        await Assert.That(Text(stored)).Contains(" — Ann");
    }
}
