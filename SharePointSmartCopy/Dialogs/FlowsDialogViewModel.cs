using System.Collections.ObjectModel;
using CommunityToolkit.Mvvm.ComponentModel;
using SharePointSmartCopy.Localization;
using SharePointSmartCopy.Services;
using SharePointSmartCopy.Workflows;

namespace SharePointSmartCopy.Dialogs;

// One flow in the live picker on the Packages step.
public sealed partial class LiveFlowRow : ObservableObject
{
    public override string ToString() => DisplayName;
    public string Name { get; init; } = string.Empty;          // the flow's id
    public string DisplayName { get; init; } = string.Empty;
    public string State { get; init; } = string.Empty;
    [ObservableProperty] private bool _isSelected;
    // Set once this flow has been created in a target environment, so pressing Write again (after another flow failed)
    // does not create it a second time there.
    public string? CreatedIn { get; set; }
    public string? CreatedId { get; set; }
}

// A short message with a level (Ready / Look / Error / Info), shown as a status chip.
public partial class StatusMessage : ObservableObject
{
    [ObservableProperty] private string _text = string.Empty;
    [ObservableProperty] private string _statusLevel = "Info";
}

// One numbered line of "What to do next" on the report step.
public sealed record NextStepItem(string Number, string Text);

// One line of the report's package table.
public sealed class PackageResultRow
{
    public string Package { get; init; } = string.Empty;
    public int Flows { get; init; }
    public int Replacements { get; init; }
    public int StillSource { get; init; }
    public string StatusText { get; init; } = string.Empty;
}

// State for the six steps. The dialog's code-behind does the work and sets these; the XAML binds to them.
//
// Where text goes (so the same message is never shown three times):
//   banners   = a condition that needs the user, at most one amber banner per step;
//   chips     = the state of one item (a list, a site, a package...);
//   activity  = the diary of what the tool did, one line, expandable;
//   footer    = what is happening right now, cleared when it finishes.
public partial class FlowsDialogViewModel : ObservableObject
{
    public FlowsDialogViewModel()
    {
        PackageRows.CollectionChanged += (_, _) => OnPropertyChanged(nameof(HasPackages));
        ReviewItems.CollectionChanged += (_, _) => OnPropertyChanged(nameof(HasReviewItems));
        LiveFlows.CollectionChanged += (_, _) => RaiseLiveSelectionChanged();
        TargetConn.PropertyChanged += (_, e) =>
        {
            if (e.PropertyName == nameof(SideConnection.State)) { OnPropertyChanged(nameof(ShowSignInTargetFirst)); OnPropertyChanged(nameof(ShowChangeTarget)); OnPropertyChanged(nameof(ShowLoadTarget)); OnPropertyChanged(nameof(CanNext)); }
        };
        SourceConn.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(SideConnection.State)) RaiseSourceCard(); };
        SourceEnvironments.CollectionChanged += (_, _) => OnPropertyChanged(nameof(ShowLoadSource));
        TargetEnvironments.CollectionChanged += (_, _) => OnPropertyChanged(nameof(ShowLoadTarget));
        MatchSummary.PropertyChanged += (_, _) => OnPropertyChanged(nameof(HasMatchSummary));
    }

    public ObservableCollection<PackageResultRow> PackageResults { get; } = [];
    public ObservableCollection<PackageRow> PackageRows { get; } = [];
    public ObservableCollection<ChecklistItem> Checklist { get; } = [];
    public ObservableCollection<ReviewItem> ReviewItems { get; } = [];
    public ObservableCollection<NextStepItem> NextSteps { get; } = [];
    public SideConnection SourceConn { get; } = new();
    public SideConnection TargetConn { get; } = new();
    public StatusMessage MatchSummary { get; } = new();

    [ObservableProperty, NotifyPropertyChangedFor(nameof(ShowBack), nameof(ShowNext), nameof(ShowStartOver), nameof(NextButtonText), nameof(CanNext), nameof(ShowSubtitle))]
    private int _currentStep;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanNext), nameof(CanPickLive))] private bool _isBusy;

    // Live copy needs the Power Automate permissions on the app registration; when Entra says they are not there the live
    // option is grayed out (with the reason as its tooltip) and the dialog opens on the package (zip) source instead.
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanPickLive))] private bool _liveAvailable = true;
    [ObservableProperty] private string _liveBlockedTip = string.Empty;
    public bool CanPickLive => LiveAvailable && !IsBusy;
    [ObservableProperty] private string _statusText = string.Empty;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasNotes))] private string _notesText = string.Empty;
    public bool HasNotes => NotesText.Length > 0;

    // The "What happens here" text of the current step is open. Closes whenever the step changes.
    [ObservableProperty] private bool _helpOpen;
    // The header subtitle is only needed on the first step.
    public bool ShowSubtitle => CurrentStep == 0;

    public void AddNote(string line)
    {
        if (string.IsNullOrWhiteSpace(line)) return;
        var existing = NotesText.Split('\n');
        if (!existing.Contains(line)) NotesText = NotesText.Length == 0 ? line : NotesText + "\n" + line;
    }

    public void ClearNotes() => NotesText = string.Empty;

    // ── Activity strip: the whole log, and the latest line shown while the strip is closed ──
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasActivity))] private string _activityText = string.Empty;
    [ObservableProperty] private string _activityLatest = string.Empty;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(ActivityChevron))] private bool _isActivityOpen;
    public bool HasActivity => ActivityText.Length > 0;
    // Up while closed (opens upward), down while open.
    public string ActivityChevron => IsActivityOpen ? "" : "";
    private readonly Queue<string> _activityLines = new();

    // `important` (a failure, a cancellation) opens the strip so it cannot be missed.
    public void AddActivity(string line, bool important = false)
    {
        if (string.IsNullOrWhiteSpace(line)) return;
        var stamped = $"{DateTime.Now:HH:mm:ss}  {line.Trim()}";
        _activityLines.Enqueue(stamped);
        while (_activityLines.Count > 300) _activityLines.Dequeue();
        ActivityText = string.Join("\n", _activityLines);
        ActivityLatest = stamped;
        if (important) IsActivityOpen = true;
    }

    public void ClearActivity()
    {
        _activityLines.Clear();
        ActivityText = string.Empty;
        ActivityLatest = string.Empty;
    }

    // ── Forms & email step ──
    // Result of loading the target account's forms, and why the email domains were prefilled.
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasTargetFormsText))] private string _targetFormsText = string.Empty;
    public bool HasTargetFormsText => TargetFormsText.Length > 0;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasDomainNote))] private string _domainNote = string.Empty;
    public bool HasDomainNote => DomainNote.Length > 0;
    // "N addresses are covered by the domain move and hidden from the list above."
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasDomainCover))] private string _domainCoverText = string.Empty;
    public bool HasDomainCover => DomainCoverText.Length > 0;
    // Something on this step was filled in automatically from the sign-ins (so the "clear" link shows).
    [ObservableProperty] private bool _hasAutofill;

    // ── Write step ──
    // One row per package with an editable "Save as" name.
    public ObservableCollection<OutputNameRow> OutputNames { get; } = [];
    // ── Sites step ──
    // Which side is signing in right now ("source", "target" or ""), so that side's button shows Cancel instead.
    [ObservableProperty, NotifyPropertyChangedFor(nameof(ShowSignInSource), nameof(ShowCancelSource), nameof(ShowSignInTarget),
        nameof(ShowCancelTarget), nameof(IsConnecting), nameof(ShowSignInTargetFirst), nameof(ShowChangeTarget), nameof(ShowSignInSingle), nameof(ShowSignInSourceCard), nameof(ShowSwitchSource), nameof(ShowLoadSource), nameof(ShowLoadTarget))] private string _connectingSide = string.Empty;
    // Single tenant, nobody signed in yet: one "Sign in…" button (there is only one sign-in, shared by source and target).
    public bool ShowSignInSingle => IsSingleTenant && ConnectingSide != "source" && SourceConn.State != "Connected";
    public bool IsConnecting => ConnectingSide.Length > 0;
    // Live copy's cards. "Load environments" is only the retry, for a signed-in side whose list is still empty.
    public bool ShowSignInSourceCard => ConnectingSide != "source" && SourceConn.State != "Connected";
    public bool ShowSwitchSource => ConnectingSide != "source" && SourceConn.State == "Connected";
    public bool ShowLoadSource => ShowSwitchSource && SourceEnvironments.Count == 0;
    public bool ShowLoadTarget => ShowChangeTarget && TargetEnvironments.Count == 0;
    private void RaiseSourceCard()
    {
        OnPropertyChanged(nameof(ShowSignInSingle));
        OnPropertyChanged(nameof(ShowSignInSourceCard));
        OnPropertyChanged(nameof(ShowSwitchSource));
        OnPropertyChanged(nameof(ShowLoadSource));
    }
    public bool ShowSignInSource => IsMultiTenant && ConnectingSide != "source";
    public bool ShowCancelSource => ConnectingSide == "source";
    public bool ShowSignInTarget => IsMultiTenant && ConnectingSide != "target";
    // The target button reads "Sign in to target" until connected, then "Change target" (like the source button).
    public bool ShowSignInTargetFirst => ShowSignInTarget && TargetConn.State != "Connected";
    public bool ShowChangeTarget => ShowSignInTarget && TargetConn.State == "Connected";
    public bool ShowCancelTarget => ConnectingSide == "target";
    [ObservableProperty, NotifyPropertyChangedFor(nameof(IsSingleTenant), nameof(ShowSignInSource), nameof(ShowSignInTarget), nameof(ShowSignInTargetFirst), nameof(ShowChangeTarget), nameof(ShowSignInSingle), nameof(CanNext))] private bool _isMultiTenant;
    public bool IsSingleTenant => !IsMultiTenant;
    // The one warning shown under the connections, chosen by priority.
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasSourceWarning))] private string _sourceWarning = string.Empty;
    public bool HasSourceWarning => SourceWarning.Length > 0;
    // The warning is about packages that already point at the target, so offer to remove them.
    [ObservableProperty] private bool _showRemoveTargetPackages;
    // The manual "new tenant address" box, shown only when the address could not be read from the sign-in.
    [ObservableProperty] private bool _showManualHost;
    // The advanced "read lists from" column of the sites table.
    [ObservableProperty] private bool _showReadFrom;

    // ── Packages step: where the flows come from ──
    // "Live" = pick flows in a source Power Automate environment and create them in a target environment;
    // "Zip" = exported package files (the original workflow, to be deprecated).
    [ObservableProperty, NotifyPropertyChangedFor(nameof(IsLiveSource), nameof(IsZipSource), nameof(CanNext), nameof(NextButtonText))] private string _sourceMode = "Live";
    public bool IsLiveSource => SourceMode == "Live";
    public bool IsZipSource => SourceMode == "Zip";

    public ObservableCollection<FlowEnvironment> SourceEnvironments { get; } = [];
    public ObservableCollection<FlowEnvironment> TargetEnvironments { get; } = [];
    public ObservableCollection<LiveFlowRow> LiveFlows { get; } = [];
    [ObservableProperty] private FlowEnvironment? _sourceEnv;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanNext))] private FlowEnvironment? _targetEnv;
    // Write step, target environment with Dataverse: the solution the copies are created in ("My flows" = none).
    public ObservableCollection<FlowSolution> TargetSolutions { get; } = [];
    [ObservableProperty] private FlowSolution? _targetSolution;
    [ObservableProperty] private bool _hasTargetSolutions;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasSolutionsNote))] private string _solutionsNote = string.Empty;
    public bool HasSolutionsNote => SolutionsNote.Length > 0;
    // Shown under the pickers: loading, how many flows, or why nothing is listed.
    [ObservableProperty] private string _liveStatusText = string.Empty;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasLiveEnvironments))] private bool _liveEnvironmentsLoaded;
    public bool HasLiveEnvironments => LiveEnvironmentsLoaded;
    public bool HasLiveFlows => LiveFlows.Count > 0;
    public int LiveSelectedCount => LiveFlows.Count(f => f.IsSelected);
    // Bind each flow's connections to the signed-in user's existing connections in the target (otherwise they are created
    // unbound and the user fixes them in Power Automate).
    [ObservableProperty] private bool _bindConnections = true;
    // Turn the created flows on (they are created Stopped). Only a flow whose connections were all bound can be turned on.
    [ObservableProperty] private bool _turnOnCopiedFlows;

    public void RaiseLiveSelectionChanged()
    {
        OnPropertyChanged(nameof(LiveSelectedCount));
        OnPropertyChanged(nameof(HasLiveFlows));
        OnPropertyChanged(nameof(CanNext));
    }

    // ── Packages step ──
    public bool HasPackages => PackageRows.Count > 0;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanNext))] private bool _hasScan;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanNext))] private int _flowCount;
    [ObservableProperty] private string _scanSummaryText = string.Empty;
    [ObservableProperty] private string _resourcesHeaderText = string.Empty;
    // Shown when an added package is one this tool already wrote.
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasPackageWarning))] private string _packageWarning = string.Empty;
    public bool HasPackageWarning => PackageWarning.Length > 0;

    // ── Lists step ──
    public bool HasMatchSummary => MatchSummary.Text.Length > 0;
    // True once the lists have been matched and their cards are shown.
    [ObservableProperty] private bool _hasCards;

    // ── Sites / Forms bookkeeping ──
    [ObservableProperty, NotifyPropertyChangedFor(nameof(NoSites))] private bool _hasSites;
    public bool NoSites => HasScan && !HasSites;
    [ObservableProperty, NotifyPropertyChangedFor(nameof(NoForms))] private bool _hasForms;
    public bool NoForms => HasScan && !HasForms;
    [ObservableProperty] private bool _hasValues;

    // ── Write / Report ──
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanNext))] private string _outputPath = string.Empty;
    [ObservableProperty] private string _outcome = "Success";
    [ObservableProperty] private string _resultHeadline = string.Empty;
    [ObservableProperty] private string _resultSubline = string.Empty;
    [ObservableProperty] private string _durationLabel = string.Empty;
    [ObservableProperty] private int _packagesWritten;
    [ObservableProperty] private int _replacements;
    [ObservableProperty] private int _reviewCount;
    public bool HasReviewItems => ReviewItems.Count > 0;

    public bool ShowBack => CurrentStep is >= 1 and <= 5;
    public bool ShowNext => CurrentStep <= 4;
    public bool ShowStartOver => CurrentStep == 5;
    // The last step writes packages (zip) or creates the flows in the target (live): the button says which.
    public string NextButtonText => CurrentStep == 4 ? Loc.T(IsLiveSource ? "Flows_Live_CopyButton" : "Flows_WriteButton") : Loc.T("Ui_Next");
    // Why Next is off on a step that checks the flows will work (empty = nothing in the way).
    [ObservableProperty, NotifyPropertyChangedFor(nameof(CanNext), nameof(HasBlockReason))] private string _blockReason = string.Empty;
    public bool HasBlockReason => BlockReason.Length > 0;

    public bool CanNext => !IsBusy && CurrentStep switch
    {
        // Live: flows ticked and a target chosen (the scan runs when Next is pressed). Zip: the packages were scanned.
        0 => IsLiveSource ? LiveSelectedCount > 0 && TargetEnv is not null
                          : HasScan && FlowCount > 0 && BlockReason.Length == 0,
        4 => OutputPath.Trim().Length > 0,
        1 or 2 or 3 => BlockReason.Length == 0,   // the steps that check the flows will work before going on
        _ => false,
    };

    partial void OnCurrentStepChanged(int value)
    {
        HelpOpen = false;
        OnPropertyChanged(nameof(CanNext));
    }

    partial void OnHasScanChanged(bool value) { OnPropertyChanged(nameof(NoSites)); OnPropertyChanged(nameof(NoForms)); }

    // Fills the report step. The review items are what the tool could not settle by itself, each with the step that can fix it.
    public void Finish(int packages, int replacements, IReadOnlyList<ReviewItem> review, TimeSpan elapsed, string outDir, bool live = false)
    {
        var p = live ? "Flows_Live_" : "Flows_";   // live copies create flows instead of writing packages
        PackagesWritten = packages;
        Replacements = replacements;
        ReviewItems.Clear();
        foreach (var r in review) ReviewItems.Add(r);
        ReviewCount = review.Count;
        DurationLabel = Loc.T("Flows_Took", elapsed.TotalMinutes >= 1
            ? Loc.T("Common_DurMinSec", (int)elapsed.TotalMinutes, elapsed.Seconds)
            : Loc.T("Common_DurSec", Math.Max(1, (int)Math.Round(elapsed.TotalSeconds))));

        if (review.Count == 0)
        {
            Outcome = "Success";
            ResultHeadline = Loc.T(p + "ResultSuccess", packages);
            ResultSubline = Loc.T(p + "ResultSuccessSub", outDir);
        }
        else
        {
            Outcome = "Partial";
            ResultHeadline = Loc.T(p + "ResultReview", packages);
            ResultSubline = Loc.T(p + "ResultReviewSub", outDir);
        }

        NextSteps.Clear();
        for (var i = 1; i <= (live ? 3 : 4); i++) NextSteps.Add(new NextStepItem(i.ToString(), Loc.T(p + "NextStep" + i)));
        CurrentStep = 5;
    }

    public void Reset()
    {
        CurrentStep = 0;
        LiveFlows.Clear(); RaiseLiveSelectionChanged(); LiveStatusText = string.Empty;
        PackageRows.Clear(); HasScan = false; FlowCount = 0; ScanSummaryText = string.Empty; ResourcesHeaderText = string.Empty;
        HasSites = false; HasCards = false; HasForms = false; HasValues = false; HasAutofill = false;
        MatchSummary.Text = string.Empty;
        TargetFormsText = string.Empty; DomainNote = string.Empty;
        ShowManualHost = false; ShowReadFrom = false; SourceWarning = string.Empty;
        Checklist.Clear(); ReviewItems.Clear(); NextSteps.Clear();
        PackageResults.Clear();
        ClearNotes();
        ClearActivity();
        IsActivityOpen = false;
    }
}

public partial class SiteRow : ObservableObject
{
    // The address found in the flows: what gets replaced, so it cannot be edited.
    public string Source { get; init; } = string.Empty;
    // Where the tool reads this site's lists from on the source. The same address by default; change it when the flow's
    // address is old or renamed.
    [ObservableProperty] private string _readFrom = string.Empty;
    // True once the user typed a "read from" address (so the automatic fill never overwrites it).
    public bool ReadFromEdited { get; private set; }
    private bool _autoRead;

    // The automatic fill (or the default, the flow's own address) setting the address: not a user edit.
    public void SetReadFromAuto(string value)
    {
        _autoRead = true;
        try { ReadFrom = value; }
        finally { _autoRead = false; }
    }

    partial void OnReadFromChanged(string value)
    {
        if (!_autoRead) ReadFromEdited = true;
    }

    [ObservableProperty, NotifyPropertyChangedFor(nameof(Effect), nameof(StatusLevel))] private string _target = string.Empty;

    // What the Write step will do with this site, so an empty cell is never a surprise.
    public string Effect => string.IsNullOrWhiteSpace(Target) ? Loc.T("Flows_SiteEffectUnchanged") : Loc.T("Flows_SiteEffectMapped");
    public string StatusLevel => string.IsNullOrWhiteSpace(Target) ? "Look" : "Ready";
}

// A form in the target account that a flow's form can be pointed at.
public sealed record TargetFormOption(string Id, string Title);

// One form used by the flows. The new form is chosen from the target account's forms (Picked) or typed/pasted as an ID or
// edit-page link (NewId); the two stay in step: picking a form fills NewId, and a typed ID that matches a listed form
// selects it.
public partial class FormMapRow : ObservableObject
{
    private bool _syncing;

    // Set before NewId, so the first sync has the list to look in. Shared by every row; filled when the target forms load.
    public ObservableCollection<TargetFormOption> Options { get; init; } = [];
    public string SourceId { get; init; } = string.Empty;
    // The source form's title: from the Forms copy tool's record, or read from Microsoft Forms with "Load form names". Empty
    // until known (the flow itself only holds the ID).
    [ObservableProperty, NotifyPropertyChangedFor(nameof(DisplayTitle))] private string _sourceTitle = string.Empty;
    public string DisplayTitle => SourceTitle.Length > 0 ? SourceTitle : Loc.T("Flows_FormTitleUnknown");
    // Forms IDs start with the same tenant and owner characters, so the END is what tells two forms apart.
    public string ShortId => SourceId.Length > 22 ? SourceId[..6] + "…" + SourceId[^12..] : SourceId;
    [ObservableProperty] private string _newId = string.Empty;
    // The saved Forms-copy entry for the target account this ID came from (null when none), and the ID the tool filled in
    // from it. NewId is only replaced by a later lookup while it is still empty or still equals AutoFilledId, so nothing
    // the user typed or picked is ever overwritten.
    public SharePointSmartCopy.Forms.FormsMapEntry? FromCopy { get; set; }
    public string AutoFilledId { get; set; } = string.Empty;
    [ObservableProperty] private TargetFormOption? _picked;
    // Where the ID came from, or why it looks wrong (wrong tenant, not an ID), and how serious that is (Ready / Look).
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasNote))] private string _note = string.Empty;
    [ObservableProperty] private string _statusLevel = "Info";
    public bool HasNote => Note.Length > 0;

    partial void OnPickedChanged(TargetFormOption? value)
    {
        if (_syncing || value is null) return;
        _syncing = true;
        try { NewId = value.Id; }
        finally { _syncing = false; }
    }

    partial void OnNewIdChanged(string value)
    {
        if (_syncing) return;
        RefreshPicked();
    }

    // Selects the listed form whose ID equals the typed ID or link, or nothing.
    public void RefreshPicked()
    {
        var id = FlowIdParser.ParseFormId(NewId);
        var match = id is null ? null : Options.FirstOrDefault(o => o.Id.Length > 0 && o.Id == id);
        _syncing = true;
        try { Picked = match; }
        finally { _syncing = false; }
    }
}

// A value in the flows that can be mapped by typing its replacement: an email address, the tenant ID or a library path.
public partial class ValueMapRow : ObservableObject
{
    public string Category { get; init; } = string.Empty;   // Email | Tenant | Path
    public string KindText { get; init; } = string.Empty;
    public string Source { get; init; } = string.Empty;
    [ObservableProperty] private string _target = string.Empty;
    // Set when the tool filled the replacement in for you (from your sign-ins), so it can be checked.
    [ObservableProperty, NotifyPropertyChangedFor(nameof(HasNote))] private string _note = string.Empty;
    public bool HasNote => Note.Length > 0;
    public string StatusLevel => "Ready";

    // Any later edit makes the "filled in for you" note untrue; the autofill sets the note after the target.
    partial void OnTargetChanged(string value) => Note = string.Empty;
}
