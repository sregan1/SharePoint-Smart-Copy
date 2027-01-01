using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using SharePointSmartCopy.Models;
using SharePointSmartCopy.Services;

namespace SharePointSmartCopy.Dialogs;

public partial class SettingsDialog : Window
{
    private readonly AuthService _authService;
    private readonly AuthService? _targetAuthService;
    private readonly AppSettings _original;
    private readonly ObservableCollection<AzureRegistration> _registrations = [];

    public AppSettings Result { get; private set; }

    public SettingsDialog(AppSettings current, AuthService authService, AuthService? targetAuthService = null)
    {
        InitializeComponent();
        _authService = authService;
        // Same instance as authService in single-tenant mode — only sign out a distinct target once.
        _targetAuthService = ReferenceEquals(targetAuthService, authService) ? null : targetAuthService;
        _original    = current;
        Result       = current;

        foreach (var r in current.Registrations)
            _registrations.Add(new AzureRegistration { Name = r.Name, ClientId = r.ClientId, TenantId = r.TenantId, ProtectedClientSecret = r.ProtectedClientSecret, CertificateThumbprint = r.CertificateThumbprint });

        RegistrationList.ItemsSource = _registrations;

        if (_registrations.Count > 0)
        {
            var idx = Math.Clamp(current.ActiveRegistrationIndex, 0, _registrations.Count - 1);
            _sourceReg = _registrations[idx];   // the source registration stays this one however the list is browsed or edited here
            RegistrationList.SelectedIndex = idx;
        }

        ThemeCombo.SelectedIndex = (int)current.Theme; // System=0, Light=1, Dark=2

        // First entry = follow Windows; the rest are the 30 supported languages.
        var langs = new List<Localization.Loc.LanguageInfo> { new("", Localization.Loc.T("Settings_LanguageSystem")) };
        langs.AddRange(Localization.Loc.Languages);
        LanguageCombo.ItemsSource = langs;
        LanguageCombo.SelectedValue = current.Language ?? string.Empty;
        if (LanguageCombo.SelectedIndex < 0) LanguageCombo.SelectedIndex = 0;
        PrefixFilenamesCheckBox.IsChecked = current.PrefixReportFilenamesWithSiteNames;
        RememberSignInCheckBox.IsChecked = current.RememberSignIn;

        KeepRunsBox.Text = current.ReportsToKeep.ToString();
        KeepLogDaysBox.Text = current.LogDaysToKeep.ToString();
        KeepLogFilesBox.Text = current.LogFilesToKeep.ToString();
        // The administrator's folder is shown, and cannot be changed here.
        var folderSet = AdminPolicy.Current.AuditFolder.Length > 0;
        AuditFolderBox.Text = folderSet ? AdminPolicy.Current.AuditFolder : current.AuditFolder;
        AuditFolderBox.IsReadOnly = folderSet;
        AuditBrowseButton.IsEnabled = !folderSet;
        AuditManagedText.Visibility = folderSet ? Visibility.Visible : Visibility.Collapsed;

        // The target registration only matters in multi-tenant mode — don't offer it otherwise.
        TargetRegistrationPanel.Visibility = current.ConnectionMode == ConnectionMode.MultiTenant
            ? Visibility.Visible : Visibility.Collapsed;

        _sameAsSource = new AzureRegistration { Name = Localization.Loc.T("Ui_SameAsSource") };
        var targetIdx = current.TargetRegistrationIndex;
        RefreshTargetRegistrationCombo(targetIdx is { } i && i >= 0 && i < _registrations.Count ? _registrations[i] : null);
    }

    private void AuditBrowse_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.OpenFolderDialog { Title = Localization.Loc.T("Settings_AuditFolder") };
        if (dlg.ShowDialog(this) == true) AuditFolderBox.Text = dlg.FolderName;
    }

    // First entry means "no separate target registration" (the target falls back to the source one).
    private readonly AzureRegistration _sameAsSource;

    private void RefreshTargetRegistrationCombo(AzureRegistration? select)
    {
        select ??= TargetRegistrationCombo.SelectedItem as AzureRegistration;
        TargetRegistrationCombo.ItemsSource = new[] { _sameAsSource }.Concat(_registrations).ToList();
        TargetRegistrationCombo.SelectedItem = select != null && _registrations.Contains(select) ? select : _sameAsSource;
    }

    // Registration names are editable and entries can be added or removed, so rebuild the list on open.
    private void TargetRegistrationCombo_DropDownOpened(object? sender, EventArgs e)
        => RefreshTargetRegistrationCombo(null);

    // The secret box never shows the stored value: a placeholder says one is saved, typing replaces it, clearing removes it.
    private bool _loadingSecret;
    private void ShowSecretState()
    {
        _loadingSecret = true;
        SecretBox.Password = string.Empty;
        SecretSavedHint.Visibility = RegistrationList.SelectedItem is AzureRegistration { HasClientSecret: true } ? Visibility.Visible : Visibility.Collapsed;
        _loadingSecret = false;
    }
    private void SecretBox_PasswordChanged(object sender, RoutedEventArgs e)
    {
        if (_loadingSecret || RegistrationList.SelectedItem is not AzureRegistration reg) return;
        if (SecretBox.Password.Length > 0) reg.SetClientSecret(SecretBox.Password);
        SecretSavedHint.Visibility = reg.HasClientSecret ? Visibility.Visible : Visibility.Collapsed;
    }
    private void ClearSecret_Click(object sender, RoutedEventArgs e)
    {
        if (RegistrationList.SelectedItem is not AzureRegistration reg) return;
        reg.SetClientSecret(null);
        ShowSecretState();
    }

    private void RegistrationList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        ShowSecretState();
        RemoveButton.IsEnabled = RegistrationList.SelectedItem != null;
    }

    private void AddRegistration_Click(object sender, RoutedEventArgs e)
    {
        var reg = new AzureRegistration { Name = Localization.Loc.T("Dlg_AddRegistrationDefaultName") };
        _registrations.Add(reg);
        RegistrationList.SelectedItem = reg;
    }

    private void RemoveRegistration_Click(object sender, RoutedEventArgs e)
    {
        if (RegistrationList.SelectedItem is not AzureRegistration reg) return;
        var idx = _registrations.IndexOf(reg);
        _registrations.Remove(reg);
        if (_registrations.Count > 0)
            RegistrationList.SelectedIndex = Math.Min(idx, _registrations.Count - 1);
    }

    // The registration the home screen has chosen as the source (not the row being edited in the list).
    private AzureRegistration? _sourceReg;

    private void Save_Click(object sender, RoutedEventArgs e)
    {
        if (_registrations.Count == 0)
        {
            RegistrationsTab.IsSelected = true;
            MessageBox.Show(Localization.Loc.T("Dlg_AddAtLeastOneRegistration"), Localization.Loc.T("Dlg_ValidationTitle"),
                MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        // The source registration is the one the home screen chose, found again by reference (a removal or an addition above it
        // shifts its index). Editing a registration here, or just selecting it, must not make it the source: that is picked on the
        // home screen. Only when the chosen one was removed does the selected row take over.
        var activeIdx = _sourceReg != null && _registrations.Contains(_sourceReg)
            ? _registrations.IndexOf(_sourceReg)
            : Math.Max(0, RegistrationList.SelectedIndex);
        var active    = _registrations[activeIdx];

        if (string.IsNullOrWhiteSpace(active.ClientId))
        {
            RegistrationsTab.IsSelected = true;
            RegistrationList.SelectedItem = active;
            MessageBox.Show(Localization.Loc.T("Dlg_ClientIdRequired"), Localization.Loc.T("Dlg_ValidationTitle"),
                MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var kept = new List<int>();
        foreach (var box in new[] { KeepRunsBox, KeepLogDaysBox, KeepLogFilesBox })
        {
            if (int.TryParse(box.Text.Trim(), out var number) && number >= 0) { kept.Add(number); continue; }
            LogsTab.IsSelected = true;
            UpdateLayout();   // the box can take the focus only once its tab is shown
            MessageBox.Show(Localization.Loc.T("Settings_BadNumber"), Localization.Loc.T("Dlg_ValidationTitle"), MessageBoxButton.OK, MessageBoxImage.Warning);
            box.Focus();
            box.SelectAll();
            return;
        }

        var targetReg = TargetRegistrationCombo.SelectedItem as AzureRegistration;
        var targetIdx = targetReg == null || ReferenceEquals(targetReg, _sameAsSource) ? -1 : _registrations.IndexOf(targetReg);

        // Carry every persisted setting over — only registrations and theme are
        // edited here; dropping the rest would silently reset the user's options.
        Result = new AppSettings
        {
            Registrations           = _registrations.ToList(),
            ActiveRegistrationIndex = activeIdx,
            ConnectionMode          = _original.ConnectionMode,
            TargetRegistrationIndex = targetIdx >= 0 ? targetIdx : null,
            IdentityMapping         = _original.IdentityMapping,
            SourceUrl               = _original.SourceUrl,
            TargetUrl               = _original.TargetUrl,
            PreferredCopyMode       = _original.PreferredCopyMode,
            OverwriteFiles          = _original.OverwriteFiles,
            OverwriteMode           = _original.OverwriteMode,
            CopyVersions            = _original.CopyVersions,
            CopyAllVersions         = _original.CopyAllVersions,
            MaxVersions             = _original.MaxVersions,
            MaxParallelCopies       = _original.MaxParallelCopies,
            Scope                   = _original.Scope,
            CopyCustomColumns       = _original.CopyCustomColumns,
            CopyLibraryContent      = _original.CopyLibraryContent,
            RemapPageWebPartUrls    = _original.RemapPageWebPartUrls,
            PreserveMetadata        = _original.PreserveMetadata,
            ReapplyFolderMetadataEveryRun = _original.ReapplyFolderMetadataEveryRun,
            KeepVersionLabels       = _original.KeepVersionLabels,
            AutoFixNames            = _original.AutoFixNames,
            FixLinks                = _original.FixLinks,
            CopySiteGroupMembers    = _original.CopySiteGroupMembers,
            MatchSourcePermissions  = _original.MatchSourcePermissions,
            CopySiteAppearance      = _original.CopySiteAppearance,
            IncrementalChanges      = _original.IncrementalChanges,
            CopyNavigation          = _original.CopyNavigation,
            CopyLookupDependencies  = _original.CopyLookupDependencies,
            CopyTermSets            = _original.CopyTermSets,
            CopyViews = _original.CopyViews,
            CopyListSettings = _original.CopyListSettings,
            CopyContentTypes = _original.CopyContentTypes,
            CopyColumnRules = _original.CopyColumnRules,
            CopyTemplates = _original.CopyTemplates,
            UpdateExistingStructure = _original.UpdateExistingStructure,
            CopySiteDefinitions = _original.CopySiteDefinitions,
            CopySiteSettings = _original.CopySiteSettings,
            CopyPermissions         = _original.CopyPermissions,
            Theme                   = (AppTheme)Math.Max(0, ThemeCombo.SelectedIndex),
            Language                = LanguageCombo.SelectedValue as string ?? string.Empty,
            DeepVerifyOfficeFiles   = _original.DeepVerifyOfficeFiles,
            PrefixReportFilenamesWithSiteNames = PrefixFilenamesCheckBox.IsChecked ?? true,
            RememberSignIn = RememberSignInCheckBox.IsChecked ?? false,
            ReportsToKeep  = kept[0],
            LogDaysToKeep  = kept[1],
            LogFilesToKeep = kept[2],
            AuditFolder    = AdminPolicy.Current.AuditFolder.Length > 0 ? _original.AuditFolder : AuditFolderBox.Text.Trim(),
        };

        Result.Save();
        Result.ApplyRetention();
        // Turning the setting off removes every remembered sign-in; turning it on takes effect with the next sign-in.
        if (_original.RememberSignIn && !Result.RememberSignIn) TokenCacheStore.DeleteAll();
        TokenCacheStore.Enabled = Result.RememberSignIn;
        ThemeManager.Apply(Result.Theme);
        if (!string.Equals(Result.Language, _original.Language ?? string.Empty, StringComparison.OrdinalIgnoreCase))
            MessageBox.Show(Localization.Loc.T("Settings_LanguageRestart"), Title,
                MessageBoxButton.OK, MessageBoxImage.Information);
        DialogResult = true;
        Close();
    }

    private void Cancel_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }

    private void ExportDiagnostics_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Title    = Localization.Loc.T("Ui_ExportDiagnostics"),
            FileName = $"SmartCopy-diagnostics-{DateTime.Now:yyyyMMdd-HHmmss}.zip",
            Filter   = "Zip archive (*.zip)|*.zip",
        };
        if (dlg.ShowDialog(this) != true) return;
        try
        {
            DiagnosticsLog.ExportDiagnostics(dlg.FileName, _original);
            MessageBox.Show(Localization.Loc.T("Dlg_DiagnosticsSaved", dlg.FileName), Title,
                MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(Localization.Loc.T("Dlg_DiagnosticsFailed", ex.Message), Title,
                MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private async void SignOutButton_Click(object sender, RoutedEventArgs e)
    {
        // async void: an unhandled MSAL cache exception here would crash the app.
        try
        {
            await _authService.SignOutAsync();
            if (_targetAuthService != null) await _targetAuthService.SignOutAsync();
            MessageBox.Show(Localization.Loc.T("Dlg_SignedOutBody"),
                Localization.Loc.T("Dlg_SignedOutTitle"), MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show(Localization.Loc.T("Dlg_SignOutFailed", ex.Message), Localization.Loc.T("Dlg_SignOutFailedTitle"),
                MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }
}
