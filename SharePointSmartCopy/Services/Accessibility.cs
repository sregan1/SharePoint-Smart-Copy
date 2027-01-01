using System.Globalization;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;

namespace SharePointSmartCopy.Services;

// Alt+letter for the buttons and choices of every window, and a name for screen readers where a button holds an icon and a text. The letter
// is chosen here, from the text as it is shown, so the translations need no marks and two buttons on one screen never share a letter.
// WPF underlines the letters while Alt is held.
public static class Accessibility
{
    public static void Enable() =>
        EventManager.RegisterClassHandler(typeof(Window), FrameworkElement.LoadedEvent, new RoutedEventHandler((s, _) => Apply((Window)s)));

    private static readonly DependencyProperty DoneProperty = DependencyProperty.RegisterAttached("Done", typeof(bool), typeof(Accessibility));

    private static void Apply(Window window)
    {
        if ((bool)window.GetValue(DoneProperty)) return;
        window.SetValue(DoneProperty, true);
        var found = new List<(ButtonBase Button, string Step)>();
        Collect(window, string.Empty, found);
        // What is on every step (title bar, footer) comes first and keeps its letters; the steps are never shown together, so they can share.
        var everywhere = new HashSet<char>();
        var onStep = new Dictionary<string, HashSet<char>>();
        HashSet<char> Of(string step) => step.Length == 0 ? everywhere : onStep.TryGetValue(step, out var s) ? s : onStep[step] = [];
        // the main button of a step chooses before the others
        var primary = window.TryFindResource("PrimaryBtn");
        bool IsPrimary(ButtonBase b) { for (var s = b.Style; s != null; s = s.BasedOn) if (ReferenceEquals(s, primary)) return true; return false; }
        foreach (var (button, step) in found.OrderBy(f => f.Step.Length > 0).ThenByDescending(f => IsPrimary(f.Button)))
            Mark(button, step, everywhere, Of, c => onStep.Values.Any(s => s.Contains(c)));
    }

    // The logical tree: rows made from a template are not in it, and a letter per row would run out at once.
    private static void Collect(DependencyObject parent, string step, List<(ButtonBase, string)> found)
    {
        foreach (var child in LogicalTreeHelper.GetChildren(parent).OfType<DependencyObject>())
        {
            if (child is ButtonBase button) { found.Add((button, StepOf(button) ?? StepOf(button.Style) ?? step)); continue; }
            if (child is Expander { Header: UIElement header } expander)
                NameFrom(expander, header is Panel p ? p.Children.OfType<TextBlock>().Where(t => !IsIcon(t)).ToList() : header is TextBlock t ? [t] : []);
            Collect(child, StepOf(child) ?? step, found);
        }
    }

    // A panel that is shown on one step only: Visibility="{Binding CurrentStep, ..., ConverterParameter=2}".
    private static string? StepOf(DependencyObject o) =>
        BindingOperations.GetBinding(o, UIElement.VisibilityProperty) is { Path.Path: "CurrentStep", Converter: Converters.EqualToVisibilityConverter, ConverterParameter: { } step }
            ? step.ToString() : null;

    // A button its own style shows on one step only: a trigger on CurrentStep, with other conditions perhaps, that sets Visibility.
    private static string? StepOf(Style? style) => style?.Triggers.OfType<MultiDataTrigger>()
        .Where(t => t.Setters.OfType<Setter>().Any(s => s.Property == UIElement.VisibilityProperty)).Select(StepOf).FirstOrDefault(s => s != null);

    private static string? StepOf(TriggerBase trigger) => trigger switch
    {
        DataTrigger { Binding: Binding { Path.Path: "CurrentStep" } } d => d.Value?.ToString(),
        MultiDataTrigger m => m.Conditions.FirstOrDefault(c => c.Binding is Binding { Path.Path: "CurrentStep" })?.Value?.ToString(),
        _ => null,
    };

    private static void Mark(ButtonBase button, string step, HashSet<char> everywhere, Func<string, HashSet<char>> of, Func<char, bool> onAnyStep)
    {
        var letter = new Letter(everywhere, of(step), onAnyStep);
        if (button.Content is TextBlock alone && !IsIcon(alone))   // the letter needs a place beside the text
        {
            button.Content = null;
            button.Content = new Grid { Children = { alone } };
        }
        if (button.Content is Panel panel)
        {
            var texts = panel.Children.OfType<TextBlock>().Where(t => !IsIcon(t)).ToList();
            if (texts.Count == 0) return;
            NameFrom(button, texts);
            var text = texts[0];
            if (IsCancel(button) || text.Inlines.Count > 1) return;
            foreach (var trigger in text.Style?.Triggers ?? Enumerable.Empty<TriggerBase>())
                foreach (var other in (trigger switch { DataTrigger d => d.Setters, MultiDataTrigger m => m.Setters, _ => [] }).OfType<Setter>())
                    if (other.Property == TextBlock.TextProperty && other.Value is string later) letter.Mark(later, of(StepOf(trigger) ?? step));   // "Start Copy" keeps its letter while "Next" is shown
            // The text itself stays, unseen: its triggers and bindings decide what is shown.
            var shown = new AccessText { VerticalAlignment = text.VerticalAlignment, HorizontalAlignment = text.HorizontalAlignment, Margin = text.Margin, TextWrapping = text.TextWrapping };
            if (text.ReadLocalValue(TextBlock.FontSizeProperty) != DependencyProperty.UnsetValue) shown.FontSize = text.FontSize;
            if (text.ReadLocalValue(TextBlock.FontWeightProperty) != DependencyProperty.UnsetValue) shown.FontWeight = text.FontWeight;
            shown.SetBinding(AccessText.TextProperty, new Binding(nameof(TextBlock.Text)) { Source = text, Converter = letter });
            panel.Children.Insert(panel.Children.IndexOf(text), shown);
            text.Visibility = Visibility.Collapsed;
            return;
        }
        if (IsCancel(button)) return;
        if (button.Content is TextBlock) return;
        if (BindingOperations.GetBinding(button, ContentControl.ContentProperty) is { } bound)
        {
            if (bound is { Converter: null, Source: null, RelativeSource: null, ElementName: null, Path: not null } && bound.StringFormat == null)
                button.SetBinding(ContentControl.ContentProperty, new Binding { Path = bound.Path, Mode = BindingMode.OneWay, Converter = letter });
        }
        else if (button.Content is string { Length: > 1 } words && button.ReadLocalValue(ContentControl.ContentProperty) != DependencyProperty.UnsetValue)
            button.Content = letter.Mark(words);
    }

    private static bool IsCancel(ButtonBase b) => b is Button { IsCancel: true };   // Esc
    private static bool IsIcon(TextBlock t) => t.FontFamily.Source.Contains("Fluent Icons") || t.FontFamily.Source.Contains("MDL2") || (t.Text.Length == 1 && t.Text[0] is >= '\uE000' and <= '\uF8FF');

    private static void NameFrom(FrameworkElement button, List<TextBlock> texts)
    {
        if (texts.Count > 0 && button.ReadLocalValue(AutomationProperties.NameProperty) is not (string { Length: > 0 } or BindingExpressionBase))
        {
            if (texts.Count == 1) { button.SetBinding(AutomationProperties.NameProperty, new Binding(nameof(TextBlock.Text)) { Source = texts[0] }); return; }
            var all = new MultiBinding { Converter = Joined.Instance };
            foreach (var t in texts) all.Bindings.Add(new Binding(nameof(TextBlock.Text)) { Source = t });
            button.SetBinding(AutomationProperties.NameProperty, all);
        }
    }

    private sealed class Joined : IMultiValueConverter
    {
        public static readonly Joined Instance = new();
        public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture) => string.Join(" ", values.OfType<string>().Where(v => v.Length > 0));
        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) => throw new NotSupportedException();
    }

    // Puts "_" before the letter a text can have. Each text a button shows in turn ("Next", "Start Copy") has a letter of its own.
    private sealed class Letter(HashSet<char> everywhere, HashSet<char> onStep, Func<char, bool> onAnyStep) : IValueConverter
    {
        private readonly Dictionary<string, string> _marked = [];

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture) => value is string s ? Mark(s) : value;
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => throw new NotSupportedException();

        public string Mark(string text, HashSet<char>? shownOn = null)
        {
            if (!_marked.TryGetValue(text, out var marked)) _marked[text] = marked = MarkNew(text, shownOn ?? onStep);
            return marked;
        }

        private string MarkNew(string text, HashSet<char> taken)
        {
            bool Take(char c) => !everywhere.Contains(c) && !(taken == everywhere && onAnyStep(c)) && taken.Add(c);
            var plain = text.Replace("_", "__");
            if (text.Contains('_') || text.Trim().Length == 0) return plain;
            var typed = Enumerable.Range(0, text.Length).Where(i => CanType(text[i])).ToList();
            foreach (var i in typed.OrderBy(i => i == 0 || !char.IsLetterOrDigit(text[i - 1]) ? 0 : 1))
                if (Take(char.ToUpperInvariant(text[i]))) return text.Insert(i, "_");
            if (typed.Count > 0) return plain;
            // Chinese, Japanese, Korean, Thai, Hindi: the letter goes behind the text, as Windows does it.
            for (var c = 'A'; c <= 'Z'; c++) if (Take(c)) return $"{text} (_{c})";
            return plain;
        }

        // Latin, Greek, Cyrillic, Hebrew and Arabic letters are on the keyboard of whoever reads them.
        private static bool CanType(char c) => char.IsLetter(c) && c < '\u0700';
    }
}
