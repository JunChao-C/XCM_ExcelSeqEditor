using ExcelSeqEditor.Core;
using System.Windows.Input;

namespace ExcelSeqEditor;

internal sealed class StepListViewModel
{
    sealed class StepCommand(Func<bool> enabled, Action execute) : ICommand
    {
        public event EventHandler? CanExecuteChanged;
        public bool CanExecute(object? parameter) => enabled();
        public void Execute(object? parameter) { if (enabled()) execute(); }
        public void Refresh() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);
    }

    readonly List<StepCommand> commands = [];
    readonly Action<Project, int> changed;
    Project? sheet;
    int index = -1;
    Step? copied;
    Step? Current => sheet != null && index >= 0 && index < sheet.Steps.Count ? sheet.Steps[index] : null;
    int InsertionIndex => Current == null ? sheet!.Steps.Count : index + 1;

    public ICommand Add { get; }
    public ICommand Delete { get; }
    public ICommand Copy { get; }
    public ICommand Paste { get; }
    public ICommand Duplicate { get; }
    public ICommand MoveUp { get; }
    public ICommand MoveDown { get; }

    public StepListViewModel(Action<int> add, Func<Step, bool> confirmDelete,
        Action<Project, int> changed, Action<string> status)
    {
        this.changed = changed;
        StepCommand Command(Func<bool> enabled, Action run)
        {
            var command = new StepCommand(enabled, run);
            commands.Add(command);
            return command;
        }
        bool HasRow() => Current != null;
        Add = Command(() => sheet != null, () => add(InsertionIndex));
        Delete = Command(HasRow, () =>
        {
            if (!confirmDelete(Current!)) return;
            sheet!.Steps.RemoveAt(index);
            changed(sheet, Math.Min(index, sheet.Steps.Count - 1));
        });
        Copy = Command(HasRow, () =>
        {
            // Keep the formula's original position, but never reuse a row from the target sheet as a template.
            var source = Current!;
            copied = new Step { Cells = [.. source.Cells], Cache = [.. source.Cache], Row = source.Row };
            Refresh();
            status($"已复制“{source.Name}”，可切换工作表，选中目标行后按 Ctrl+V 粘贴到下方。");
        });
        Paste = Command(() => sheet != null && copied != null, () => InsertCopy(copied!));
        Duplicate = Command(HasRow, () => InsertCopy(Current!));
        MoveUp = Command(() => HasRow() && index > 0, () => Move(-1));
        MoveDown = Command(() => HasRow() && index + 1 < sheet!.Steps.Count, () => Move(1));
    }

    public void Select(Project current, int selectedIndex)
    {
        sheet = current;
        index = selectedIndex;
        Refresh();
    }

    public void ClearCopy()
    {
        copied = null;
        Refresh();
    }

    void Refresh()
    {
        foreach (var command in commands) command.Refresh();
    }

    void InsertCopy(Step source)
    {
        int at = InsertionIndex;
        sheet!.Steps.Insert(at, source.Clone(true));
        changed(sheet, at);
    }

    void Move(int delta)
    {
        var steps = sheet!.Steps;
        int to = index + delta;
        (steps[index], steps[to]) = (steps[to], steps[index]);
        changed(sheet, to);
    }
}
