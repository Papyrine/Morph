/// <summary>
/// A form control a run is the shown value of: an inline content control (<c>w:sdt</c> with
/// <c>w14:checkbox</c>, <c>w:comboBox</c>, <c>w:dropDownList</c> or <c>w:date</c>) or a legacy
/// FORMCHECKBOX, FORMTEXT or FORMDROPDOWN. Every run of one control holds the same instance, which is how the HTML export
/// writes the control once for them all (<see cref="HtmlExportOptions.WriteFormControls"/>). Layout
/// draws the runs' text and never reads it.
/// </summary>
sealed record FormControl
{
    public required FormControlKind Kind { get; init; }

    /// <summary>For a checkbox, whether it is ticked.</summary>
    public bool Checked { get; init; }

    /// <summary>For a drop-down or combo box, the choices it offers, as shown.</summary>
    public IReadOnlyList<string> Items { get; init; } = [];

    /// <summary>What the control shows: the text of its runs.</summary>
    public string Value { get; init; } = "";

    /// <summary>For a date, the date it holds (<c>w:fullDate</c>).</summary>
    public DateTime? Date { get; init; }

    /// <summary>The control's title (<c>w:alias</c>), which names it to a screen reader.</summary>
    public string? Title { get; init; }
}
