/// <summary>
/// A floating group with a text box that takes its size from its text, as the file states it. Its box is the one
/// about its members, each at the size it comes to, which only the layout knows (<see cref="TextBoxSize.Place"/>).
/// </summary>
sealed class FloatingGroup
{
    /// <summary>Where the group's corner is as the file has it, from what the drawing is positioned by.</summary>
    public required (double X, double Y) Corner { get; init; }

    public required double WidthPoints { get; init; }

    public required double HeightPoints { get; init; }

    public double RotationDegrees { get; init; }

    /// <summary>Whether it is aligned by its box unturned, as <see cref="WrapArea.BoxStaysUnturned"/>.</summary>
    public bool BoxStaysUnturned { get; init; }

    /// <summary>What part of the room beside the group is to its left, for one aligned across, or null.</summary>
    public double? AlignedAcross { get; init; }

    /// <summary>What part of the room above and below the group is above it, for one aligned down, or null.</summary>
    public double? AlignedDown { get; init; }

    /// <summary>The members of a size of their own, drawn or not, where the drawing puts each before it is turned.</summary>
    public required IReadOnlyList<(double X, double Y, double Width, double Height, double RotationDegrees)> Frames { get; init; }

    /// <summary>The members whose size is their text's.</summary>
    public required IReadOnlyList<FloatingTextBoxElement> TextBoxes { get; init; }
}
