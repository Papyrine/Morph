/// <summary>
/// A member of an <see cref="InlineShapeGroup"/> that a <see cref="GroupShape"/> has no room for: one that
/// holds text (a <see cref="FloatingTextBoxElement"/>), or is filled with more than a colour or a whole picture
/// (a <see cref="FloatingShapeElement"/>).
/// </summary>
/// <param name="After">How many of the group's <see cref="InlineShapeGroup.Shapes"/> are painted before it.</param>
/// <param name="Element">
/// The member as one that floats, its place measured from the top left of the box the line keeps for the drawing.
/// </param>
sealed record InlineMember(int After, DocumentElement Element);
