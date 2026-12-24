/// <summary>
/// A member of an <see cref="InlineShapeGroup"/> that a <see cref="GroupShape"/> has no room for: one that
/// holds text (a <see cref="FloatingTextBoxElement"/>), is filled with more than a colour or a whole picture, or
/// has soft edges or a blur (a <see cref="FloatingShapeElement"/>), or is a picture with either, or one turned,
/// mirrored or cut to an outline of points (a <see cref="FloatingImageElement"/>).
/// </summary>
/// <param name="After">How many of the group's <see cref="InlineShapeGroup.Shapes"/> are painted before it.</param>
/// <param name="Element">
/// The member as one that floats, its place measured from the top left of the box the line keeps for the drawing.
/// </param>
sealed record InlineMember(int After, DocumentElement Element);
