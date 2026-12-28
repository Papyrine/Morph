/// <summary>
/// Where a floating group stands that goes by its text boxes' text (<see cref="TextBoxSize.Place"/>).
/// </summary>
/// <param name="Box">Its box, from the corner the file gives the group.</param>
/// <param name="ShiftX">How far right its members stand of where the file has them.</param>
/// <param name="ShiftY">How far down.</param>
sealed record GroupPlace((double X, double Y, double Width, double Height) Box, float ShiftX, float ShiftY);
