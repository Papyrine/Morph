/// <summary>
/// A chart's text as the composer asked for it: its box, unrotated, and the rotation it is drawn with
/// about that box's centre.
/// </summary>
sealed record ChartLabel(string Text, float X, float Y, float Width, float Height, double Rotation, RunProperties Properties)
{
    public float CentreX => X + Width / 2;

    public float CentreY => Y + Height / 2;
}
