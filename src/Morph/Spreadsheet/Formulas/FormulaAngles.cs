/// <summary>
/// Sine, cosine and tangent as Excel has them. It takes whole turns off an angle with a pi of 64 bits, a little more than
/// pi is, so <c>SIN(PI())</c> is 1.22514845490862E-16 there, where the sine of that number is 1.22464679914735E-16.
/// </summary>
static class FormulaAngles
{
    // How much more that pi is.
    const double over = 5.016557612668331e-20;

    public static double Sin(double angle) =>
        Math.Sin(angle) + Math.Cos(angle) * Shift(angle);

    public static double Cos(double angle) =>
        Math.Cos(angle) - Math.Sin(angle) * Shift(angle);

    public static double Tan(double angle)
    {
        var tangent = Math.Tan(angle);
        return tangent + (1 + tangent * tangent) * Shift(angle);
    }

    static double Shift(double angle) =>
        -Math.Round(angle / (Math.PI / 2)) / 2 * over;
}
