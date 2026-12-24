/// <summary>
/// A sum between two powers of two as a whole count of the units a double has there, which is how what numbers
/// do to it is known without adding them (<see cref="SumStep"/>).
/// </summary>
/// <param name="Scale">Which powers of two, as a double's exponent is written, or <see cref="None"/> for 0 and the like, which have to be added to.</param>
/// <param name="Count">How many units.</param>
readonly record struct ScaledSum(int Scale, long Count)
{
    public const int None = 0;

    // The units there are in the least sum of a scale.
    const long least = 1L << 52;

    /// <summary>The units there are in the least sum of the next scale.</summary>
    public const long Next = 1L << 53;

    // The scale whose unit is the least that is worked with, well clear of where a double's digits run out.
    const int lowest = 64;
    const int infinite = 0x7FF;

    public static ScaledSum Of(double sum)
    {
        var scale = (int) (BitConverter.DoubleToInt64Bits(sum) >> 52) & infinite;
        return scale is < lowest or infinite ? default : new(scale, (long) (sum * UnitsIn(scale)));
    }

    /// <summary>How many units of a scale there are in 1. A unit is 2^(scale - 1075): 1075 is a double's bias and its 52 digits.</summary>
    public static double UnitsIn(int scale) =>
        PowerOfTwo(1075 - scale);

    static double PowerOfTwo(int exponent) =>
        BitConverter.Int64BitsToDouble((long) (exponent + 1023) << 52);

    public double Value => Count * PowerOfTwo(Scale - 1075);

    /// <summary>
    /// Whether it is still between the same powers of two wherever it goes from here by no more units than so many
    /// down, which are less than nothing, and so many up. Below a scale the unit is half as large, so to touch its
    /// end is to have gone too far.
    /// </summary>
    public bool Stays(long down, long up) =>
        Count > 0
            ? Count + down > least && Count + up < Next
            : Count + down > -Next && Count + up < -least;

    public ScaledSum Plus(long units) =>
        this with {Count = Count + units};
}
