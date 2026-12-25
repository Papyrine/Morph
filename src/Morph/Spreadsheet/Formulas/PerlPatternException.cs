/// <summary>A pattern that Excel refuses, or that has what .NET has nothing for (<see cref="PerlPattern"/>).</summary>
sealed class PerlPatternException(bool isUnknown) :
    Exception
{
    public bool IsUnknown { get; } = isUnknown;
}
