/// <summary>What COUNTIFS, SUMIFS and the rest want to know of where their criteria hold.</summary>
struct ConditionalTally
{
    /// <summary>In how many places they hold.</summary>
    public long Matched;

    /// <summary>The values that stand there in the range that is added up.</summary>
    public RangeTally Values;
}
