/// <summary>What a <see cref="ConditionalRun"/> goes through: some ranges of one size, and conditions on them.</summary>
interface IConditionalRows
{
    /// <summary>Goes on with a tally from one row of the ranges, counted from 0, until another.</summary>
    void Add(int from, int to, ref ConditionalTally tally);

    /// <summary>What the first so many rows come to where that is known without going through them, or null.</summary>
    ConditionalTally? Known(int rows);
}
