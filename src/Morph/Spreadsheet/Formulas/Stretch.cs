/// <summary>What a stretch of <see cref="Stretches"/> comes to, once it has been read.</summary>
struct Stretch
{
    public bool IsRead;

    /// <summary>The place of the last number in it, -1 where there is none.</summary>
    public int Last;

    /// <summary>What there is in it, of which the sums are of no use.</summary>
    public RangeTally Tally;

    /// <summary>What its numbers do to a sum.</summary>
    public SumStep Sum;

    /// <summary>What the squares of its numbers do to a sum.</summary>
    public SumStep Squares;

    /// <summary>Makes it what two others come to, one after the other.</summary>
    public void Join(in Stretch first, in Stretch second)
    {
        if (!IsRead)
        {
            IsRead = true;
            Last = Math.Max(first.Last, second.Last);
            Tally = first.Tally;
            Tally.Join(second.Tally);
        }

        // What they do together is known for the sums both are known for, and else stays what it was.
        if (first.Sum.Then(second.Sum) is {IsKnown: true} sum)
        {
            Sum = sum;
        }

        if (first.Squares.Then(second.Squares) is {IsKnown: true} squares)
        {
            Squares = squares;
        }
    }
}
