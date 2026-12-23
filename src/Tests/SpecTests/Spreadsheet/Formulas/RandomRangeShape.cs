/// <summary>How a range moves as the formula reading it is filled down.</summary>
enum RandomRangeShape
{
    /// <summary>Every row, whichever row reads it.</summary>
    Fixed,

    /// <summary>The whole column.</summary>
    Whole,

    /// <summary>From the first row to the reader's.</summary>
    Running,

    /// <summary>From a row further down to some way past the reader's.</summary>
    RunningFrom,

    /// <summary>From the reader's row to the last.</summary>
    Shrinking,

    /// <summary>From the first row to one that goes up as the reader's goes down.</summary>
    Falling,

    /// <summary>Some rows from the reader's on.</summary>
    Window,

    /// <summary>Some rows up to the reader's.</summary>
    Behind,

    /// <summary>From the first row to one that jumps about.</summary>
    Leaping,

    /// <summary>From the first row to the one above the reader's.</summary>
    Above
}
