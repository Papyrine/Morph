/// <summary>
/// The phonetic guide of a <c>w:ruby</c>, on the run that holds its base text (<see cref="Run.Ruby"/>).
/// <c>CanonicalParagraphMeasurer.LayRuby</c> says how it is drawn.
/// </summary>
sealed record RubyGuide
{
    /// <summary>What Word raises a guide by that declares no <c>w:hpsRaise</c>, whatever the sizes.</summary>
    public const double DefaultRaisePoints = 23;

    public required string Text { get; init; }

    /// <summary>
    /// The guide's look, its size <c>w:hps</c>. It is one look: that of the first run of the <c>w:rt</c>,
    /// without what Word leaves off a guide.
    /// </summary>
    public RunProperties Properties { get; init; } = new();

    public RubyAlignment Alignment { get; init; }

    /// <summary>How far the guide's baseline is over the base's (<c>w:hpsRaise</c>).</summary>
    public double RaisePoints { get; init; } = DefaultRaisePoints;
}
