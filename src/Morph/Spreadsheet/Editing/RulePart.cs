/// <summary>
/// What an edit leaves of a rule: the cells it covers, as <c>sqref</c> spells them, its formulas there, and
/// the sheet they are on when they moved to another.
/// </summary>
sealed record RulePart(string Ranges, IReadOnlyList<string> Formulas, string? Sheet = null);
