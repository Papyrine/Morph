/// <summary>What an edit leaves of a rule: the cells it covers, as <c>sqref</c> spells them, and its formulas there.</summary>
sealed record RulePart(string Ranges, IReadOnlyList<string> Formulas);
