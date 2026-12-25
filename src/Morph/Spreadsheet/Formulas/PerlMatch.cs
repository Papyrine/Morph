/// <summary>Where a pattern was found in a text, which is from further on than it was matched where it has <c>\K</c>.</summary>
readonly record struct PerlMatch(Match Match, int From, int To);
