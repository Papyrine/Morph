/// <summary>
/// A formula with some of its tokens replaced and the rest of its text as it was written: its spaces, its
/// capitals, and text in quotes, which is no reference whatever it says.
/// </summary>
static class FormulaRewriter
{
    /// <summary>
    /// The formula rewritten; as it was where nothing is replaced or it cannot be read.
    /// </summary>
    /// <param name="formula">The formula, without its <c>=</c>.</param>
    /// <param name="replace">For a token, what of the formula's text to replace — from where, how many
    /// characters, by what — or null to leave it.</param>
    public static string Rewrite(string formula, Func<FormulaToken, (int Start, int Length, string Text)?> replace)
    {
        if (string.IsNullOrEmpty(formula))
        {
            return formula;
        }

        List<FormulaToken> tokens;
        try
        {
            tokens = FormulaLexer.Tokenize(formula);
        }
        catch (FormulaSyntaxException)
        {
            return formula;
        }

        StringBuilder? builder = null;
        var copied = 0;
        foreach (var token in tokens)
        {
            if (replace(token) is not var (start, length, text))
            {
                continue;
            }

            builder ??= new(formula.Length + 8);
            builder.Append(formula, copied, start - copied);
            builder.Append(text);
            copied = start + length;
        }

        if (builder == null)
        {
            return formula;
        }

        builder.Append(formula, copied, formula.Length - copied);
        return builder.ToString();
    }
}
