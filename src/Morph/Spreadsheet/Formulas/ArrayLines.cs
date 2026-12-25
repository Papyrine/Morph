/// <summary>
/// The rows of an array, or its columns, told apart as UNIQUE tells them: numbers to fifteen digits, texts whatever
/// their case, a 1 from a "1" and a TRUE, and a blank cell from an empty text.
/// </summary>
sealed class ArrayLines(FormulaValue[,] values, bool areColumns) :
    IEqualityComparer<int>
{
    public int Count => values.GetLength(areColumns ? 1 : 0);

    int Length => values.GetLength(areColumns ? 0 : 1);

    FormulaValue At(int line, int place) =>
        areColumns ? values[place, line] : values[line, place];

    /// <summary>An array of some of them.</summary>
    public FormulaValue Take(IReadOnlyList<int> lines)
    {
        var taken = areColumns ? new FormulaValue[Length, lines.Count] : new FormulaValue[lines.Count, Length];
        for (var index = 0; index < lines.Count; index++)
        {
            for (var place = 0; place < Length; place++)
            {
                if (areColumns)
                {
                    taken[place, index] = At(lines[index], place);
                }
                else
                {
                    taken[index, place] = At(lines[index], place);
                }
            }
        }

        return FormulaValue.FromArray(taken);
    }

    public bool Equals(int left, int right)
    {
        for (var place = 0; place < Length; place++)
        {
            if (!IsSame(At(left, place), At(right, place)))
            {
                return false;
            }
        }

        return true;
    }

    static bool IsSame(FormulaValue left, FormulaValue right)
    {
        if (left.Kind != right.Kind)
        {
            return false;
        }

        return left.Kind switch
        {
            FormulaValueKind.Text => StringComparer.InvariantCultureIgnoreCase.Equals(left.Text, right.Text),
            FormulaValueKind.Error => left.Error == right.Error,
            FormulaValueKind.Number => FormulaCoercion.ToFifteenDigits(left.Number) == FormulaCoercion.ToFifteenDigits(right.Number),
            _ => left.Number == right.Number
        };
    }

    public int GetHashCode(int line)
    {
        var hash = new HashCode();
        for (var place = 0; place < Length; place++)
        {
            var value = At(line, place);
            hash.Add(value.Kind);
            switch (value.Kind)
            {
                case FormulaValueKind.Text:
                    hash.Add(value.Text, StringComparer.InvariantCultureIgnoreCase);
                    break;
                case FormulaValueKind.Error:
                    hash.Add(value.Error);
                    break;
                case FormulaValueKind.Number:
                    hash.Add(FormulaCoercion.ToFifteenDigits(value.Number));
                    break;
                default:
                    hash.Add(value.Number);
                    break;
            }
        }

        return hash.ToHashCode();
    }
}
