static partial class FormulaFunctions
{
    static FormulaValue SumProduct(FunctionArguments args)
    {
        var evaluator = args.Evaluator;
        using var within = args.Within(0);
        if (evaluator.Book.Remembers)
        {
            var unsupported = evaluator.Unsupported;
            using var numbers = new ProductNumbers(evaluator);
            if (numbers.Sum(args) is { } sum)
            {
                return Number(sum);
            }

            // What it met may be past where the formula stops at an error.
            evaluator.Unsupported = unsupported;
        }

        FormulaValue[,]? product = null;
        for (var index = 0; index < args.Count; index++)
        {
            var array = args.Array(index);
            if (product == null)
            {
                product = new FormulaValue[array.GetLength(0), array.GetLength(1)];
                for (var r = 0; r < array.GetLength(0); r++)
                {
                    for (var c = 0; c < array.GetLength(1); c++)
                    {
                        if (array[r, c].IsError)
                        {
                            return array[r, c];
                        }

                        product[r, c] = Number(Factor(array[r, c]));
                    }
                }

                continue;
            }

            if (array.GetLength(0) != product.GetLength(0) ||
                array.GetLength(1) != product.GetLength(1))
            {
                return Error(FormulaError.Value);
            }

            for (var r = 0; r < array.GetLength(0); r++)
            {
                for (var c = 0; c < array.GetLength(1); c++)
                {
                    if (array[r, c].IsError)
                    {
                        return array[r, c];
                    }

                    product[r, c] = Number(product[r, c].Number * Factor(array[r, c]));
                }
            }
        }

        var total = 0d;
        foreach (var value in product!)
        {
            total += value.Number;
        }

        return Number(total);
    }

    // What SUMPRODUCT multiplies by: a number as it is, and anything else 0 — logicals too, which is why
    // a comparison is written --(A1:A9>0) or multiplied by another to count.
    static double Factor(FormulaValue value)
    {
        if (value.IsNumber)
        {
            return value.Number;
        }

        return 0;
    }
}
