/// <summary>
/// A number in English words, as Word's <c>cardinalText</c> ("twenty-one") and <c>ordinalText</c>
/// ("twenty-first") list formats write it, in lower case.
/// </summary>
static class NumberWords
{
    static readonly string[] units =
    [
        "zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten",
        "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"
    ];

    static readonly string[] tens = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"];

    public static string Cardinal(int number)
    {
        if (number < 0)
        {
            return $"minus {Cardinal(-number)}";
        }

        if (number < 20)
        {
            return units[number];
        }

        if (number < 100)
        {
            if (number % 10 == 0)
            {
                return tens[number / 10];
            }

            return $"{tens[number / 10]}-{units[number % 10]}";
        }

        if (number < 1000)
        {
            return Join(Cardinal(number / 100) + " hundred", number % 100);
        }

        if (number < 1_000_000)
        {
            return Join(Cardinal(number / 1000) + " thousand", number % 1000);
        }

        return number.ToString(CultureInfo.InvariantCulture);
    }

    // What follows a hundred or a thousand: "one hundred and five", "two thousand ten".
    static string Join(string head, int rest)
    {
        if (rest == 0)
        {
            return head;
        }

        if (rest < 100 && head.EndsWith("hundred", StringComparison.Ordinal))
        {
            return $"{head} and {Cardinal(rest)}";
        }

        return $"{head} {Cardinal(rest)}";
    }

    public static string Ordinal(int number)
    {
        var cardinal = Cardinal(number);
        var split = Math.Max(cardinal.LastIndexOf(' '), cardinal.LastIndexOf('-')) + 1;
        var last = cardinal[split..];
        var ordinal = last switch
        {
            "one" => "first",
            "two" => "second",
            "three" => "third",
            "five" => "fifth",
            "eight" => "eighth",
            "nine" => "ninth",
            "twelve" => "twelfth",
            _ when last.EndsWith('y') => last[..^1] + "ieth",
            _ => last + "th"
        };
        return cardinal[..split] + ordinal;
    }
}
