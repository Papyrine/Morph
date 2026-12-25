/// <summary>
/// One of Excel's functions as Excel keeps it in a file, whether the engine has it or not: its prefix there, what it
/// takes in each place, the places after a certain one repeated, and whether it always answers with a list.
/// </summary>
sealed record ExcelFunction(string Name, string Prefix, string Places, int Repeated, bool AnswersWithList)
{
    static readonly Lazy<Dictionary<string, ExcelFunction>> functions = new(Load);

    public static IEnumerable<ExcelFunction> All => functions.Value.Values;

    /// <summary>The function of a name in capitals, without a prefix; null for one that Excel has not got.</summary>
    public static ExcelFunction? Find(string name) =>
        functions.Value.GetValueOrDefault(name);

    /// <summary>What it takes in the place of an argument, by its place and how many there are.</summary>
    public ArgumentPlace Place(int index, int count)
    {
        if (Places.Length == 0)
        {
            return ArgumentPlace.Whole;
        }

        // SWITCH(a,1,b,2,c,d): the last is what it is when it is none of them.
        if (Name == "SWITCH" &&
            count % 2 == 0 &&
            index == count - 1)
        {
            return ArgumentPlace.Chosen;
        }

        if (index >= Places.Length)
        {
            index = Places.Length - Repeated + (index - Places.Length) % Repeated;
        }

        return (ArgumentPlace) Places[index];
    }

    static Dictionary<string, ExcelFunction> Load()
    {
        var result = new Dictionary<string, ExcelFunction>(StringComparer.Ordinal);
        foreach (var fields in ExcelStandardHeights.Lines("ExcelFunctions.txt"))
        {
            var places = fields[1];
            var repeated = 1;
            if (places.IndexOf('(') is >= 0 and var open)
            {
                repeated = places.Length - open - 2;
                places = places[..open] + places[(open + 1)..^1];
            }

            result[fields[0]] = new(fields[0], fields[3], places, repeated, fields[2].Length > 0);
        }

        return result;
    }
}
