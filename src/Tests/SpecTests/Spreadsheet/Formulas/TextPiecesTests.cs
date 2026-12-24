using System.Text.RegularExpressions;

public class TextPiecesTests
{
    // No row that matches may be left out, whichever characters there are, and most that do not have to be.
    [Test]
    public async Task TryFind_LeavesOutNoRowThatMatches()
    {
        var random = new Random(4);
        var (left, all, told) = (0, 0, 0);
        for (var time = 0; time < 400; time++)
        {
            var letters = (time % 4) switch
            {
                0 => "abAB",
                1 => "aé~*?ÉK\u212A",
                2 => "страСТ中文",
                _ => "abcdefgh 0123456789"
            };
            var pieces = new TextPieces();
            var texts = Enumerable.Range(1, 60).Select(_ => Text(random, letters, 8)).ToArray();
            foreach (var row in Enumerable.Range(1, texts.Length).OrderBy(_ => random.Next()))
            {
                pieces.Add(texts[row - 1], row);
            }

            for (var asked = 0; asked < 20; asked++)
            {
                var pattern = string.Concat(Enumerable.Range(0, random.Next(1, 4)).Select(_ => random.Next(3) switch
                {
                    0 => "*",
                    1 => "?",
                    _ => random.Next(2) == 0 ? texts[random.Next(texts.Length)] : Text(random, letters, 4)
                }));
                var regex = FormulaCriterion.Wildcard(pattern);
                var (first, last) = (random.Next(1, 20), random.Next(40, 61));
                if (!pieces.TryFind(pattern, first, last, out var might))
                {
                    continue;
                }

                told++;
                var rows = new List<int>();
                foreach (var row in might)
                {
                    rows.Add(row);
                }

                var wanted = Enumerable.Range(first, last - first + 1).Where(_ => regex.IsMatch(texts[_ - 1])).ToList();
                if (wanted.Except(rows).Any() ||
                    !rows.Order().Distinct().SequenceEqual(rows) ||
                    rows.Exists(_ => _ < first || _ > last))
                {
                    Assert.Fail($"{pattern} in {string.Join('|', texts)} from {first} until {last}: {string.Join(' ', rows)}");
                }

                all += last - first + 1;
                left += rows.Count;
            }
        }

        await Assert.That(told).IsGreaterThan(2000);
        await Assert.That(left / (double) all).IsLessThan(0.2);
    }

    static string Text(Random random, string letters, int most) =>
        string.Concat(Enumerable.Range(0, random.Next(most)).Select(_ => letters[random.Next(letters.Length)]));

    // A pattern takes the characters for one another that are the same in upper case, of those said to be plain.
    // Which others there are is the runtime's to say, and might not stay as it is.
    [Test]
    public async Task IsPlain_LeavesOutWhatUpperCaseDoesNotTell()
    {
        var plain = Enumerable.Range(1, 0xFFFE).Select(_ => (char) _).Where(TextPieces.IsPlain).ToArray();
        await Assert.That(plain.Length).IsGreaterThan(40_000);
        var cased = plain.Where(_ => char.ToUpperInvariant(_) != _ || char.ToLowerInvariant(_) != _).ToArray();
        await Assert.That(cased.Length).IsGreaterThan(900);
        var text = new string(cased);
        var wrong = cased.Where(one =>
            new Regex(Regex.Escape(one.ToString()), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)
                .Matches(text)
                .Any(_ => char.ToUpperInvariant(_.Value[0]) != char.ToUpperInvariant(one)));
        await Assert.That(string.Concat(wrong)).IsEqualTo("");
    }

    // A column of long texts is given up rather than held twice over.
    [Test]
    public async Task ManyCharacters_AreNotKept()
    {
        var pieces = new TextPieces();
        for (var row = 1; row <= 200; row++)
        {
            pieces.Add(new('x', 30_000), row);
        }

        await Assert.That(pieces.TryFind("xxx*", 1, 200, out _)).IsFalse();
    }
}
