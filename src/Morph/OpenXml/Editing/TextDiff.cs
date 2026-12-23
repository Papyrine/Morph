/// <summary>
/// What changed between two texts, as the stretches that differ. An editor hands back a paragraph as
/// it now reads, not the keys that were pressed, so which characters are new and which went is worked
/// out here — the fewest that account for the difference (Myers), then tidied so that a change reads
/// as the edit a person made rather than as the letters two words happen to share.
/// </summary>
static class TextDiff
{
    // How many characters can have changed before the search for them gives up, which is what bounds it: a
    // search costs the changes squared (some 1.1M steps and 9 MB here, about 10ms), and next to nothing for
    // the text's length. Changes past that are looked for word by word (ByWords).
    const int maximumRounds = 1500;

    // The same within what a search by words found replaced.
    const int maximumWordRounds = 100;

    // Characters left standing between two changes are part of the change unless there are more of
    // them than this: "quick" rewritten as "quiet" is one word replaced, not "ck" swapped for "et".
    const int minimumKept = 3;

    /// <summary>
    /// The stretches of <paramref name="before"/> that were replaced and what replaced each in
    /// <paramref name="after"/>, in order. Either length of a hunk can be zero: an insertion replaces
    /// nothing, and a deletion is replaced by nothing.
    ///
    /// Given a kind for each character of each text, a character is only the same as one of its
    /// own kind. Two spaces are one space to a search by character, and which of them was typed
    /// and which was there is then a toss-up; the run each belongs to settles it.
    /// </summary>
    public static List<TextHunk> Compare(string before, string after, IReadOnlyList<int>? beforeKinds = null, IReadOnlyList<int>? afterKinds = null)
    {
        var was = Symbols(before, beforeKinds);
        var now = Symbols(after, afterKinds);
        var start = 0;
        var limit = Math.Min(was.Length, now.Length);
        while (start < limit &&
               was[start] == now[start])
        {
            start++;
        }

        var endBefore = was.Length;
        var endAfter = now.Length;
        while (endBefore > start &&
               endAfter > start &&
               was[endBefore - 1] == now[endAfter - 1])
        {
            endBefore--;
            endAfter--;
        }

        var hunks = new List<TextHunk>();
        if (endBefore == start &&
            endAfter == start)
        {
            return hunks;
        }

        var lengthBefore = endBefore - start;
        var lengthAfter = endAfter - start;
        if (lengthBefore == 0 ||
            lengthAfter == 0)
        {
            hunks.Add(new(start, lengthBefore, start, lengthAfter));
        }
        else if (Search(was.AsSpan(start, lengthBefore), now.AsSpan(start, lengthAfter), maximumRounds) is { } found)
        {
            hunks.AddRange(found.Select(_ => Moved(_, start, start)));
        }
        else
        {
            hunks.AddRange(ByWords(was.AsSpan(start, lengthBefore), now.AsSpan(start, lengthAfter)).Select(_ => Moved(_, start, start)));
        }

        return Tidy(Slid(hunks, was, now, before, after), before, after);
    }

    static TextHunk Moved(TextHunk hunk, int before, int after) =>
        hunk with
        {
            OldStart = hunk.OldStart + before,
            NewStart = hunk.NewStart + after
        };

    // The changes in texts with too many of them to look for by character, a name replaced throughout a
    // long paragraph say: first the words that changed, a letter's worth of difference each however long
    // they are, and then what changed within each stretch of them. Texts too far apart for that as well
    // are one replaced by the other.
    static List<TextHunk> ByWords(ReadOnlySpan<long> before, ReadOnlySpan<long> after)
    {
        var ids = new Dictionary<string, long>(StringComparer.Ordinal);
        var (was, wasStarts) = Words(before, ids);
        var (now, nowStarts) = Words(after, ids);
        if (Search(was, now, maximumRounds) is not { } found)
        {
            return [new(0, before.Length, 0, after.Length)];
        }

        var hunks = new List<TextHunk>();
        foreach (var hunk in found)
        {
            var oldStart = wasStarts[hunk.OldStart];
            var oldLength = wasStarts[hunk.OldStart + hunk.OldLength] - oldStart;
            var newStart = nowStarts[hunk.NewStart];
            var newLength = nowStarts[hunk.NewStart + hunk.NewLength] - newStart;
            if (oldLength > 0 &&
                newLength > 0 &&
                Search(before.Slice(oldStart, oldLength), after.Slice(newStart, newLength), maximumWordRounds) is { } within)
            {
                hunks.AddRange(within.Select(_ => Moved(_, oldStart, newStart)));
            }
            else
            {
                hunks.Add(new(oldStart, oldLength, newStart, newLength));
            }
        }

        return hunks;
    }

    // A text as its words, each a number that is the same for the same word, and any other character one by
    // itself; and where each starts, with the text's end after the last.
    static (long[] Ids, List<int> Starts) Words(ReadOnlySpan<long> symbols, Dictionary<string, long> ids)
    {
        var words = new List<long>();
        var starts = new List<int>();
        var word = new StringBuilder();
        for (var index = 0; index < symbols.Length;)
        {
            starts.Add(index);
            word.Clear();
            var kind = symbols[index] >> 16;
            do
            {
                word.Append((char) symbols[index]);
                index++;
            } while (index < symbols.Length &&
                     symbols[index] >> 16 == kind &&
                     IsWord((char) symbols[index]) &&
                     IsWord(word[^1]));

            var key = $"{kind} {word}";
            if (!ids.TryGetValue(key, out var id))
            {
                ids[key] = id = ids.Count;
            }

            words.Add(id);
        }

        starts.Add(symbols.Length);
        return ([.. words], starts);
    }

    // A stretch only typed, or only deleted, can stand in more than one place where the text beside it
    // repeats it: " More words." typed after "text." — with an edit earlier in the paragraph, so the two
    // texts share no start — reads to the search as ". More words" typed before the full stop. Each is
    // moved to where its edges fall on the cleanest boundaries (a sentence's end, a space, the text's
    // ends) rather than between the letters of a word, as the edit a person made; where nowhere is
    // better it stays where the search put it.
    static List<TextHunk> Slid(List<TextHunk> hunks, long[] was, long[] now, string before, string after)
    {
        for (var index = 0; index < hunks.Count; index++)
        {
            var hunk = hunks[index];
            var previous = index > 0 ? hunks[index - 1] : default(TextHunk?);
            var next = index + 1 < hunks.Count ? hunks[index + 1] : default(TextHunk?);
            if (hunk is
                {
                    OldLength: 0,
                    NewLength: > 0
                })
            {
                var floor = previous is { } earlier ? earlier.NewStart + earlier.NewLength : 0;
                var ceiling = next?.NewStart ?? now.Length;
                var shift = Shift(now, after, hunk.NewStart, hunk.NewLength, floor, ceiling);
                hunks[index] = hunk with
                {
                    OldStart = hunk.OldStart + shift,
                    NewStart = hunk.NewStart + shift
                };
            }
            else if (hunk is {NewLength: 0, OldLength: > 0})
            {
                var floor = previous is { } earlier ? earlier.OldStart + earlier.OldLength : 0;
                var ceiling = next?.OldStart ?? was.Length;
                var shift = Shift(was, before, hunk.OldStart, hunk.OldLength, floor, ceiling);
                hunks[index] = hunk with
                {
                    OldStart = hunk.OldStart + shift,
                    NewStart = hunk.NewStart + shift
                };
            }
        }

        return hunks;
    }

    // How far a stretch of a text, from start for length, is best moved within the room between floor
    // and ceiling: it moves a character left where the one before it is its own last, and right where
    // the one after it is its own first, which leaves the text it stands in as it was.
    static int Shift(long[] symbols, string text, int start, int length, int floor, int ceiling)
    {
        var leftmost = start;
        while (leftmost > floor &&
               symbols[leftmost - 1] == symbols[leftmost + length - 1])
        {
            leftmost--;
        }

        var best = start;
        var bestScore = Edges(text, start, length);
        for (var candidate = leftmost; candidate + length <= ceiling; candidate++)
        {
            if (candidate > leftmost &&
                symbols[candidate - 1] != symbols[candidate + length - 1])
            {
                break;
            }

            var score = Edges(text, candidate, length);
            if (score > bestScore)
            {
                best = candidate;
                bestScore = score;
            }
        }

        return best - start;
    }

    // How clean the two edges of a stretch are: a boundary at the text's end or start scores best, then
    // a line's end, a word's start after a space (so "Stop. " goes with its trailing space, as Word
    // selects a sentence), any other space, punctuation, and least of all the inside of a word.
    static int Edges(string text, int start, int length) =>
        Boundary(start > 0 ? text[start - 1] : null, text[start]) +
        Boundary(text[start + length - 1], start + length < text.Length ? text[start + length] : null);

    static int Boundary(char? left, char? right)
    {
        if (left is not { } a ||
            right is not { } b)
        {
            return 6;
        }

        if (a == '\n' ||
            b == '\n')
        {
            return 5;
        }

        if (char.IsWhiteSpace(a) &&
            !char.IsWhiteSpace(b))
        {
            return 4;
        }

        if (char.IsWhiteSpace(a) ||
            char.IsWhiteSpace(b))
        {
            return 3;
        }

        if (IsWord(a) && IsWord(b))
        {
            return 0;
        }

        return 1;
    }

    // A character and its kind as one number.
    static long[] Symbols(string text, IReadOnlyList<int>? kinds)
    {
        var symbols = new long[text.Length];
        for (var index = 0; index < text.Length; index++)
        {
            symbols[index] = text[index];
            if (kinds != null)
            {
                symbols[index] |= (long) (kinds[index] + 1) << 16;
            }
        }

        return symbols;
    }

    // Myers' O(ND) search, keeping each round's furthest-reaching paths to walk back along. A round is
    // one more character changed, and null what texts further apart than the rounds allowed come to.
    static List<TextHunk>? Search(ReadOnlySpan<long> before, ReadOnlySpan<long> after, int limit)
    {
        var lengthBefore = before.Length;
        var lengthAfter = after.Length;
        if (Math.Abs(lengthBefore - lengthAfter) > limit)
        {
            return null;
        }

        var maximum = Math.Min(lengthBefore + lengthAfter, limit);
        var reach = new int[2 * maximum + 2];
        var rounds = new List<int[]>();
        var found = -1;
        for (var round = 0; round <= maximum && found < 0; round++)
        {
            // What the round starts from, on the diagonals it can reach.
            var snapshot = new int[2 * round + 1];
            Array.Copy(reach, maximum - round, snapshot, 0, snapshot.Length);
            rounds.Add(snapshot);
            for (var diagonal = -round; diagonal <= round; diagonal += 2)
            {
                int x;
                if (diagonal == -round ||
                    (diagonal != round &&
                     reach[maximum + diagonal - 1] < reach[maximum + diagonal + 1]))
                {
                    x = reach[maximum + diagonal + 1];
                }
                else
                {
                    x = reach[maximum + diagonal - 1] + 1;
                }

                var y = x - diagonal;
                while (x < lengthBefore &&
                       y < lengthAfter &&
                       before[x] == after[y])
                {
                    x++;
                    y++;
                }

                reach[maximum + diagonal] = x;
                if (x >= lengthBefore &&
                    y >= lengthAfter)
                {
                    found = round;
                    break;
                }
            }
        }

        if (found < 0)
        {
            return null;
        }

        // Back from the end, a round at a time: each round took one step off its diagonal — a
        // character deleted or a character inserted — and then ran along it.
        var steps = new List<(int X, int Y, bool Deleted)>();
        var atX = lengthBefore;
        var atY = lengthAfter;
        for (var round = found; round > 0; round--)
        {
            var previous = rounds[round];
            var diagonal = atX - atY;
            int from;
            if (diagonal == -round ||
                (diagonal != round &&
                 previous[round + diagonal - 1] < previous[round + diagonal + 1]))
            {
                from = diagonal + 1;
            }
            else
            {
                from = diagonal - 1;
            }

            var fromX = previous[round + from];
            var fromY = fromX - from;
            steps.Add((fromX, fromY, from == diagonal - 1));
            atX = fromX;
            atY = fromY;
        }

        steps.Reverse();
        var hunks = new List<TextHunk>();
        foreach (var (x, y, deleted) in steps)
        {
            var hunk = deleted ? new TextHunk(x, 1, y, 0) : new TextHunk(x, 0, y, 1);
            if (hunks.Count > 0 &&
                hunks[^1] is var last &&
                last.OldStart + last.OldLength == hunk.OldStart &&
                last.NewStart + last.NewLength == hunk.NewStart)
            {
                hunks[^1] = last with
                {
                    OldLength = last.OldLength + hunk.OldLength,
                    NewLength = last.NewLength + hunk.NewLength
                };
            }
            else
            {
                hunks.Add(hunk);
            }
        }

        return hunks;
    }

    static List<TextHunk> Tidy(List<TextHunk> hunks, string before, string after)
    {
        // Joined first, so that a letter deleted and a letter typed two letters on are seen as the
        // replacement they are; then grown to whole words, which can bring two changes together.
        var tidied = Joined(hunks);
        for (var index = 0; index < tidied.Count; index++)
        {
            // A hunk grows over what was kept, no further: to where the hunk before it ends, and
            // to where the one after it starts.
            var floor = index > 0 ? tidied[index - 1].OldStart + tidied[index - 1].OldLength : 0;
            var ceiling = index + 1 < tidied.Count ? tidied[index + 1].OldStart : before.Length;
            tidied[index] = Word(tidied[index], before, after, floor, ceiling);
        }

        tidied = Joined(tidied);
        for (var index = 0; index < tidied.Count; index++)
        {
            tidied[index] = Whole(tidied[index], before, after);
        }

        return tidied;
    }

    static List<TextHunk> Joined(List<TextHunk> hunks)
    {
        var joined = new List<TextHunk>();
        foreach (var hunk in hunks)
        {
            if (joined.Count > 0 &&
                joined[^1] is var last &&
                hunk.OldStart - (last.OldStart + last.OldLength) < minimumKept)
            {
                joined[^1] = last with
                {
                    OldLength = hunk.OldStart + hunk.OldLength - last.OldStart,
                    NewLength = hunk.NewStart + hunk.NewLength - last.NewStart
                };
            }
            else
            {
                joined.Add(hunk);
            }
        }

        return joined;
    }

    // Text replaced within a word is the word replaced: "lazy" made "sleepy" keeps its y, and "teh"
    // made "the" its t, but nobody rewrote three letters of four. Text only typed, or only deleted,
    // is left as it is — a letter added to a word is a letter added.
    static TextHunk Word(TextHunk hunk, string before, string after, int floor, int ceiling)
    {
        var (oldStart, oldLength, newStart, newLength) = hunk;
        if (oldLength == 0 ||
            newLength == 0)
        {
            return hunk;
        }

        while (oldStart > floor &&
               IsWord(before[oldStart - 1]) &&
               (IsWord(before[oldStart]) || IsWord(after[newStart])))
        {
            oldStart--;
            newStart--;
            oldLength++;
            newLength++;
        }

        while (oldStart + oldLength < ceiling &&
               IsWord(before[oldStart + oldLength]) &&
               (IsWord(before[oldStart + oldLength - 1]) || IsWord(after[newStart + newLength - 1])))
        {
            oldLength++;
            newLength++;
        }

        return new(oldStart, oldLength, newStart, newLength);
    }

    static bool IsWord(char character) =>
        char.IsLetterOrDigit(character) ||
        character is '\'' or '\u2019';

    // A change never parts the two halves of one character: two emoji that share their first half
    // differ, to a search by UTF-16 unit, only in their second.
    static TextHunk Whole(TextHunk hunk, string before, string after)
    {
        var (oldStart, oldLength, newStart, newLength) = hunk;
        if (oldStart > 0 &&
            char.IsHighSurrogate(before[oldStart - 1]) &&
            newStart > 0 &&
            char.IsHighSurrogate(after[newStart - 1]))
        {
            oldStart--;
            oldLength++;
            newStart--;
            newLength++;
        }

        var oldEnd = oldStart + oldLength;
        var newEnd = newStart + newLength;
        if (oldEnd < before.Length &&
            char.IsLowSurrogate(before[oldEnd]) &&
            newEnd < after.Length &&
            char.IsLowSurrogate(after[newEnd]))
        {
            oldLength++;
            newLength++;
        }

        return new(oldStart, oldLength, newStart, newLength);
    }
}
