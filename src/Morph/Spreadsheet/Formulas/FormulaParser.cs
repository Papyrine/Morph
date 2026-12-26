/// <summary>
/// Reads a formula's tokens into a tree, with Excel's precedence, which is not arithmetic's in two
/// places: negation binds tighter than <c>^</c> (<c>-2^2</c> is 4), and <c>^</c> associates to the left
/// (<c>2^3^2</c> is 64). From loosest to tightest: comparison, <c>&amp;</c>, <c>+ -</c>, <c>* /</c>,
/// <c>^</c>, <c>%</c>, negation, <c>:</c>.
/// </summary>
sealed class FormulaParser
{
    const int comparison = 1;
    const int concatenation = 2;
    const int additive = 3;
    const int multiplicative = 4;
    const int power = 5;
    const int percent = 6;
    const int prefix = 7;
    const int range = 8;

    readonly List<FormulaToken> tokens;
    readonly Dictionary<FormulaNode, (int Start, int End)>? places;
    int position;

    FormulaParser(List<FormulaToken> tokens, Dictionary<FormulaNode, (int Start, int End)>? places)
    {
        this.tokens = tokens;
        this.places = places;
    }

    /// <summary>Reads a formula's text, without its leading <c>=</c>.</summary>
    /// <param name="formula">The text.</param>
    /// <param name="places">
    /// Where to put, for a caller that is to change the text, what each part of the formula takes up in it. Two parts
    /// can say the same, so it has to tell them apart by what they are and not by what they say.
    /// </param>
    public static FormulaNode Parse(string formula, Dictionary<FormulaNode, (int Start, int End)>? places = null)
    {
        var parser = new FormulaParser(FormulaLexer.Tokenize(formula), places);
        if (parser.tokens.Count == 0)
        {
            throw new FormulaSyntaxException("The formula is empty.", 0);
        }

        var node = parser.Expression(0);
        if (parser.position < parser.tokens.Count)
        {
            var extra = parser.tokens[parser.position];
            throw new FormulaSyntaxException($"'{extra.Text}' is not expected here.", extra.Start);
        }

        return node;
    }

    FormulaToken? Peek()
    {
        if (position < tokens.Count)
        {
            return tokens[position];
        }

        return null;
    }

    FormulaToken Take()
    {
        if (position >= tokens.Count)
        {
            throw new FormulaSyntaxException("The formula ends too soon.", End);
        }

        return tokens[position++];
    }

    int End
    {
        get
        {
            if (tokens.Count == 0)
            {
                return 0;
            }

            return tokens[^1].Start + tokens[^1].Length;
        }
    }

    // A part of the formula that takes up the text from a token to the last one read.
    T At<T>(int first, T node)
        where T : FormulaNode
    {
        places?[node] = (tokens[first].Start, tokens[position - 1].Start + tokens[position - 1].Length);
        return node;
    }

    FormulaNode Expression(int least)
    {
        var first = position;
        var left = Prefix();
        while (Peek() is {Kind: FormulaTokenKind.Operator} next)
        {
            if (next.Text == "%")
            {
                if (percent < least)
                {
                    break;
                }

                position++;
                left = At(first, new PercentNode(left));
                continue;
            }

            // A1#, the cells that what is in A1 fills.
            if (next.Text == "#")
            {
                position++;
                left = At(first, new CallNode("ANCHORARRAY", [left]));
                continue;
            }

            var precedence = Precedence(next.Text);
            if (precedence == 0 ||
                precedence < least)
            {
                break;
            }

            position++;
            // Left-associative throughout, ^ included.
            var right = Expression(precedence + 1);
            if (precedence == range &&
                (IsValue(left) || IsValue(right)))
            {
                throw new FormulaSyntaxException("A range goes from one reference to another.", next.Start);
            }

            left = At(first, new BinaryNode(next.Text, left, right));
        }

        return left;
    }

    // What no range can start or end at. Excel takes 1:30, which is rows, and neither 1:30:15 nor A1:5.
    static bool IsValue(FormulaNode node) =>
        node is NumberNode or TextNode or BooleanNode or ArrayNode or UnaryNode {Operator: not "@"};

    static int Precedence(string op) =>
        op switch
        {
            "=" or "<>" or "<" or ">" or "<=" or ">=" => comparison,
            "&" => concatenation,
            "+" or "-" => additive,
            "*" or "/" => multiplicative,
            "^" => power,
            ":" => range,
            _ => 0
        };

    FormulaNode Prefix()
    {
        var first = position;
        var token = Take();
        switch (token.Kind)
        {
            // Its bracket, where it stands in one, is no part of it.
            case FormulaTokenKind.Open:
                var inner = Expression(0);
                Expect(FormulaTokenKind.Close, "A closing bracket is missing.");
                if (inner is not BinaryNode binary)
                {
                    return Asked(first, inner);
                }

                var bracketed = binary with
                {
                    Bracketed = true
                };
                places?[bracketed] = places[binary];
                return bracketed;
            default:
                return Asked(first, At(first, Operand(token)));
        }
    }

    // The arguments that a function which is worked out itself is asked with, right after it: LAMBDA(x,x+1)(5).
    FormulaNode Asked(int first, FormulaNode node)
    {
        while (node is CallNode or InvokeNode &&
               Peek() is {Kind: FormulaTokenKind.Open} open &&
               open.Start == tokens[position - 1].Start + tokens[position - 1].Length)
        {
            position++;
            node = At(first, new InvokeNode(node, Arguments()));
        }

        return node;
    }

    FormulaNode Operand(FormulaToken token)
    {
        switch (token.Kind)
        {
            case FormulaTokenKind.Operator when token.Text is "-" or "+" or "@":
                return new UnaryNode(token.Text, Expression(prefix));
            case FormulaTokenKind.Number:
                return new NumberNode(token.Number);
            case FormulaTokenKind.Text:
                return new TextNode(token.Text);
            case FormulaTokenKind.Boolean:
                return new BooleanNode(token.Number != 0);
            case FormulaTokenKind.Error:
                return new ErrorNode(token.Error);
            case FormulaTokenKind.Reference:
                return new ReferenceNode(token.Reference!);
            case FormulaTokenKind.Name:
                return new NameNode(token.Sheet, Unqualified(token));
            case FormulaTokenKind.Structured:
                return Structured(token);
            case FormulaTokenKind.Function:
                return Call(token);
            case FormulaTokenKind.OpenBrace:
                return Array();
            default:
                throw new FormulaSyntaxException($"'{token.Text}' is not expected here.", token.Start);
        }
    }

    // A name token on a sheet keeps "Sheet!" in its text; the node holds the two apart.
    static string Unqualified(FormulaToken token)
    {
        var bang = token.Text.LastIndexOf('!');
        if (bang < 0)
        {
            return token.Text;
        }

        return token.Text[(bang + 1)..];
    }

    static StructuredNode Structured(FormulaToken token)
    {
        var table = token.Sheet ?? string.Empty;
        var brackets = token.Text[table.Length..];
        return new(table, StructuredSpecifier.Parse(brackets));
    }

    FormulaNode Call(FormulaToken token)
    {
        var call = Called(token);

        // Excel writes @x in a file as _xlfn.SINGLE(x), where it is not what the formula says without it.
        if (call is {Name: "SINGLE", Arguments: [not MissingNode and var single]})
        {
            return new UnaryNode("@", single);
        }

        return call;
    }

    CallNode Called(FormulaToken token)
    {
        Expect(FormulaTokenKind.Open, "An opening bracket is missing.");
        return new(FunctionName(token.Text), Arguments());
    }

    // What is in the brackets of a function, after the one that opens them.
    List<FormulaNode> Arguments()
    {
        var arguments = new List<FormulaNode>();
        if (Peek() is {Kind: FormulaTokenKind.Close})
        {
            position++;
            return arguments;
        }

        while (true)
        {
            if (Peek() is {Kind: FormulaTokenKind.Comma or FormulaTokenKind.Close})
            {
                arguments.Add(MissingNode.Instance);
            }
            else
            {
                arguments.Add(Expression(0));
            }

            var next = Take();
            if (next.Kind == FormulaTokenKind.Close)
            {
                return arguments;
            }

            if (next.Kind != FormulaTokenKind.Comma)
            {
                throw new FormulaSyntaxException($"'{next.Text}' is not expected here.", next.Start);
            }
        }
    }

    // Excel writes the functions newer than 2007 with a prefix in the file: _xlfn.IFS, _xlfn._xlws.SORT.
    internal static string FunctionName(string name)
    {
        var upper = name.ToUpperInvariant();
        foreach (var each in (string[]) ["_XLFN._XLWS.", "_XLFN.", "_XLWS.", "_XLUDF."])
        {
            if (upper.StartsWith(each, StringComparison.Ordinal))
            {
                upper = upper[each.Length..];
            }
        }

        return upper;
    }

    ArrayNode Array()
    {
        var rows = new List<List<FormulaValue>>();
        var row = new List<FormulaValue>();
        while (true)
        {
            row.Add(Constant());
            var next = Take();
            switch (next.Kind)
            {
                case FormulaTokenKind.Comma:
                    continue;
                case FormulaTokenKind.Semicolon:
                    rows.Add(row);
                    row = [];
                    continue;
                case FormulaTokenKind.CloseBrace:
                    rows.Add(row);
                    if (rows.Any(_ => _.Count != rows[0].Count))
                    {
                        throw new FormulaSyntaxException("An array's rows are not all as long.", next.Start);
                    }

                    var values = new FormulaValue[rows.Count, rows[0].Count];
                    for (var r = 0; r < rows.Count; r++)
                    {
                        for (var c = 0; c < rows[r].Count; c++)
                        {
                            values[r, c] = rows[r][c];
                        }
                    }

                    return new(values);
                default:
                    throw new FormulaSyntaxException($"'{next.Text}' is not expected in an array.", next.Start);
            }
        }
    }

    FormulaValue Constant()
    {
        var token = Take();
        var negate = false;
        if (token is {Kind: FormulaTokenKind.Operator, Text: "-" or "+"})
        {
            negate = token.Text == "-";
            token = Take();
        }

        switch (token.Kind)
        {
            case FormulaTokenKind.Number:
                var number = token.Number;
                if (negate)
                {
                    number = -number;
                }

                return FormulaValue.FromNumber(number);
            case FormulaTokenKind.Text when !negate:
                return FormulaValue.FromText(token.Text);
            case FormulaTokenKind.Boolean when !negate:
                return FormulaValue.FromBoolean(token.Number != 0);
            case FormulaTokenKind.Error when !negate:
                return FormulaValue.FromError(token.Error);
            default:
                throw new FormulaSyntaxException("An array may hold only numbers, text, logicals and errors.", token.Start);
        }
    }

    void Expect(FormulaTokenKind kind, string message)
    {
        if (Peek() is { } next &&
            next.Kind == kind)
        {
            position++;
            return;
        }

        throw new FormulaSyntaxException(message, Peek()?.Start ?? End);
    }
}
