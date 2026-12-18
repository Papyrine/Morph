using static ReviewDocuments;

/// <summary>
/// Office Math as MathML (<see cref="OmmlToMathMl"/>), which the HTML export writes in place of an
/// equation's linear text with <see cref="HtmlExportOptions.WriteMathMl"/>.
/// </summary>
public class MathMlExportTests
{
    const string mathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    static string Omml(string content) =>
        $"<m:oMath xmlns:m=\"{mathNamespace}\">{content}</m:oMath>";

    static string MathR(string text, string properties = "") =>
        $"<m:r>{(properties.Length > 0 ? $"<m:rPr>{properties}</m:rPr>" : "")}<m:t>{text}</m:t></m:r>";

    static string Convert(string content, bool display = false) =>
        OmmlToMathMl.Convert(new DocumentFormat.OpenXml.Math.OfficeMath(Omml(content)), display);

    [Test]
    public async Task ARun_IsIdentifiersNumbersAndOperators() =>
        await Assert.That(Convert(MathR("x+12.5"))).IsEqualTo("<math><mrow><mi>x</mi><mo>+</mo><mn>12.5</mn></mrow></math>");

    [Test]
    public async Task AFraction_IsMfrac() =>
        await Assert.That(Convert($"<m:f><m:num>{MathR("a")}</m:num><m:den>{MathR("b")}</m:den></m:f>"))
            .IsEqualTo("<math><mrow><mfrac><mrow><mi>a</mi></mrow><mrow><mi>b</mi></mrow></mfrac></mrow></math>");

    [Test]
    public async Task Scripts_AreMsubAndMsup()
    {
        var mathMl = Convert($"<m:sSup><m:e>{MathR("x")}</m:e><m:sup>{MathR("2")}</m:sup></m:sSup><m:sSub><m:e>{MathR("a")}</m:e><m:sub>{MathR("i")}</m:sub></m:sSub>");

        await Assert.That(mathMl).Contains("<msup><mrow><mi>x</mi></mrow><mrow><mn>2</mn></mrow></msup>");
        await Assert.That(mathMl).Contains("<msub><mrow><mi>a</mi></mrow><mrow><mi>i</mi></mrow></msub>");
    }

    [Test]
    public async Task ARadical_IsASquareRootOrARoot()
    {
        var square = Convert($"<m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e>{MathR("x")}</m:e></m:rad>");
        var cube = Convert($"<m:rad><m:deg>{MathR("3")}</m:deg><m:e>{MathR("x")}</m:e></m:rad>");

        await Assert.That(square).Contains("<msqrt><mrow><mi>x</mi></mrow></msqrt>");
        await Assert.That(cube).Contains("<mroot><mrow><mi>x</mi></mrow><mrow><mn>3</mn></mrow></mroot>");
    }

    [Test]
    public async Task ASum_HasItsLimitsUnderAndOver()
    {
        var mathMl = Convert($"<m:nary><m:naryPr><m:chr m:val=\"∑\"/></m:naryPr><m:sub>{MathR("i=1")}</m:sub><m:sup>{MathR("n")}</m:sup><m:e>{MathR("i")}</m:e></m:nary>");

        await Assert.That(mathMl).Contains("<munderover><mo largeop=\"true\">∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mrow><mi>n</mi></mrow></munderover>");
    }

    [Test]
    public async Task AnIntegral_HasItsLimitsAsScripts() =>
        await Assert.That(Convert($"<m:nary><m:sub>{MathR("0")}</m:sub><m:sup>{MathR("1")}</m:sup><m:e>{MathR("x")}</m:e></m:nary>"))
            .Contains("<msubsup><mo largeop=\"true\">∫</mo>");

    [Test]
    public async Task ADelimiter_IsFenced()
    {
        var mathMl = Convert($"<m:d><m:dPr><m:begChr m:val=\"[\"/><m:endChr m:val=\"]\"/></m:dPr><m:e>{MathR("a")}</m:e><m:e>{MathR("b")}</m:e></m:d>");

        await Assert.That(mathMl).Contains("<mo fence=\"true\">[</mo><mrow><mi>a</mi></mrow><mo separator=\"true\">|</mo><mrow><mi>b</mi></mrow><mo fence=\"true\">]</mo>");
    }

    [Test]
    public async Task AFunction_IsItsUprightNameAppliedToItsArgument() =>
        await Assert.That(Convert($"<m:func><m:fName>{MathR("sin", "<m:sty m:val=\"p\"/>")}</m:fName><m:e>{MathR("x")}</m:e></m:func>"))
            .Contains("<mrow><mi mathvariant=\"normal\">sin</mi></mrow><mo>⁡</mo><mrow><mi>x</mi></mrow>");

    [Test]
    public async Task AMatrix_IsATable() =>
        await Assert.That(Convert($"<m:m><m:mr><m:e>{MathR("1")}</m:e><m:e>{MathR("0")}</m:e></m:mr><m:mr><m:e>{MathR("0")}</m:e><m:e>{MathR("1")}</m:e></m:mr></m:m>"))
            .Contains("<mtable><mtr><mtd><mrow><mn>1</mn></mrow></mtd><mtd><mrow><mn>0</mn></mrow></mtd></mtr><mtr>");

    [Test]
    public async Task NormalText_IsMtext() =>
        await Assert.That(Convert(MathR("if x", "<m:nor/>"))).Contains("<mtext>if x</mtext>");

    [Test]
    public async Task Display_IsABlock() =>
        await Assert.That(Convert(MathR("x"), display: true)).StartsWith("<math display=\"block\">");

    [Test]
    public async Task TextIsEncoded() =>
        await Assert.That(Convert(MathR("a&lt;b"))).Contains("<mo>&lt;</mo>");

    // A paragraph with an inline equation between words, and a display equation of its own.
    static readonly byte[] document = Build(
        P(R("Where "), Omml($"<m:sSup><m:e>{MathR("x")}</m:e><m:sup>{MathR("2")}</m:sup></m:sSup>"), R(" holds.")) +
        $"<w:p><m:oMathPara xmlns:m=\"{mathNamespace}\">{Omml(MathR("E=m") + $"<m:sSup><m:e>{MathR("c")}</m:e><m:sup>{MathR("2")}</m:sup></m:sSup>")}</m:oMathPara></w:p>");

    static string Html(bool writeMathMl)
    {
        using var stream = new MemoryStream(document);
        return DocumentConverter.ConvertToHtml(
            stream,
            new()
            {
                EmitDocument = false,
                WriteMathMl = writeMathMl
            });
    }

    [Test]
    public async Task TheExport_WritesEachEquationOnceInItsPlace()
    {
        var html = Html(writeMathMl: true);

        await Assert.That(html.Split("<math").Length - 1).IsEqualTo(2);
        await Assert.That(html.IndexOf("Where", StringComparison.Ordinal)).IsLessThan(html.IndexOf("<math", StringComparison.Ordinal));
        await Assert.That(html.IndexOf("</math>", StringComparison.Ordinal)).IsLessThan(html.IndexOf("holds.", StringComparison.Ordinal));
        await Assert.That(html).Contains(" display=\"block\">");
        await Assert.That(html).Contains("<msup><mrow><mi>c</mi></mrow><mrow><mn>2</mn></mrow></msup>");
    }

    // Left to inherit, <math> took the body's size and the browser's math face, and stood smaller
    // than the text around it.
    [Test]
    public async Task AnEquation_IsSetAtItsRunsSize_InWordsEquationFace()
    {
        var html = Html(writeMathMl: true);

        await Assert.That(html).Contains("<math style=\"font-family: 'Cambria Math', math; font-size: 12pt\">");
    }

    [Test]
    public async Task ByDefault_EquationsAreMathMl()
    {
        using var stream = new MemoryStream(document);
        var html = DocumentConverter.ConvertToHtml(stream, new HtmlExportOptions
        {
            EmitDocument = false
        });

        await Assert.That(html.Split("<math").Length - 1).IsEqualTo(2);
    }

    [Test]
    public async Task TurnedOff_AnEquationIsItsLinearText()
    {
        var html = Html(writeMathMl: false);

        await Assert.That(html).DoesNotContain("<math");
        await Assert.That(html).Contains("holds.");
    }
}
