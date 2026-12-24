using System.Reflection;
using System.Runtime.CompilerServices;

/// <summary>
/// The layout sets a copy of an element where its page fields are read, its text box is as wide as its text
/// or its indents are mirrored. A copy that leaves a property behind draws the page wrong only where the
/// element is copied, so each property of each is given a value here and looked for in the copy: one added
/// to an element and not to its copy fails.
/// </summary>
public class ElementCopyTests
{
    static readonly ParagraphElement paragraph = new()
    {
        Runs = [TextRun("other")]
    };

    [Test]
    public async Task A_text_box_with_other_content_keeps_the_rest()
    {
        IReadOnlyList<DocumentElement> content = [paragraph];

        await Assert.That(Lost<FloatingTextBoxElement>(_ => _.WithContent(content))).IsEquivalentTo(["Content"]);
    }

    [Test]
    public async Task A_text_box_at_its_own_size_keeps_the_rest()
    {
        await Assert.That(Lost<FloatingTextBoxElement>(_ => _.Sized((-1, -2, -3, -4), null))).IsEquivalentTo(
        [
            "HorizontalPositionPoints", "VerticalPositionPoints", "WidthPoints", "HeightPoints", "VerticalStrip",
            // what has been taken into account
            "AlignedAcross", "AlignedDown"
        ]);
        await Assert.That(Lost<FloatingTextBoxElement>(_ => _.Settled())).IsEquivalentTo(["FitsText", "NoWrap"]);
        await Assert.That(Lost<FloatingTextBoxElement>(_ => _.Outlined(default, null, null))).IsEquivalentTo(["Insets", "Subpaths", "Layers"]);
    }

    [Test]
    public async Task A_frame_with_other_content_keeps_the_rest()
    {
        IReadOnlyList<DocumentElement> content = [paragraph];

        await Assert.That(Lost<PositionedFrameElement>(_ => _.WithContent(content))).IsEquivalentTo(["Content"]);
    }

    [Test]
    public async Task WordArt_with_its_fields_read_keeps_the_rest()
    {
        await Assert.That(Lost<WordArtElement>(_ => _.WithFields(paragraph))).IsEquivalentTo(["Text", "FieldParagraph"]);
        await Assert.That(Lost<FloatingWordArtElement>(_ => _.WithFields(paragraph))).IsEquivalentTo(["Text", "FieldParagraph"]);
    }

    [Test]
    public async Task A_paragraph_with_other_runs_keeps_the_rest_and_stands_for_the_one_parsed()
    {
        await Assert.That(Lost<ParagraphElement>(_ => _.Rebuilt([], _.Properties))).IsEquivalentTo(["Runs"]);

        var once = paragraph.Rebuilt([], paragraph.Properties);
        await Assert.That(once.RebuiltFrom).IsSameReferenceAs(paragraph);
        await Assert.That(once.Rebuilt([], once.Properties).RebuiltFrom).IsSameReferenceAs(paragraph);
    }

    [Test]
    public async Task A_table_its_rows_and_its_cells_keep_the_rest()
    {
        IReadOnlyList<DocumentElement> content = [paragraph];

        await Assert.That(Lost<TableElement>(_ => _.WithRows([]))).IsEquivalentTo(["Rows"]);
        await Assert.That(Lost<TableRow>(_ => _.WithCells([]))).IsEquivalentTo(["Cells"]);
        await Assert.That(Lost<TableCell>(_ => _.WithContent(content, content))).IsEquivalentTo(["Content", "Floats"]);
    }

    // The properties whose value the copy does not have, of an element with a value in every one.
    static List<string> Lost<T>(Func<T, T> copy)
        where T : class
    {
        var element = (T) Fill(typeof(T));
        var copied = copy(element);
        return
        [
            .. Settable(typeof(T))
                .Where(_ => !Equals(_.GetValue(element), _.GetValue(copied)))
                .Select(_ => _.Name)
        ];
    }

    static IEnumerable<PropertyInfo> Settable(Type type) =>
        type.GetProperties(BindingFlags.Public | BindingFlags.Instance).Where(_ => _.CanWrite);

    // An element with something other than the default in each property. Its own parts are left empty:
    // they are compared by reference.
    static object Fill(Type type)
    {
        var element = RuntimeHelpers.GetUninitializedObject(type);
        foreach (var property in Settable(type))
        {
            var value = Value(Nullable.GetUnderlyingType(property.PropertyType) ?? property.PropertyType);
            property.SetValue(element, value);
        }

        return element;
    }

    static object Value(Type type)
    {
        if (type == typeof(string))
        {
            return "text";
        }

        if (type.IsEnum)
        {
            return Enum.GetValues(type).GetValue(Enum.GetValues(type).Length - 1)!;
        }

        if (type.IsPrimitive)
        {
            return Convert.ChangeType(1, type, CultureInfo.InvariantCulture);
        }

        if (type.IsInterface)
        {
            return Array.CreateInstance(type.GetGenericArguments()[0], 1);
        }

        // Its own fields are filled, so a value type is not its default.
        var value = RuntimeHelpers.GetUninitializedObject(type);
        if (type.IsValueType)
        {
            foreach (var field in type.GetFields(BindingFlags.NonPublic | BindingFlags.Public | BindingFlags.Instance))
            {
                field.SetValue(value, Value(Nullable.GetUnderlyingType(field.FieldType) ?? field.FieldType));
            }
        }

        return value;
    }
}
