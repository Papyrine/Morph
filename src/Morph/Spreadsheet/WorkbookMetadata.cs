using DocumentFormat.OpenXml.Office2019.Excel.DynamicArray;
using DocumentFormat.OpenXml.Office2019.Excel.RichData;
using S = DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// What a workbook says of its cells beside what is in them, which a cell names by number: that its formula fills as
/// many cells as it comes to (<c>cm</c>), and that the error in it is <c>#SPILL!</c> or <c>#CALC!</c> (<c>vm</c>). No
/// Excel opens a file that has one of those two written out in a cell. It is written as <c>#VALUE!</c>, which an
/// older Excel shows, and a rich value says which it is (probed over COM, Excel 16, 2026-12-25).
/// </summary>
sealed class WorkbookMetadata(WorkbookPart workbookPart)
{
    const string dynamicType = "XLDAPR";
    const string richType = "XLRICHVALUE";
    const string dynamicUri = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
    const string richUri = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";
    const string errorStructure = "_error";
    const string errorKey = "errorType";

    // The numbers that Excel gives the two in a rich value.
    static readonly (FormulaError Error, string Number)[] errors =
    [
        (FormulaError.Spill, "8"),
        (FormulaError.Calc, "13")
    ];

    // The error that each number a cell can have stands for, from 1 on; read once a cell has one.
    List<FormulaError?>? known;
    uint? dynamicIndex;

    S.Metadata? Root => workbookPart.CellMetadataPart?.Metadata;

    /// <summary>The <c>cm</c> of a formula that fills as many cells as it comes to.</summary>
    public uint Dynamic() =>
        dynamicIndex ??= FindDynamic() ?? AddDynamic();

    /// <summary>The error that a cell's <c>vm</c> says is in it; null where it says something else.</summary>
    public FormulaError? ErrorOf(uint index)
    {
        known ??= FindErrors();
        if (index >= 1 &&
            index <= known.Count)
        {
            return known[(int) index - 1];
        }

        return null;
    }

    /// <summary>The <c>vm</c> of a cell with an error in it; null for one that is written out.</summary>
    public uint? Of(FormulaError error)
    {
        var number = errors.FirstOrDefault(_ => _.Error == error).Number;
        if (number == null)
        {
            return null;
        }

        known ??= FindErrors();
        var index = known.IndexOf(error);
        if (index >= 0)
        {
            return (uint) index + 1;
        }

        known.Add(error);
        return AddError(number);
    }

    static uint? TypeIndex(S.Metadata root, string name)
    {
        var index = root.MetadataTypes?
            .Elements<S.MetadataType>()
            .ToList()
            .FindIndex(_ => _.Name?.Value == name);
        if (index is >= 0 and var found)
        {
            return (uint) found + 1;
        }

        return null;
    }

    static S.FutureMetadata? Future(S.Metadata root, string name) =>
        root.Elements<S.FutureMetadata>().FirstOrDefault(_ => _.Name?.Value == name);

    // What stands in an extension is read back as an element of no type of its own, so it is found by its name.
    static string? Stated(S.FutureMetadataBlock said, string element, string attribute) =>
        said.Descendants()
            .FirstOrDefault(_ => _.LocalName == element)?
            .GetAttributes()
            .FirstOrDefault(_ => _.LocalName == attribute)
            .Value;

    uint? FindDynamic()
    {
        if (Root is not { } root ||
            TypeIndex(root, dynamicType) is not { } type)
        {
            return null;
        }

        var said = Future(root, dynamicType)?.Elements<S.FutureMetadataBlock>().ToList() ?? [];
        var index = root.GetFirstChild<S.CellMetadata>()?
            .Elements<S.MetadataBlock>()
            .ToList()
            .FindIndex(_ => _.Elements<S.MetadataRecord>().Any(record =>
                record.TypeIndex?.Value == type &&
                record.Val?.Value is { } place &&
                place < said.Count &&
                Stated(said[(int) place], "dynamicArrayProperties", "fDynamic") is "1" or "true"));
        if (index is >= 0 and var found)
        {
            return (uint) found + 1;
        }

        return null;
    }

    uint AddDynamic()
    {
        var root = Made();
        var type = TypeIndex(root, dynamicType) ?? AddType(root, dynamicType, true);
        var place = Say(root, dynamicType, dynamicUri, new DynamicArrayProperties
        {
            FDynamic = true,
            FCollapsed = false
        });
        return Add<S.CellMetadata>(root, type, place);
    }

    List<FormulaError?> FindErrors()
    {
        if (Root is not { } root ||
            root.GetFirstChild<S.ValueMetadata>() is not { } metadata)
        {
            return [];
        }

        // A stock or a map's place is one of these too, and a workbook can have thousands.
        var type = TypeIndex(root, richType);
        var said = Future(root, richType)?.Elements<S.FutureMetadataBlock>().ToList() ?? [];
        var values = workbookPart.RdRichValueParts.FirstOrDefault()?.RichValueData?.Elements<RichValue>().ToList() ?? [];
        var structures = Structures()?.Elements<RichValueStructure>().ToList() ?? [];
        var found = new List<FormulaError?>();
        foreach (var block in metadata.Elements<S.MetadataBlock>())
        {
            var place = block.Elements<S.MetadataRecord>().FirstOrDefault(_ => _.TypeIndex?.Value == type)?.Val?.Value;
            if (place < said.Count &&
                int.TryParse(Stated(said[(int) place], "rvb", "i"), NumberStyles.None, CultureInfo.InvariantCulture, out var number) &&
                number < values.Count &&
                values[number] is {S.Value: var structure} value &&
                structure < structures.Count &&
                structures[(int) structure] is {T.Value: errorStructure} described)
            {
                found.Add(ErrorIn(value, described));
            }
            else
            {
                found.Add(null);
            }
        }

        return found;
    }

    static FormulaError? ErrorIn(RichValue value, RichValueStructure described)
    {
        var key = described.Elements<Key>().ToList().FindIndex(_ => _.N?.Value == errorKey);
        if (key < 0)
        {
            return null;
        }

        var stated = value.Elements<Value>().ElementAtOrDefault(key)?.Text;
        foreach (var (error, each) in errors)
        {
            if (each == stated)
            {
                return error;
            }
        }

        return null;
    }

    uint AddError(string number)
    {
        var values = workbookPart.RdRichValueParts.FirstOrDefault() ?? workbookPart.AddNewPart<RdRichValuePart>();
        var data = values.RichValueData ??= new();
        var place = (uint) data.Elements<RichValue>().Count();
        data.AppendChild(new RichValue(
            new Value(number),
            new Value("0"))
        {
            S = Structure()
        });
        data.Count = place + 1;

        var root = Made();
        var type = TypeIndex(root, richType) ?? AddType(root, richType, false);
        return Add<S.ValueMetadata>(root, type, Say(root, richType, richUri, new RichValueBlock
        {
            I = place
        }));
    }

    RichValueStructures? Structures() =>
        workbookPart.GetPartsOfType<RdRichValueStructurePart>().FirstOrDefault()?.RichValueStructures;

    // The place of the structure that an error has: which it is, and whether it came from a cell the formula reads.
    uint Structure()
    {
        var part = workbookPart.GetPartsOfType<RdRichValueStructurePart>().FirstOrDefault() ??
                   workbookPart.AddNewPart<RdRichValueStructurePart>();
        var structures = part.RichValueStructures ??= new();
        var existing = structures.Elements<RichValueStructure>().ToList();
        var index = existing.FindIndex(_ =>
            _.T?.Value == errorStructure &&
            _.Elements<Key>().Select(key => key.N?.Value).SequenceEqual([errorKey, "propagated"]));
        if (index >= 0)
        {
            return (uint) index;
        }

        structures.AppendChild(new RichValueStructure(
            new Key
            {
                N = errorKey,
                T = RichValueValueType.I
            },
            new Key
            {
                N = "propagated",
                T = RichValueValueType.B
            })
        {
            T = errorStructure
        });
        structures.Count = (uint) existing.Count + 1;
        return (uint) existing.Count;
    }

    S.Metadata Made()
    {
        var part = workbookPart.CellMetadataPart ?? workbookPart.AddNewPart<CellMetadataPart>();
        return part.Metadata ??= new();
    }

    // What becomes of it as a cell is copied, cleared and moved, as Excel states it for each of the two.
    static uint AddType(S.Metadata root, string name, bool ofCells)
    {
        var types = root.MetadataTypes ??= new();
        types.AppendChild(new S.MetadataType
        {
            Name = name,
            MinSupportedVersion = 120000,
            Copy = true,
            PasteAll = true,
            PasteValues = true,
            Merge = true,
            SplitFirst = true,
            RowColumnShift = true,
            ClearFormats = true,
            ClearComments = true,
            Assign = true,
            Coerce = true,
            CellMeta = ofCells ? true : null
        });
        var count = (uint) types.Elements<S.MetadataType>().Count();
        types.Count = count;
        return count;
    }

    // Puts what there is to say in the metadata of a type; the place it has there.
    static uint Say(S.Metadata root, string type, string uri, OpenXmlElement said)
    {
        var future = Future(root, type);
        if (future == null)
        {
            future = new()
            {
                Name = type
            };

            // The SDK puts a child in the place of one of its own type, and there is one of these for each type.
            if (root.Elements<S.FutureMetadata>().LastOrDefault() is { } last)
            {
                last.InsertAfterSelf(future);
            }
            else
            {
                root.AddChild(future);
            }
        }

        var extension = new S.Extension(said)
        {
            Uri = uri
        };
        future.AppendChild(new S.FutureMetadataBlock(new S.ExtensionList(extension)));
        var count = (uint) future.Elements<S.FutureMetadataBlock>().Count();
        future.Count = count;
        return count - 1;
    }

    // One more that a cell can name, by the number it then has.
    static uint Add<T>(S.Metadata root, uint type, uint place)
        where T : OpenXmlCompositeElement, new()
    {
        var list = root.GetFirstChild<T>();
        if (list == null)
        {
            list = new();
            root.AddChild(list);
        }

        list.AppendChild(new S.MetadataBlock(new S.MetadataRecord
        {
            TypeIndex = type,
            Val = place
        }));
        var count = (uint) list.Elements<S.MetadataBlock>().Count();
        switch (list)
        {
            case S.CellMetadata cells:
                cells.Count = count;
                break;
            case S.ValueMetadata values:
                values.Count = count;
                break;
        }

        return count;
    }
}
