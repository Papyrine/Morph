using System.IO.Packaging;

namespace Morph;

/// <summary>
/// Opens a Word file's package, also where a relationship in it names a part the file does not hold: a
/// picture that was never written, or the <c>../NULL</c> some writers put for one they could not find. The
/// SDK throws for each as soon as it reads any part's tree ("Part … doesn't exist in the package"), where
/// Word opens the file and draws a placeholder.
/// </summary>
static class WordPackage
{
    // The parts Word needs: with one of these missing it calls the file corrupt, for a theme or custom XML
    // always and for the others where the document uses them (probed over COM, Word 16, 2026-12-24). It opens
    // a file whose pictures, styles, settings, numbering, fonts, embedded objects or thumbnail are missing.
    static readonly HashSet<string> needed = new(StringComparer.OrdinalIgnoreCase)
    {
        "officeDocument",
        "theme",
        "customXml",
        "header",
        "footer",
        "footnotes",
        "endnotes",
        "comments",
        "chart",
        "aFChunk"
    };

    /// <summary>Opens a file for reading.</summary>
    public static WordprocessingDocument Open(Stream stream)
    {
        try
        {
            return OpenWhole(stream, false, new());
        }
        catch (InvalidOperationException)
        {
            var copy = new MemoryStream();
            stream.Position = 0;
            stream.CopyTo(copy);
            if (!LeadNowhere(copy))
            {
                throw;
            }

            return OpenWhole(copy, false, new());
        }
    }

    /// <summary>
    /// Opens a copy of a file for writing. In what is saved from it, a relationship that led to no part
    /// leads to <c>NULL</c>, which Word and the SDK both pass over, so what names it still finds it.
    /// </summary>
    public static WordprocessingDocument OpenForEditing(MemoryStream copy, OpenSettings settings)
    {
        try
        {
            return OpenWhole(copy, true, settings);
        }
        catch (InvalidOperationException)
        {
            if (!LeadNowhere(copy))
            {
                throw;
            }

            return OpenWhole(copy, true, settings);
        }
    }

    // The package, once every part it names has been found. The SDK looks them all up the first time any
    // part's tree is read, to see whether the package is a Strict one, and keeps the answer, so asking here
    // costs a file nothing and brings its complaint before anything has been read.
    static WordprocessingDocument OpenWhole(Stream stream, bool editable, OpenSettings settings)
    {
        var document = WordprocessingDocument.Open(stream, editable, settings);
        try
        {
            _ = document.StrictRelationshipFound;
            return document;
        }
        catch
        {
            document.Dispose();
            throw;
        }
    }

    // Leads each relationship to a missing part Word can do without to NULL; false when there is none.
    static bool LeadNowhere(MemoryStream stream)
    {
        stream.Position = 0;
        using var package = Package.Open(stream, FileMode.Open, FileAccess.ReadWrite);
        var found = false;
        foreach (var relationship in Missing(package, new("/", UriKind.Relative), package.GetRelationships()))
        {
            package.DeleteRelationship(relationship.Id);
            package.CreateRelationship(nowhere, TargetMode.Internal, relationship.RelationshipType, relationship.Id);
            found = true;
        }

        foreach (var part in package.GetParts().ToList())
        {
            if (PackUriHelper.IsRelationshipPartUri(part.Uri))
            {
                continue;
            }

            foreach (var relationship in Missing(package, part.Uri, part.GetRelationships()))
            {
                part.DeleteRelationship(relationship.Id);
                part.CreateRelationship(nowhere, TargetMode.Internal, relationship.RelationshipType, relationship.Id);
                found = true;
            }
        }

        return found;
    }

    static readonly Uri nowhere = new("NULL", UriKind.Relative);

    static List<PackageRelationship> Missing(Package package, Uri source, PackageRelationshipCollection relationships) =>
    [
        .. relationships.Where(_ =>
        {
            var kind = _.RelationshipType[(_.RelationshipType.LastIndexOf('/') + 1)..];
            return _.TargetMode == TargetMode.Internal &&
                   kind != "hyperlink" &&
                   !needed.Contains(kind) &&
                   _.TargetUri != nowhere &&
                   !package.PartExists(PackUriHelper.ResolvePartUri(source, _.TargetUri));
        })
    ];
}
