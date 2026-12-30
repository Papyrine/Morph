namespace Morph;

/// <summary>
/// Goes through a package's parts, which the SDK looks up as each is asked for what it refers to, and throws
/// where one names a part the file does not hold.
/// </summary>
/// <remarks>
/// For the parts themselves the SDK's <c>GetAllParts</c> would do. It must not be what looks them up, nor may
/// anything throw in a loop over it. Compiled ahead of time for the browser, it returns each part with the
/// runtime's record of its own call left behind (https://github.com/dotnet/runtime/issues/134743), and an
/// exception thrown before the loop ends follows that record: the page froze, or the runtime stopped. So a
/// file missing a picture, which Morph opens without it, and one it means to refuse both took the app down.
/// The SDK's own loops over <c>GetAllParts</c>, once every part has been looked up here, throw nothing.
/// </remarks>
static class NamedParts
{
    /// <summary>Every part of a package, each once, a part before those it refers to.</summary>
    public static List<OpenXmlPart> Find(OpenXmlPackage package)
    {
        var parts = new List<OpenXmlPart>();
        var found = new HashSet<OpenXmlPart>();
        Add(package);
        // Not a foreach: Add puts the parts it finds on the end of the list this goes through
        // ReSharper disable once ForCanBeConvertedToForeach
        for (var i = 0; i < parts.Count; i++)
        {
            Add(parts[i]);
        }

        return parts;

        void Add(OpenXmlPartContainer container)
        {
            foreach (var pair in container.Parts)
            {
                if (found.Add(pair.OpenXmlPart))
                {
                    parts.Add(pair.OpenXmlPart);
                }
            }
        }
    }
}
