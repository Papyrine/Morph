/// <summary>A building block of the glossary that content controls name as their placeholder.</summary>
/// <param name="Blocks">The blocks it holds, to be copied.</param>
/// <param name="Size">
/// What a copy of them takes (<see cref="BindingBudget.SizeOf"/>), known before any control asks for one: any
/// number of controls can name the same placeholder, and it can be as long as the file likes.
/// </param>
sealed record PlaceholderPart(IReadOnlyList<OpenXmlElement> Blocks, long Size);
