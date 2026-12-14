/// <summary>Which tracked change a run is part of, if any (<see cref="RunProperties.Revision"/>).</summary>
enum TrackedRevision
{
    None,

    /// <summary>Text a tracked change inserted (<c>w:ins</c>, <c>w:moveTo</c>).</summary>
    Inserted,

    /// <summary>Text a tracked change deleted (<c>w:del</c>, <c>w:moveFrom</c>).</summary>
    Deleted
}
