namespace Morph;

/// <summary>What <see cref="RtfReader"/> has read.</summary>
enum RtfToken
{
    /// <summary>The end of the file.</summary>
    End,

    /// <summary>An opening brace.</summary>
    Open,

    /// <summary>A closing brace.</summary>
    Close,

    /// <summary>A control word, or a control symbol by its one character.</summary>
    Word,

    /// <summary>Characters of text, in some code page.</summary>
    Text,

    /// <summary>One byte of text written as <c>\'hh</c>.</summary>
    Byte,

    /// <summary>Bytes given as they are (<c>\bin</c>).</summary>
    Binary
}
