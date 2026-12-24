namespace Morph;

/// <summary>The parts of a table its style can give a look of their own, named and ordered as OOXML has them.</summary>
[Flags]
enum RtfTableParts
{
    None = 0,
    Band1Horz = 1,
    Band2Horz = 2,
    Band1Vert = 4,
    Band2Vert = 8,
    FirstCol = 16,
    LastCol = 32,
    FirstRow = 64,
    LastRow = 128,
    NeCell = 256,
    NwCell = 512,
    SeCell = 1024,
    SwCell = 2048
}
