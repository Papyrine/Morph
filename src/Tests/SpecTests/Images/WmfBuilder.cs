/// <summary>A WMF built record by record, with a placeable header when it is given a box.</summary>
sealed class WmfBuilder
{
    readonly List<byte> records = [];

    public WmfBuilder Record(ushort function, params int[] words)
    {
        records.AddRange(BitConverter.GetBytes((uint) (3 + words.Length)));
        records.AddRange(BitConverter.GetBytes(function));
        records.AddRange(Words(words));
        return this;
    }

    public WmfBuilder Window(int left, int top, int width, int height) =>
        Record(0x020B, top, left)
            .Record(0x020C, height, width);

    /// <summary>A red brush and a pen that draws nothing, in the object table's first two slots.</summary>
    public WmfBuilder RedFill() =>
        Record(0x02FA, 5, 0, 0, 0, 0)
            .Record(0x012D, 0)
            .Record(0x02FC, 0, 0x00FF, 0, 0)
            .Record(0x012D, 1);

    public WmfBuilder Rectangle(int left, int top, int right, int bottom) =>
        Record(0x041B, bottom, right, top, left);

    /// <param name="box">The placeable header's box; there is no such header without one.</param>
    /// <param name="perInch">How many of the box's units there are to the inch.</param>
    public byte[] Build((int Left, int Top, int Right, int Bottom)? box = null, int perInch = 1440)
    {
        Record(0);
        List<byte> file = [];
        if (box is { } frame)
        {
            file.AddRange(BitConverter.GetBytes(0x9AC6CDD7u));
            file.AddRange(Words(0, frame.Left, frame.Top, frame.Right, frame.Bottom, perInch, 0, 0, 0));
        }

        file.AddRange(Words(1, 9, 0x0300));
        file.AddRange(BitConverter.GetBytes((uint) (9 + records.Count / 2)));
        file.AddRange(Words(16));
        file.AddRange(BitConverter.GetBytes(0u));
        file.AddRange(Words(0));
        return [.. file, .. records];
    }

    static IEnumerable<byte> Words(params int[] values) =>
        values.SelectMany(_ => BitConverter.GetBytes((short) _));
}
