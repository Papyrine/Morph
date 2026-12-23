/// <summary>
/// An EMF built record by record, on a frame of 1000 by 1000 device units: one logical unit is one device
/// unit and a thousandth of the frame until a record says otherwise.
/// </summary>
sealed class EmfBuilder
{
    readonly List<byte> records = [];
    int count = 1;

    public EmfBuilder Record(uint type, params int[] values)
    {
        records.AddRange(BitConverter.GetBytes(type));
        records.AddRange(BitConverter.GetBytes(8 + values.Length * 4));
        records.AddRange(values.SelectMany(BitConverter.GetBytes));
        count++;
        return this;
    }

    /// <summary>A brush of one colour (a COLORREF, 0x00BBGGRR) and no pen.</summary>
    public EmfBuilder Fill(int color) =>
        Record(37, unchecked((int) 0x80000008))
            .Record(39, 1, 0, color, 0)
            .Record(37, 1);

    public EmfBuilder Rectangle(int left, int top, int right, int bottom) =>
        Record(43, left, top, right, bottom);

    /// <summary>A path bracket opened, and a closed square drawn into it.</summary>
    public EmfBuilder BeginPathWithSquare(int left, int top, int right, int bottom) =>
        Record(59)
            .Record(27, left, top)
            .Record(54, right, top)
            .Record(54, right, bottom)
            .Record(54, left, bottom)
            .Record(61);

    public byte[] Build()
    {
        Record(14, 0, 16, 20);
        List<byte> header =
        [
            // EMR_HEADER: its bounds in device units, its frame in hundredths of a millimetre, and the
            // reference device's 1000 pixels over 250 millimetres.
            .. Ints(1, 108, 0, 0, 999, 999, 0, 0, 25000, 25000, 0x464D4520, 0x10000, 108 + records.Count, count, 2, 0, 0, 0),
            .. Ints(1000, 1000, 250, 250, 0, 0, 0, 250000, 250000)
        ];
        return [.. header, .. records];

        static IEnumerable<byte> Ints(params int[] values) =>
            values.SelectMany(BitConverter.GetBytes);
    }
}
