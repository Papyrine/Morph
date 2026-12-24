/// <summary>
/// Where a floating VML shape stands and how the text goes round it (<see cref="OlePreviewParser.Float"/>).
/// What it is aligned by is as <see cref="AnchorPositioning.AlignedAcross"/>.
/// </summary>
sealed record VmlFloat(
    double HorizontalPositionPoints,
    double VerticalPositionPoints,
    HorizontalAnchor HorizontalAnchor,
    VerticalAnchor VerticalAnchor,
    bool BehindText,
    uint RelativeHeight,
    WrapType WrapType,
    WrapTextSide WrapTextSide,
    double WrapDistanceLeftPoints,
    double WrapDistanceTopPoints,
    double WrapDistanceRightPoints,
    double WrapDistanceBottomPoints,
    double? AlignedAcross,
    double? AlignedDown);
