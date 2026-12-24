/// <summary>
/// Reads a Windows metafile — an EMF ([MS-EMF]) or a WMF ([MS-WMF], with or without its placeable
/// header) — into a <see cref="MetafileDrawing"/>. It plays the records a chart or a diagram is drawn
/// with: polygons, polylines, Béziers, rectangles and ellipses, paths, the pens, brushes and fonts they
/// are drawn with, text, and the clips they are cut to. What it does not play — bitmaps
/// (<c>StretchDIBits</c>), raster operations, EMF+ records — it skips, so a picture made of them comes out
/// with them missing rather than wrong.
///
/// Points are mapped as GDI maps them: the world transform (EMF), then the window to the viewport for
/// the map mode, to device units; then the frame the header gives the picture (EMF <c>rclFrame</c> in
/// device units, a WMF's placeable bounding box or else its first window) becomes the unit square. A WMF
/// is played as it is into a box: the frame is its viewport, and each window it sets is stretched over
/// it. MS Graph's charts, which a legacy PowerPoint OLE object keeps only as such a preview, are an
/// anisotropic window onto device units, drawn in polygons, polylines and <c>ExtTextOutW</c>.
///
/// Word 16 and PowerPoint 16 cut the picture at its frame, and clip as GDI does but for four things, which
/// are done here as they do them (147 metafiles drawn by both as pictures and as the previews of embedded
/// objects, 2026-12-24): <c>IntersectClipRect</c> passes over a rectangle whose
/// right is not past its left, or whose bottom is not past its top, as the record states them;
/// <c>ExcludeClipRect</c> takes its rectangle in device units, whatever the window and the world transform
/// make of a point; a clip on a path that was never made, or has nothing in it, is passed over; and one on a
/// path still open leaves it open, with all that is drawn after going into it. Word alone passes over
/// <c>SetMetaRgn</c>, and so does this. Word exports the preview of an embedded object through another player,
/// whose clip starts out empty rather than whole: with nothing clipped to before it an
/// <c>ExcludeClipRect</c> there leaves none of the drawing, and that is not done here.
///
/// A damaged file gives what was drawn before the damage, and never throws.
/// </summary>
static class MetafileReader
{
    const uint emfSignature = 0x464D4520;
    const uint placeableKey = 0x9AC6CDD7;

    // SetPolyFillMode's WINDING; the other mode is ALTERNATE, 1.
    const uint winding = 2;

    // SetMapMode's two modes whose extents a file sets.
    const uint isotropic = 7;
    const uint anisotropic = 8;

    // How far off a point can be, in device units, and still be drawn: GDI draws a shape that runs to 2^28
    // and not one that runs to 2^30 (probed 2026-12-24).
    const double reach = 1 << 28;

    // How many edges working out the clips of a file may pass, going down each region a level at a time.
    // One that would take more is passed over, and what it would have cut off is drawn.
    const int mostClipWork = 5_000_000;

    // How many figures the clips of a drawing may hold between them, counted again each time it goes from
    // one clip to another. Past that, a clip is the box it stands in.
    const int mostClipFigures = 100_000;

    // The part of the frame's longer side an item may run out of it by and be left whole: a rule along its
    // edge has half its width outside.
    const double slack = 1 / 500.0;

    // SelectClipPath's and ExtSelectClipRgn's modes that are not worked out by MetafileRegion.Combine, which
    // takes the others: 1 for both, 3 for either alone, 4 for the clip without the region.
    const uint either = 2;
    const uint instead = 5;

    // ExtTextOut's ETO_CLIPPED.
    const uint clipped = 4;

    // The pixels to the inch a WMF's regions are measured in (see Player.Pixels).
    const double screenDpi = 96;

    // A LOGFONT's character set whose bytes are the places of a symbol font's glyphs.
    const byte symbolCharacterSet = 2;

    // Code page 1252 from 0x80 to 0x9F, where it is not Latin-1: the quotes, the dashes, the euro and the
    // rest. The five bytes it does not use stay the control characters they are there.
    const string windows1252 = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

    /// <summary>The drawing in <paramref name="data"/>; null when it is neither format, or draws nothing.</summary>
    public static MetafileDrawing? Read(byte[] data)
    {
        var player = new Player();
        try
        {
            if (data.Length >= 44 &&
                BitConverter.ToUInt32(data, 0) == 1 &&
                BitConverter.ToUInt32(data, 40) == emfSignature)
            {
                player.PlayEmf(data);
            }
            else if (data.Length >= 18)
            {
                player.PlayWmf(data);
            }
        }
        catch (Exception exception) when (exception is ArgumentException or IndexOutOfRangeException or OverflowException)
        {
            // A damaged header or EMF record ends the playing, as it does in GDI and GDI+, which keep what
            // was drawn before it (probed 2026-12-24).
        }

        return player.Finish();
    }

    sealed record Pen(string? ColorHex, double Width);

    sealed record Brush(string? ColorHex);

    sealed record Font(string Family, double Height, bool Bold, bool Italic, bool Underline, double Degrees, bool Symbol = false);

    // An affine transform: x' = M11 x + M21 y + Dx, y' = M12 x + M22 y + Dy.
    readonly record struct Transform(double M11, double M12, double M21, double M22, double Dx, double Dy)
    {
        public static Transform Identity => new(1, 0, 0, 1, 0, 0);

        public (double X, double Y) Apply(double x, double y) =>
            (M11 * x + M21 * y + Dx, M12 * x + M22 * y + Dy);

        // This transform followed by the other.
        public Transform Then(Transform other) =>
            new(
                M11 * other.M11 + M12 * other.M21,
                M11 * other.M12 + M12 * other.M22,
                M21 * other.M11 + M22 * other.M21,
                M21 * other.M12 + M22 * other.M22,
                Dx * other.M11 + Dy * other.M21 + other.Dx,
                Dx * other.M12 + Dy * other.M22 + other.Dy);
    }

    // What SaveDC keeps and RestoreDC brings back.
    sealed record State
    {
        public Pen Pen { get; init; } = new("000000", 0);

        public Brush Brush { get; init; } = new("FFFFFF");

        public Font Font { get; init; } = new("Arial", 12, false, false, false, 0);

        // ALTERNATE, the mode a device context starts in, and not WINDING.
        public bool EvenOdd { get; init; } = true;

        public string TextColor { get; init; } = "000000";

        public uint TextAlign { get; init; }

        public uint MapMode { get; init; } = 1;

        public (double X, double Y) WindowOrigin { get; init; }

        public (double X, double Y) WindowExtent { get; init; } = (1, 1);

        public (double X, double Y) ViewportOrigin { get; init; }

        public (double X, double Y) ViewportExtent { get; init; } = (1, 1);

        public Transform World { get; init; } = Transform.Identity;

        public (double X, double Y) Position { get; init; }

        /// <summary>What is clipped to within the frame, null when nothing is.</summary>
        public MetafileRegion? Clip { get; init; }
    }

    sealed class Player
    {
        State state = new();
        readonly Stack<State> saved = new();
        readonly Dictionary<uint, object> objects = [];
        readonly List<(MetafileItem Item, MetafileRegion? Clip)> items = [];
        int clipWork = mostClipWork;

        // A WMF names no slot when it makes an object, so which slots are free is kept track of here.
        readonly PriorityQueue<uint, uint> freedSlots = new();
        uint slotsUsed;

        // The frame, in device units, that becomes the unit square.
        double frameLeft;
        double frameTop;
        double frameWidth = 1;
        double frameHeight = 1;

        // The device an EMF was recorded on, which its frame and its map modes are measured by.
        (double X, double Y) devicePixels = (96, 96);
        (double X, double Y) deviceMillimetres = (25.4, 25.4);

        // The path being drawn into between BeginPath and EndPath, null outside them, and the one EndPath
        // left for a record that fills, strokes or clips to it.
        List<List<(double X, double Y)>>? path;
        List<List<(double X, double Y)>>? endedPath;
        bool pathClosed;

        // Whether a WMF has its frame, and whether its window is still the placeable box, not one it set.
        bool wmfFramed;
        bool windowIsBox;

        // How many of a WMF's units a pixel of the screen is, and where its box starts in them.
        double unitsPerPixel = 1;
        (double X, double Y) boxOrigin;

        public MetafileDrawing? Finish()
        {
            if (frameWidth <= 0 ||
                frameHeight <= 0)
            {
                return null;
            }

            var drawn = new List<MetafileItem>();
            var cuts = new Dictionary<MetafileRegion, (MetafileRegion? Region, MetafileClip Clip)>(ReferenceEqualityComparer.Instance);
            var frame = MetafileRegion.Rectangle(frameLeft, frameTop, frameLeft + frameWidth, frameTop + frameHeight);
            var frameClip = Normalize(frame);
            var margin = Math.Max(frameWidth, frameHeight) * slack;
            MetafileClip? previous = null;
            var figures = 0;
            foreach (var (item, region) in items)
            {
                if (!WithinReach(item))
                {
                    continue;
                }

                var (left, top, right, bottom) = Extent(item);
                MetafileClip? clip = null;
                if (region != null &&
                    Cut(region) is {Region: { } cut} known)
                {
                    if (cut.Count == 0 ||
                        (item is MetafilePath && (left > cut.Right || right < cut.Left || top > cut.Bottom || bottom < cut.Top)))
                    {
                        continue;
                    }

                    clip = cut.Contains(left, top, right, bottom) ? null : known.Clip;
                }
                else if (item is MetafilePath && (left > frame.Right || right < frame.Left || top > frame.Bottom || bottom < frame.Top))
                {
                    continue;
                }
                else if (left < frame.Left - margin || right > frame.Right + margin || top < frame.Top - margin || bottom > frame.Bottom + margin)
                {
                    clip = frameClip;
                }

                if (clip is {Figures: { } parts} &&
                    !ReferenceEquals(clip, previous))
                {
                    figures += parts.Count;
                    if (figures > mostClipFigures)
                    {
                        clip = clip with
                        {
                            Figures = null
                        };
                    }
                }

                previous = clip;
                drawn.Add(Normalize(item) with
                {
                    Clip = clip
                });
            }

            if (drawn.Count == 0)
            {
                return null;
            }

            return new(drawn)
            {
                Aspect = frameWidth / frameHeight
            };

            // What a region leaves of the frame: null for one that leaves all of it.
            (MetafileRegion? Region, MetafileClip Clip) Cut(MetafileRegion region)
            {
                if (cuts.TryGetValue(region, out var known))
                {
                    return known;
                }

                if (region.Contains(frame.Left + margin, frame.Top + margin, frame.Right - margin, frame.Bottom - margin))
                {
                    known = (null, frameClip);
                }
                else
                {
                    var inside = region;
                    if (region.Left < frame.Left || region.Right > frame.Right || region.Top < frame.Top || region.Bottom > frame.Bottom)
                    {
                        inside = region.Combine(frame, 1, ref clipWork) ??
                                 MetafileRegion.Rectangle(Math.Max(region.Left, frame.Left), Math.Max(region.Top, frame.Top), Math.Min(region.Right, frame.Right), Math.Min(region.Bottom, frame.Bottom));
                    }

                    known = (inside, Normalize(inside));
                }

                cuts[region] = known;
                return known;
            }
        }

        // The box an item is drawn in, in device units. How far a text runs is not known here: about six
        // tenths of its size to a letter, and from eight tenths above its baseline to two below.
        static (double Left, double Top, double Right, double Bottom) Extent(MetafileItem item)
        {
            if (item is MetafilePath path)
            {
                var points = path.Figures.SelectMany(_ => _).ToList();
                var around = path.LineHex == null ? 0 : path.LineWidth / 2;
                return (points.Min(_ => _.X) - around, points.Min(_ => _.Y) - around, points.Max(_ => _.X) + around, points.Max(_ => _.Y) + around);
            }

            var text = (MetafileText) item;
            var length = text.Text.Length * text.Size * 0.6;
            var start = text.Horizontal switch
            {
                MetafileTextAlign.Centre => -length / 2,
                MetafileTextAlign.Right => -length,
                _ => 0
            };
            var baseline = text.Vertical switch
            {
                MetafileTextBaseline.Top => text.Size * 0.9,
                MetafileTextBaseline.Bottom => -text.Size * 0.25,
                _ => 0
            };
            var (above, below) = (baseline - text.Size * 0.8, baseline + text.Size * 0.2);

            // Turned anticlockwise about its point, down a page whose y runs down.
            var (sine, cosine) = Math.SinCos(text.Degrees * Math.PI / 180);
            (double X, double Y)[] corners =
            [
                .. new[]
                {
                    (Along: start, Down: above),
                    (Along: start + length, Down: above),
                    (Along: start, Down: below),
                    (Along: start + length, Down: below)
                }.Select(_ => (text.X + _.Along * cosine + _.Down * sine, text.Y - _.Along * sine + _.Down * cosine))
            ];
            return (corners.Min(_ => _.X), corners.Min(_ => _.Y), corners.Max(_ => _.X), corners.Max(_ => _.Y));
        }

        static bool WithinReach(MetafileItem item) =>
            item switch
            {
                MetafilePath path => WithinReach(path.LineWidth) &&
                                     path.Figures.All(_ => _.All(point => WithinReach(point.X) && WithinReach(point.Y))),
                MetafileText text => WithinReach(text.X) && WithinReach(text.Y) && WithinReach(text.Size),
                _ => true
            };

        // Not for an infinity, nor what is no number.
        static bool WithinReach(double value) =>
            Math.Abs(value) <= reach;

        (double X, double Y) Unit((double X, double Y) point) =>
            ((point.X - frameLeft) / frameWidth, (point.Y - frameTop) / frameHeight);

        MetafileClip Normalize(MetafileRegion region)
        {
            var (left, top) = Unit((region.Left, region.Top));
            var (right, bottom) = Unit((region.Right, region.Bottom));
            return new(left, top, right, bottom, region.IsBox() ? null : [.. region.Figures().Select(figure => (IReadOnlyList<(double X, double Y)>) [.. figure.Select(Unit)])]);
        }

        // Device units to the unit square; sizes and widths to fractions of the frame's height.
        MetafileItem Normalize(MetafileItem item) =>
            item switch
            {
                MetafilePath path => path with
                {
                    Figures = [.. path.Figures.Select(figure => (IReadOnlyList<(double X, double Y)>) [.. figure.Select(Unit)])],
                    LineWidth = path.LineWidth / frameHeight
                },
                MetafileText text => text with
                {
                    X = (text.X - frameLeft) / frameWidth,
                    Y = (text.Y - frameTop) / frameHeight,
                    Size = text.Size / frameHeight
                },
                _ => item
            };

        // A logical point in device units: the world transform, then the window onto the viewport.
        (double X, double Y) Device(double x, double y)
        {
            var (worldX, worldY) = state.World.Apply(x, y);
            var (scaleX, scaleY) = PageScale();
            return ((worldX - state.WindowOrigin.X) * scaleX + state.ViewportOrigin.X, (worldY - state.WindowOrigin.Y) * scaleY + state.ViewportOrigin.Y);
        }

        // How far one logical unit runs in device units, along x and along y: the window's extent onto the
        // viewport's, neither of which is ever 0.
        (double X, double Y) PageScale() =>
            (state.ViewportExtent.X / state.WindowExtent.X, state.ViewportExtent.Y / state.WindowExtent.Y);

        // Each mode sets the extents it maps by, but for MM_ANISOTROPIC, which keeps the ones it finds.
        void SetMapMode(uint mode)
        {
            // The logical units to a millimetre: MM_LOMETRIC, MM_HIMETRIC, MM_LOENGLISH, MM_HIENGLISH and
            // MM_TWIPS. MM_ISOTROPIC starts as MM_LOMETRIC does.
            double units;
            switch (mode)
            {
                case 1:
                    state = state with
                    {
                        MapMode = mode,
                        WindowExtent = (1, 1),
                        ViewportExtent = (1, 1)
                    };
                    return;
                case 2 or 7:
                    units = 10;
                    break;
                case 3:
                    units = 100;
                    break;
                case 4:
                    units = 100 / 25.4;
                    break;
                case 5:
                    units = 1000 / 25.4;
                    break;
                case 6:
                    units = 1440 / 25.4;
                    break;
                case anisotropic:
                    state = state with
                    {
                        MapMode = mode
                    };
                    return;
                default:
                    return;
            }

            // The whole device, in millimetres onto pixels, with y up.
            state = state with
            {
                MapMode = mode,
                WindowExtent = (deviceMillimetres.X * units, deviceMillimetres.Y * units),
                ViewportExtent = (devicePixels.X, -devicePixels.Y)
            };
        }

        // SetWindowExtEx and SetViewportExtEx, which do nothing in a mode of fixed units, or with a 0.
        void SetExtents((double X, double Y) window, (double X, double Y) viewport)
        {
            if (state.MapMode is not (isotropic or anisotropic) ||
                window.X == 0 ||
                window.Y == 0 ||
                viewport.X == 0 ||
                viewport.Y == 0)
            {
                return;
            }

            // MM_ISOTROPIC cuts the viewport to where a logical unit is as long down the device as it is
            // across. It is cut again with each extent that is set, so which was set first shows.
            if (state.MapMode == isotropic)
            {
                var across = Math.Abs(viewport.X / window.X) * deviceMillimetres.X / devicePixels.X;
                var down = Math.Abs(viewport.Y / window.Y) * deviceMillimetres.Y / devicePixels.Y;
                viewport = across > down
                    ? (viewport.X * down / across, viewport.Y)
                    : (viewport.X, viewport.Y * across / down);
            }

            state = state with
            {
                WindowExtent = window,
                ViewportExtent = viewport
            };
        }

        // A logical length in device units: its run along x and along y, averaged.
        double DeviceLength(double length)
        {
            var origin = Device(0, 0);
            var alongX = Device(length, 0);
            var alongY = Device(0, length);
            return (Distance(origin, alongX) + Distance(origin, alongY)) / 2;
        }

        // A logical height (a font's) in device units, along y.
        double DeviceHeight(double height) =>
            Distance(Device(0, 0), Device(0, height));

        static double Distance((double X, double Y) from, (double X, double Y) to) =>
            Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));

        // A COLORREF: 0x00BBGGRR.
        static string Color(uint value) =>
            $"{value & 0xFF:X2}{(value >> 8) & 0xFF:X2}{(value >> 16) & 0xFF:X2}";

        // Draws figures with the current pen and brush, or adds them to the open path.
        void Draw(List<List<(double X, double Y)>> figures, bool closed, bool fill = true, bool stroke = true)
        {
            if (path != null)
            {
                path.AddRange(figures);
                pathClosed |= closed;
                return;
            }

            var fillHex = closed && fill ? state.Brush.ColorHex : null;
            var lineHex = stroke ? state.Pen.ColorHex : null;
            if (fillHex == null && lineHex == null)
            {
                return;
            }

            List<IReadOnlyList<(double X, double Y)>> drawn = [.. figures.Where(_ => _.Count >= 2)];
            if (drawn.Count == 0)
            {
                return;
            }

            // A zero-width pen is a cosmetic one, a single device pixel wide.
            var width = state.Pen.Width > 0 ? DeviceLength(state.Pen.Width) : 1;
            items.Add((new MetafilePath(drawn, closed, fillHex, lineHex, width, fillHex != null && state.EvenOdd), state.Clip));
        }

        // Clips to a region too, by one of the modes of ExtSelectClipRgn and SelectClipPath. A null region is
        // one that takes too much to work out, and is passed over.
        void Clip(MetafileRegion? region, uint mode)
        {
            if (region == null ||
                mode is < 1 or > instead ||
                (mode == either && state.Clip == null))
            {
                return;
            }

            var clip = region;
            if (mode != instead &&
                (mode != 1 || state.Clip != null))
            {
                clip = (state.Clip ?? MetafileRegion.Rectangle(-reach, -reach, reach, reach)).Combine(region, mode, ref clipWork);
            }

            if (clip != null)
            {
                state = state with
                {
                    Clip = clip
                };
            }
        }

        // The inside of figures in device units, null for one GDI could not reach.
        MetafileRegion? Region(IReadOnlyList<IReadOnlyList<(double X, double Y)>> figures, bool evenOdd) =>
            figures.All(_ => _.All(point => WithinReach(point.X) && WithinReach(point.Y)))
                ? MetafileRegion.Inside(figures, evenOdd, ref clipWork)
                : null;

        // A logical rectangle as the transforms put it on the device, null for one with no inside.
        MetafileRegion? LogicalBox(double left, double top, double right, double bottom) =>
            left < right && top < bottom ? Region([DeviceFigure([(left, top), (right, top), (right, bottom), (left, bottom)])], true) : null;

        // A rectangle in the units of the device itself, whichever way round it is given.
        static MetafileRegion DeviceBox((double X, double Y) from, (double X, double Y) to) =>
            MetafileRegion.Rectangle(Math.Min(from.X, to.X), Math.Min(from.Y, to.Y), Math.Max(from.X, to.X), Math.Max(from.Y, to.Y));

        // OffsetClipRgn, by a logical distance.
        void OffsetClip(double across, double down)
        {
            var origin = Device(0, 0);
            var to = Device(across, down);
            if (state.Clip?.Moved(to.X - origin.X, to.Y - origin.Y, ref clipWork) is { } clip)
            {
                state = state with
                {
                    Clip = clip
                };
            }
        }

        // SelectClipPath, which uses up the path, unless that is still open or was never made.
        void ClipToPath(uint mode)
        {
            if (path != null ||
                endedPath is not {Count: > 0} figures)
            {
                return;
            }

            endedPath = null;
            Clip(Region(figures, state.EvenOdd), mode);
        }

        // The path a record fills or strokes, which uses it up. One whose bracket was never ended is ended by
        // the record.
        List<List<(double X, double Y)>> TakePath()
        {
            var taken = path ?? endedPath ?? [];
            path = null;
            endedPath = null;
            return taken;
        }

        // The rectangle is what ETO_CLIPPED cuts it to, in logical units.
        void Text(double x, double y, string text, (double Left, double Top, double Right, double Bottom)? within = null)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return;
            }

            var (deviceX, deviceY) = Device(x, y);
            var font = state.Font;

            // A negative height is the em; a positive one the cell, of which the em is about seven eighths.
            var size = font.Height < 0 ? DeviceHeight(-font.Height) : DeviceHeight(font.Height) * 0.875;
            if (size <= 0)
            {
                size = DeviceHeight(12);
            }

            var horizontal = (state.TextAlign & 6) switch
            {
                6 => MetafileTextAlign.Centre,
                2 => MetafileTextAlign.Right,
                _ => MetafileTextAlign.Left
            };
            var vertical = (state.TextAlign & 24) switch
            {
                24 => MetafileTextBaseline.Baseline,
                8 => MetafileTextBaseline.Bottom,
                _ => MetafileTextBaseline.Top
            };

            // A y axis that runs up (a fixed map mode, a flipped viewport) turns the escapement round.
            var degrees = PageScale().Y < 0 ? -font.Degrees : font.Degrees;
            var clip = state.Clip;
            if (within is { } rectangle &&
                LogicalBox(rectangle.Left, rectangle.Top, rectangle.Right, rectangle.Bottom) is { } box)
            {
                clip = clip == null ? box : clip.Combine(box, 1, ref clipWork) ?? clip;
            }

            items.Add((new MetafileText(text, deviceX, deviceY, font.Family, size, font.Bold, font.Italic, font.Underline, state.TextColor, horizontal, vertical, degrees), clip));
        }

        static Font ReadFont(double height, double escapement, int weight, bool italic, bool underline, byte characterSet, string face) =>
            new(string.IsNullOrWhiteSpace(face) ? "Arial" : face, height, weight >= 600, italic, underline, escapement / 10, characterSet == symbolCharacterSet);

        // Text drawn a byte to a letter. Code page 1252 stands for every character set but the symbol one:
        // the others' tables would weigh on the browser's download for pictures that hardly name them.
        string EightBit(ReadOnlySpan<byte> bytes) =>
            state.Font.Symbol ? Encoding.Latin1.GetString(bytes) : Windows1252(bytes);

        static string Windows1252(ReadOnlySpan<byte> bytes)
        {
            var text = new StringBuilder(bytes.Length);
            foreach (var value in bytes)
            {
                text.Append(value is >= 0x80 and <= 0x9F ? windows1252[value - 0x80] : (char) value);
            }

            return text.ToString();
        }

        void Select(uint index)
        {
            if ((index & 0x80000000) != 0)
            {
                // A stock object.
                switch (index & 0x7FFFFFFF)
                {
                    case 0:
                        state = state with
                        {
                            Brush = new("FFFFFF")
                        };
                        break;
                    case 1:
                        state = state with
                        {
                            Brush = new("C0C0C0")
                        };
                        break;
                    case 2:
                        state = state with
                        {
                            Brush = new("808080")
                        };
                        break;
                    case 3:
                        state = state with
                        {
                            Brush = new("404040")
                        };
                        break;
                    case 4:
                        state = state with
                        {
                            Brush = new("000000")
                        };
                        break;
                    case 5:
                        state = state with
                        {
                            Brush = new(null)
                        };
                        break;
                    case 6:
                        state = state with
                        {
                            Pen = new("FFFFFF", 0)
                        };
                        break;
                    case 7:
                        state = state with
                        {
                            Pen = new("000000", 0)
                        };
                        break;
                    case 8:
                        state = state with
                        {
                            Pen = new(null, 0)
                        };
                        break;
                    case >= 10 and <= 17:
                        state = state with
                        {
                            Font = new("Arial", 12, false, false, false, 0)
                        };
                        break;
                }

                return;
            }

            switch (objects.GetValueOrDefault(index))
            {
                case Pen pen:
                    state = state with
                    {
                        Pen = pen
                    };
                    break;
                case Brush brush:
                    state = state with
                    {
                        Brush = brush
                    };
                    break;
                case Font font:
                    state = state with
                    {
                        Font = font
                    };
                    break;
            }
        }

        void Save() =>
            saved.Push(state);

        void Restore(int which)
        {
            // A negative index counts back from the latest save; a positive one is an absolute level.
            var count = which < 0 ? -which : saved.Count - which + 1;
            for (var index = 0; index < count && saved.Count > 0; index++)
            {
                state = saved.Pop();
            }
        }

        // A cubic Bézier through its control points, as straight segments.
        static void Bezier(List<(double X, double Y)> figure, (double X, double Y) start, (double X, double Y) control1, (double X, double Y) control2, (double X, double Y) end)
        {
            const int steps = 12;
            for (var step = 1; step <= steps; step++)
            {
                var t = (double) step / steps;
                var u = 1 - t;
                figure.Add((
                    u * u * u * start.X + 3 * u * u * t * control1.X + 3 * u * t * t * control2.X + t * t * t * end.X,
                    u * u * u * start.Y + 3 * u * u * t * control1.Y + 3 * u * t * t * control2.Y + t * t * t * end.Y));
            }
        }

        static List<(double X, double Y)> Ellipse(double left, double top, double right, double bottom)
        {
            var centreX = (left + right) / 2;
            var centreY = (top + bottom) / 2;
            return [.. Enumerable.Range(0, 48).Select(_ => (centreX + (right - left) / 2 * Math.Cos(_ * Math.PI / 24), centreY + (bottom - top) / 2 * Math.Sin(_ * Math.PI / 24)))];
        }

        List<(double X, double Y)> DeviceFigure(IEnumerable<(double X, double Y)> logical) =>
            [.. logical.Select(_ => Device(_.X, _.Y))];

        public void PlayEmf(byte[] data)
        {
            // EMR_HEADER: the frame in hundredths of a millimetre, and the reference device's size in
            // pixels and millimetres, which turn it into device units.
            var frame = (L: BitConverter.ToInt32(data, 24), T: BitConverter.ToInt32(data, 28), R: BitConverter.ToInt32(data, 32), B: BitConverter.ToInt32(data, 36));
            var pixels = (X: BitConverter.ToInt32(data, 72), Y: BitConverter.ToInt32(data, 76));
            var millimetres = (X: BitConverter.ToInt32(data, 80), Y: BitConverter.ToInt32(data, 84));
            if (pixels is {X: > 0, Y: > 0} &&
                millimetres is {X: > 0, Y: > 0})
            {
                devicePixels = pixels;
                deviceMillimetres = millimetres;
            }

            var pixelsPerMillimetreX = devicePixels.X / deviceMillimetres.X;
            var pixelsPerMillimetreY = devicePixels.Y / deviceMillimetres.Y;
            frameLeft = frame.L / 100.0 * pixelsPerMillimetreX;
            frameTop = frame.T / 100.0 * pixelsPerMillimetreY;
            frameWidth = (frame.R - frame.L) / 100.0 * pixelsPerMillimetreX;
            frameHeight = (frame.B - frame.T) / 100.0 * pixelsPerMillimetreY;
            if (frameWidth <= 0 || frameHeight <= 0)
            {
                // No frame: the bounds of what is drawn, in device units, stand in.
                frameLeft = BitConverter.ToInt32(data, 8);
                frameTop = BitConverter.ToInt32(data, 12);
                frameWidth = BitConverter.ToInt32(data, 16) - frameLeft;
                frameHeight = BitConverter.ToInt32(data, 20) - frameTop;
            }

            var offset = 0;
            while (offset + 8 <= data.Length)
            {
                var type = BitConverter.ToUInt32(data, offset);
                var size = BitConverter.ToInt32(data, offset + 4);
                if (size < 8 || size > data.Length - offset)
                {
                    break;
                }

                if (type == 14)
                {
                    break;
                }

                PlayEmfRecord(data, offset, type, size);
                offset += size;
            }
        }

        // Everything is read from within the record: a count or an offset that leads out of it throws, and
        // before anything is allocated for it. A polygon of 2 billion points in a file of 168 bytes made the
        // conversion throw OutOfMemoryException.
        void PlayEmfRecord(byte[] data, int at, uint type, int size)
        {
            ReadOnlySpan<byte> Bytes(int offset, int count, int width = 1) => data.AsSpan(at, size).Slice(offset, checked(count * width));
            int I32(int offset) => BinaryPrimitives.ReadInt32LittleEndian(Bytes(offset, 4));
            uint U32(int offset) => BinaryPrimitives.ReadUInt32LittleEndian(Bytes(offset, 4));
            float F32(int offset) => BinaryPrimitives.ReadSingleLittleEndian(Bytes(offset, 4));

            // Points from offset on: count of them, 32-bit or 16-bit pairs.
            List<(double X, double Y)> Points(int offset, int count, bool small)
            {
                var pairs = Bytes(offset, count, small ? 4 : 8);
                var points = new List<(double X, double Y)>(count);
                for (var index = 0; index < count; index++)
                {
                    points.Add(small
                        ? (BinaryPrimitives.ReadInt16LittleEndian(pairs[(index * 4)..]), BinaryPrimitives.ReadInt16LittleEndian(pairs[(index * 4 + 2)..]))
                        : (BinaryPrimitives.ReadInt32LittleEndian(pairs[(index * 8)..]), BinaryPrimitives.ReadInt32LittleEndian(pairs[(index * 8 + 4)..])));
                }

                return points;
            }

            switch (type)
            {
                case 9:
                    SetExtents((I32(8), I32(12)), state.ViewportExtent);
                    break;
                case 10:
                    state = state with
                    {
                        WindowOrigin = (I32(8), I32(12))
                    };
                    break;
                case 11:
                    SetExtents(state.WindowExtent, (I32(8), I32(12)));
                    break;
                case 12:
                    state = state with
                    {
                        ViewportOrigin = (I32(8), I32(12))
                    };
                    break;
                case 17:
                    SetMapMode(U32(8));
                    break;
                case 19:
                    state = state with
                    {
                        EvenOdd = U32(8) != winding
                    };
                    break;
                case 22:
                    state = state with
                    {
                        TextAlign = U32(8)
                    };
                    break;
                case 24:
                    state = state with
                    {
                        TextColor = Color(U32(8))
                    };
                    break;
                case 33:
                    Save();
                    break;
                case 34:
                    Restore(I32(8));
                    break;
                case 35:
                    state = state with
                    {
                        World = new(F32(8), F32(12), F32(16), F32(20), F32(24), F32(28))
                    };
                    break;
                case 36:
                {
                    var transform = new Transform(F32(8), F32(12), F32(16), F32(20), F32(24), F32(28));
                    state = state with
                    {
                        World = U32(32) switch
                        {
                            1 => Transform.Identity,
                            2 => transform.Then(state.World),
                            3 => state.World.Then(transform),
                            4 => transform,
                            _ => state.World
                        }
                    };
                    break;
                }
                case 38:
                    // A pen of style PS_NULL (5) draws nothing.
                    objects[U32(8)] = new Pen((U32(12) & 0xF) == 5 ? null : Color(U32(24)), I32(16));
                    break;
                case 95:
                    objects[U32(8)] = new Pen((U32(28) & 0xF) == 5 ? null : Color(U32(40)), U32(32));
                    break;
                case 39:
                    // BS_NULL (1) fills nothing; a hatch is drawn as its colour, which is what it mostly shows.
                    objects[U32(8)] = new Brush(U32(12) == 1 ? null : Color(U32(16)));
                    break;
                case 82:
                {
                    var face = Encoding.Unicode.GetString(Bytes(40, 64)).Split('\0')[0];
                    objects[U32(8)] = ReadFont(I32(12), I32(20), I32(28), Bytes(32, 1)[0] != 0, Bytes(33, 1)[0] != 0, Bytes(35, 1)[0], face);
                    break;
                }
                case 37:
                    Select(U32(8));
                    break;
                case 40:
                    objects.Remove(U32(8));
                    break;
                case 27:
                    state = state with
                    {
                        Position = (I32(8), I32(12))
                    };
                    path?.Add([Device(I32(8), I32(12))]);
                    break;
                case 54:
                {
                    var to = (X: (double) I32(8), Y: (double) I32(12));
                    if (path != null)
                    {
                        if (path.Count == 0)
                        {
                            path.Add([Device(state.Position.X, state.Position.Y)]);
                        }

                        path[^1].Add(Device(to.X, to.Y));
                    }
                    else
                    {
                        Draw([[Device(state.Position.X, state.Position.Y), Device(to.X, to.Y)]], false);
                    }

                    state = state with
                    {
                        Position = to
                    };
                    break;
                }
                case 3 or 4 or 86 or 87:
                {
                    var small = type is 86 or 87;
                    Draw([DeviceFigure(Points(28, I32(24), small))], type is 3 or 86);
                    break;
                }
                case 7 or 8 or 90 or 91:
                {
                    var small = type is 90 or 91;
                    var polygons = I32(24);
                    var pointsAt = 32 + Bytes(32, polygons, 4).Length;
                    var figures = new List<List<(double X, double Y)>>(polygons);
                    for (var index = 0; index < polygons; index++)
                    {
                        var count = I32(32 + index * 4);
                        figures.Add(DeviceFigure(Points(pointsAt, count, small)));
                        pointsAt += count * (small ? 4 : 8);
                    }

                    Draw(figures, type is 8 or 91);
                    break;
                }
                case 2 or 85:
                {
                    var points = Points(28, I32(24), type == 85);
                    if (points.Count >= 4)
                    {
                        var figure = new List<(double X, double Y)>
                        {
                            points[0]
                        };
                        for (var index = 1; index + 2 < points.Count; index += 3)
                        {
                            Bezier(figure, figure[^1], points[index], points[index + 1], points[index + 2]);
                        }

                        Draw([DeviceFigure(figure)], false);
                    }

                    break;
                }
                case 5 or 6 or 88 or 89:
                {
                    // From the current position, which they move on to their last point.
                    var points = Points(28, I32(24), type is 88 or 89);
                    if (points.Count == 0)
                    {
                        break;
                    }

                    var figure = new List<(double X, double Y)>
                    {
                        state.Position
                    };
                    if (type is 6 or 89)
                    {
                        figure.AddRange(points);
                    }
                    else
                    {
                        for (var index = 0; index + 2 < points.Count; index += 3)
                        {
                            Bezier(figure, figure[^1], points[index], points[index + 1], points[index + 2]);
                        }
                    }

                    state = state with
                    {
                        Position = points[^1]
                    };
                    if (path != null)
                    {
                        if (path.Count == 0)
                        {
                            path.Add([]);
                        }

                        path[^1].AddRange(DeviceFigure(figure.Skip(path[^1].Count > 0 ? 1 : 0)));
                    }
                    else
                    {
                        Draw([DeviceFigure(figure)], false);
                    }

                    break;
                }
                case 43 or 44:
                {
                    var (left, top, right, bottom) = (I32(8), I32(12), I32(16), I32(20));
                    Draw([DeviceFigure([(left, top), (right, top), (right, bottom), (left, bottom)])], true);
                    break;
                }
                case 42:
                    Draw([DeviceFigure(Ellipse(I32(8), I32(12), I32(16), I32(20)))], true);
                    break;
                case 59:
                    path = [];
                    endedPath = null;
                    pathClosed = false;
                    break;
                case 60 when path != null:
                    endedPath = path;
                    path = null;
                    break;
                case 61:
                    pathClosed = true;
                    break;
                case 62 or 63 or 64:
                    Draw(TakePath(), type != 64 || pathClosed, fill: type != 64, stroke: type != 62);
                    break;
                case 67:
                    ClipToPath(U32(8));
                    break;
                case 68:
                    // AbortPath.
                    TakePath();
                    break;
                case 26:
                    OffsetClip(I32(8), I32(12));
                    break;
                case 29:
                    Clip(DeviceBox((I32(8), I32(12)), (I32(16), I32(20))), 4);
                    break;
                case 30:
                    Clip(LogicalBox(I32(8), I32(12), I32(16), I32(20)), 1);
                    break;
                case 75:
                {
                    // ExtSelectClipRgn: the size of the region's data, the mode, then the data, whose 32 bytes
                    // of header hold the count of the rectangles after it, in device units whatever the
                    // transforms. With none, what was clipped to is given up.
                    var mode = U32(12);
                    if (U32(8) == 0)
                    {
                        if (mode == instead)
                        {
                            state = state with
                            {
                                Clip = null
                            };
                        }

                        break;
                    }

                    var corners = Points(48, checked(I32(24) * 2), false);
                    Clip(Region([.. corners.Chunk(2).Select(_ => Box(_[0], _[1]))], false), mode);
                    break;
                }
                case 84 or 83:
                {
                    // EMRTEXT: the reference point, then the string, UTF-16 or 8-bit.
                    var count = I32(44);
                    if (count == 0)
                    {
                        break;
                    }

                    var text = type == 84
                        ? Encoding.Unicode.GetString(Bytes(I32(48), count, 2))
                        : EightBit(Bytes(I32(48), count));
                    Text(I32(36), I32(40), text, (U32(52) & clipped) != 0 ? (I32(56), I32(60), I32(64), I32(68)) : null);
                    break;
                }
            }
        }

        public void PlayWmf(byte[] data)
        {
            // Its windows are always stretched over its frame. A viewport it sets is of the device it was
            // recorded on, and GDI+ passes over it too; a map mode GDI+ obeys, which draws the picture in the
            // pixels of whatever it is played on, at a size that has nothing to do with the frame's.
            state = state with
            {
                MapMode = anisotropic
            };
            var offset = 0;
            if (BitConverter.ToUInt32(data, 0) == placeableKey)
            {
                // The placeable header's box is the frame, and the window until the records set one. One
                // given the wrong way round is the same box, and one with no size is none.
                var (left, top, right, bottom) = (BitConverter.ToInt16(data, 6), BitConverter.ToInt16(data, 8), BitConverter.ToInt16(data, 10), BitConverter.ToInt16(data, 12));
                if (left != right &&
                    top != bottom)
                {
                    state = state with
                    {
                        WindowOrigin = (Math.Min(left, right), Math.Min(top, bottom)),
                        WindowExtent = (Math.Abs(right - left), Math.Abs(bottom - top))
                    };
                    windowIsBox = true;
                    boxOrigin = state.WindowOrigin;
                    if (BitConverter.ToUInt16(data, 14) is var perInch and > 0)
                    {
                        unitsPerPixel = perInch / screenDpi;
                    }

                    FrameWmf();
                }

                offset = 22;
            }

            // The META_HEADER: its size in words, then the records.
            var headerWords = BitConverter.ToUInt16(data, offset + 2);
            if (headerWords != 9)
            {
                return;
            }

            offset += 18;
            while (offset + 6 <= data.Length)
            {
                var words = BitConverter.ToInt32(data, offset);
                var function = BitConverter.ToUInt16(data, offset + 4);
                if (words < 3 || words > (data.Length - offset) / 2 || function == 0)
                {
                    break;
                }

                PlayWmfRecord(data, offset + 6, function, words * 2 - 6);
                offset += words * 2;
            }
        }

        // Makes the window's extent the size of a WMF's frame, and of the viewport its windows are stretched
        // over from then on: only the proportions matter, since the frame becomes the unit square.
        void FrameWmf()
        {
            if (wmfFramed)
            {
                return;
            }

            frameWidth = Math.Abs(state.WindowExtent.X);
            frameHeight = Math.Abs(state.WindowExtent.Y);
            state = state with
            {
                ViewportExtent = (frameWidth, frameHeight)
            };
            wmfFramed = true;
        }

        // Where a pixel of the screen falls in a WMF's frame. Word and PowerPoint take its regions, and the
        // rectangle of ExcludeClipRect, for pixels from the corner its units start at, at the size its header
        // gives the picture (its box, and how many units there are to the inch) on the screen they run on: 109
        // pixels to the inch of the screen's own width on the one probed, for which 96 stands here. Without a
        // header a pixel is a unit.
        (double X, double Y) Pixel(double x, double y) =>
            (x * unitsPerPixel - boxOrigin.X, y * unitsPerPixel - boxOrigin.Y);

        // The lowest free slot in a WMF's object table, where the next object it creates goes: one an object
        // was deleted from, else the one after the last ever used.
        uint FreeSlot()
        {
            if (freedSlots.TryDequeue(out var slot, out _))
            {
                return slot;
            }

            return slotsUsed++;
        }

        void DeleteWmfObject(uint slot)
        {
            if (objects.Remove(slot))
            {
                freedSlots.Enqueue(slot, slot);
            }
        }

        // A record too short for its fields, or for the points or the text it counts, is passed over and the
        // rest is played, as GDI+ does (probed 2026-12-24); each case says what it needs.
        void PlayWmfRecord(byte[] data, int at, ushort function, int length)
        {
            short I16(int offset) => BitConverter.ToInt16(data, at + offset);
            ushort U16(int offset) => BitConverter.ToUInt16(data, at + offset);
            uint U32(int offset) => BitConverter.ToUInt32(data, at + offset);

            // Null when the record does not hold that many.
            List<(double X, double Y)>? Points(int offset, int count)
            {
                if (count < 0 || count > (length - offset) / 4)
                {
                    return null;
                }

                return [.. Enumerable.Range(0, count).Select(_ => ((double) I16(offset + _ * 4), (double) I16(offset + _ * 4 + 2)))];
            }

            switch (function)
            {
                case 0x020B when length >= 4:
                    state = state with
                    {
                        WindowOrigin = (I16(2), I16(0))
                    };
                    windowIsBox = false;
                    break;
                case 0x020C when length >= 4 && I16(0) != 0 && I16(2) != 0:
                    // The first extent set is of a window at 0,0 unless an origin was set before it: the
                    // box's own origin goes with the box's extent.
                    state = state with
                    {
                        WindowOrigin = windowIsBox ? (0, 0) : state.WindowOrigin,
                        WindowExtent = (I16(2), I16(0))
                    };
                    windowIsBox = false;
                    FrameWmf();
                    break;
                case 0x020F when length >= 4:
                    // OffsetWindowOrg.
                    state = state with
                    {
                        WindowOrigin = (state.WindowOrigin.X + I16(2), state.WindowOrigin.Y + I16(0))
                    };
                    break;
                case 0x0410 when length >= 8 && I16(0) != 0 && I16(2) != 0 && I16(4) != 0 && I16(6) != 0:
                    // ScaleWindowExt: a divisor and a multiplier down, then across.
                    state = state with
                    {
                        WindowExtent = (state.WindowExtent.X * I16(6) / I16(4), state.WindowExtent.Y * I16(2) / I16(0))
                    };
                    break;
                case 0x0106 when length >= 2:
                    state = state with
                    {
                        EvenOdd = U16(0) != winding
                    };
                    break;
                case 0x012E when length >= 2:
                    state = state with
                    {
                        TextAlign = U16(0)
                    };
                    break;
                case 0x0209 when length >= 4:
                    state = state with
                    {
                        TextColor = Color(U32(0))
                    };
                    break;
                case 0x001E:
                    Save();
                    break;
                case 0x0127 when length >= 2:
                    Restore(I16(0));
                    break;
                case 0x02FA when length >= 10:
                    objects[FreeSlot()] = new Pen((U16(0) & 0xF) == 5 ? null : Color(U32(6)), I16(2));
                    break;
                case 0x02FC when length >= 6:
                    objects[FreeSlot()] = new Brush(U16(0) == 1 ? null : Color(U32(2)));
                    break;
                case 0x02FB when length >= 18:
                {
                    var face = Windows1252(data.AsSpan(at + 18, Math.Min(32, length - 18))).Split('\0')[0];
                    objects[FreeSlot()] = ReadFont(I16(0), I16(4), I16(8), data[at + 10] != 0, data[at + 11] != 0, data[at + 13], face);
                    break;
                }
                case 0x06FF:
                    objects[FreeSlot()] = (object?) ReadRegion() ?? new Brush(null);
                    break;
                case 0x012C when length >= 2:
                    Clip(objects.GetValueOrDefault(U16(0)) as MetafileRegion, instead);
                    break;
                case 0x0220 when length >= 4:
                    OffsetClip(I16(2), I16(0));
                    break;
                case 0x0415 when length >= 8:
                    Clip(DeviceBox(Pixel(I16(6), I16(4)), Pixel(I16(2), I16(0))), 4);
                    break;
                case 0x0416 when length >= 8:
                    Clip(LogicalBox(I16(6), I16(4), I16(2), I16(0)), 1);
                    break;
                case 0x00F7 or 0x01F9 or 0x0142:
                    // Palettes and pattern brushes take a slot too, though nothing here uses them.
                    objects[FreeSlot()] = new Brush(null);
                    break;
                case 0x012D when length >= 2:
                    Select(U16(0));
                    break;
                case 0x01F0 when length >= 2:
                    DeleteWmfObject(U16(0));
                    break;
                case 0x0214 when length >= 4:
                    state = state with
                    {
                        Position = (I16(2), I16(0))
                    };
                    break;
                case 0x0213 when length >= 4:
                {
                    var to = (X: (double) I16(2), Y: (double) I16(0));
                    Draw([DeviceFigure([state.Position, to])], false);
                    state = state with
                    {
                        Position = to
                    };
                    break;
                }
                case 0x0324 or 0x0325 when length >= 2 && Points(2, I16(0)) is { } points:
                    Draw([DeviceFigure(points)], function == 0x0324);
                    break;
                case 0x0538 when length >= 2 && length >= 2 + U16(0) * 2:
                {
                    var polygons = U16(0);
                    var pointsAt = 2 + polygons * 2;
                    var figures = new List<List<(double X, double Y)>>();
                    for (var index = 0; index < polygons; index++)
                    {
                        var count = U16(2 + index * 2);
                        if (Points(pointsAt, count) is not { } figure)
                        {
                            return;
                        }

                        figures.Add(DeviceFigure(figure));
                        pointsAt += count * 4;
                    }

                    Draw(figures, true);
                    break;
                }
                case 0x041B or 0x061C when length >= (function == 0x061C ? 12 : 8):
                {
                    // Bottom, right, top, left — after a round rectangle's corner size.
                    var skip = function == 0x061C ? 4 : 0;
                    var (bottom, right, top, left) = (I16(skip), I16(skip + 2), I16(skip + 4), I16(skip + 6));
                    Draw([DeviceFigure([(left, top), (right, top), (right, bottom), (left, bottom)])], true);
                    break;
                }
                case 0x0418 when length >= 8:
                    Draw([DeviceFigure(Ellipse(I16(6), I16(4), I16(2), I16(0)))], true);
                    break;
                case 0x0521 when length >= 6 && length >= 6 + U16(0) + (U16(0) & 1):
                {
                    var count = U16(0);
                    var padded = count + (count & 1);
                    Text(I16(2 + padded + 2), I16(2 + padded), EightBit(data.AsSpan(at + 2, count)));
                    break;
                }
                case 0x0A32 when length >= 8:
                {
                    var (y, x, count, options) = (I16(0), I16(2), I16(4), U16(6));
                    var textAt = 8 + ((options & 0x6) != 0 ? 8 : 0);
                    if (count > 0 && textAt + count <= length)
                    {
                        Text(x, y, EightBit(data.AsSpan(at + textAt, count)), (options & clipped) != 0 ? (I16(8), I16(10), I16(12), I16(14)) : null);
                    }

                    break;
                }
            }

            // META_CREATEREGION: after 22 bytes that count and bound them, the scans, each a count of numbers,
            // a top and a bottom, that many numbers, a left and a right for each stretch, and the count again.
            MetafileRegion? ReadRegion()
            {
                if (length < 22)
                {
                    return null;
                }

                var boxes = new List<IReadOnlyList<(double X, double Y)>>();
                var scan = 22;
                for (var left = U16(10); left > 0; left--)
                {
                    if (scan + 6 > length ||
                        scan + 8 + U16(scan) * 2 > length)
                    {
                        return null;
                    }

                    for (var index = 0; index + 1 < U16(scan); index += 2)
                    {
                        boxes.Add(Box(Pixel(U16(scan + 6 + index * 2), U16(scan + 2)), Pixel(U16(scan + 8 + index * 2), U16(scan + 4))));
                    }

                    scan += 8 + U16(scan) * 2;
                }

                return Region(boxes, false);
            }
        }

        static IReadOnlyList<(double X, double Y)> Box((double X, double Y) from, (double X, double Y) to) =>
            [from, (to.X, from.Y), to, (from.X, to.Y)];
    }
}
