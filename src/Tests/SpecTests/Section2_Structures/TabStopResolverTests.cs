public class TabStopResolverTests
{
    // === Left-aligned explicit stops ===

    [Test]
    public async Task Left_SnapsToFirstStopBeyondCursor()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 72,
                Alignment = TabAlignment.Left
            },
            new()
            {
                PositionPoints = 216,
                Alignment = TabAlignment.Left
            }
        ];

        var (dest, stop, _) = TabStopResolver.Resolve(cursorX: 30, measureFollowingWidth: () => 40, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(72.0);
        await Assert.That(stop).IsNotNull();
        await Assert.That(stop!.PositionPoints).IsEqualTo(72.0);
    }

    [Test]
    public async Task Left_SkipsStopsAtOrBehindCursor()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 72,
                Alignment = TabAlignment.Left
            },
            new()
            {
                PositionPoints = 216,
                Alignment = TabAlignment.Left
            }
        ];

        var (dest, _, _) = TabStopResolver.Resolve(cursorX: 100, measureFollowingWidth: () => 0, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(216.0);
    }

    // === Right-aligned explicit stops ===

    [Test]
    public async Task Right_DestinationSubtractsFollowingWidth()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 432,
                Alignment = TabAlignment.Right,
                Leader = TabLeader.Dot
            }
        ];

        var (dest, stop, _) = TabStopResolver.Resolve(cursorX: 100, measureFollowingWidth: () => 20, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(412.0);
        await Assert.That(stop!.Leader).IsEqualTo(TabLeader.Dot);
    }

    [Test]
    public async Task Right_SkipsToNextStopIfDestinationBehindCursor()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 100,
                Alignment = TabAlignment.Right
            },
            new()
            {
                PositionPoints = 400,
                Alignment = TabAlignment.Right
            }
        ];

        // followingWidth=60 at stop 100 → dest 40 (behind cursor 50) → try next stop.
        var (dest, stop, _) = TabStopResolver.Resolve(cursorX: 50, measureFollowingWidth: () => 60, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(340.0);
        await Assert.That(stop!.PositionPoints).IsEqualTo(400.0);
    }

    // === Center-aligned explicit stops ===

    [Test]
    public async Task Center_DestinationSubtractsHalfFollowingWidth()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 234,
                Alignment = TabAlignment.Center
            }
        ];

        var (dest, _, _) = TabStopResolver.Resolve(cursorX: 50, measureFollowingWidth: () => 60, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(204.0);
    }

    // === Default tab stops ===

    [Test]
    public async Task Default_SnapsToNextMultiplePastCursor_WithNoExplicitStops()
    {
        var (dest, stop, _) = TabStopResolver.Resolve(
            cursorX: 10,
            measureFollowingWidth: () => 0, [],
            defaultTabStopPoints: 36,
            leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(36.0);
        await Assert.That(stop).IsNull();
    }

    [Test]
    public async Task Default_SnapsRelativeToLeftIndent()
    {
        // leftIndent=50, defaultTab=36 → stops at 86, 122, 158, ...
        var (dest, _, _) = TabStopResolver.Resolve(
            cursorX: 60, measureFollowingWidth: () => 0, [], defaultTabStopPoints: 36, leftIndentPoints: 50);

        await Assert.That(dest).IsEqualTo(86.0);
    }

    [Test]
    public async Task Default_KicksInPastLastExplicitStop()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 144,
                Alignment = TabAlignment.Left
            }
        ];

        // Cursor past last explicit stop at 150 → next default multiple past 144 is 180, 216, ...
        var (dest, stop, _) = TabStopResolver.Resolve(
            cursorX: 150,
            measureFollowingWidth: () => 0,
            stops,
            defaultTabStopPoints: 36,
            leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(180.0);
        await Assert.That(stop).IsNull();
    }

    [Test]
    public async Task Default_DoesNotKickInBeforeLastExplicitStop()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 200,
                Alignment = TabAlignment.Left
            }
        ];

        // Cursor at 50: even though a default-tab multiple (72) is closer, the explicit stop wins.
        var (dest, stop, _) = TabStopResolver.Resolve(cursorX: 50, measureFollowingWidth: () => 0, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(200.0);
        await Assert.That(stop).IsNotNull();
    }

    // === Edge cases ===

    [Test]
    public async Task Collapses_WhenDefaultTabStopIsZero()
    {
        var (dest, stop, _) = TabStopResolver.Resolve(
            cursorX: 50,
            measureFollowingWidth: () => 0,
            [],
            defaultTabStopPoints: 0,
            leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(50.0);
        await Assert.That(stop).IsNull();
    }

    [Test]
    public async Task DecimalFallsBackToRightWhenNoPrefix()
    {
        // No decimalPrefixWidth supplied → behaves like Right (matches Word's fallback when
        // the following text has no decimal point).
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 144,
                Alignment = TabAlignment.Decimal
            }
        ];

        var (dest, _, _) = TabStopResolver.Resolve(cursorX: 20, measureFollowingWidth: () => 50, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(94.0);
    }

    // === Stops past availableEndX ===
    //
    // Word CLAMPS a Right/Center/Decimal stop past the paragraph's wrap width to the wrap width:
    // business-plans/12's TOC cell inherits TOC1's 539.5pt stop inside a ~310pt cell and Word
    // right-aligns the page numbers at the CELL edge (business-plans/13's just-past stop lands
    // the same way). table_of_contents/03's dots-to-the-edge-no-number is the same clamp over
    // entries with NO text after the tab.

    [Test]
    public async Task Right_ClampsToAvailableEndX_WhenStopExceedsIt()
    {
        // business-plans/12: a right-dot stop at full-page width (540pt) inside a 250pt cell.
        // The stop clamps to the cell edge and the 8pt page number right-aligns against it.
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 540,
                Alignment = TabAlignment.Right,
                Leader = TabLeader.Dot
            }
        ];

        var (dest, stop, suppressFollowing) = TabStopResolver.Resolve(
            cursorX: 30, measureFollowingWidth: () => 8, stops,
            defaultTabStopPoints: 36, leftIndentPoints: 0,
            availableEndX: 250);

        await Assert.That(dest).IsEqualTo(242.0);
        await Assert.That(suppressFollowing).IsFalse();
        await Assert.That(stop!.Leader).IsEqualTo(TabLeader.Dot);
    }

    [Test]
    public async Task Right_ClampsJustPastStop_ToAvailableEndX()
    {
        // business-plans/13: TOC1's 245pt right stop in a cell whose content width computes a
        // hair narrower (244pt). The stop clamps by that hair; the 7pt page number right-aligns
        // at the cell edge, indistinguishable from Word's render.
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 245,
                Alignment = TabAlignment.Right
            }
        ];

        var (dest, stop, suppressFollowing) = TabStopResolver.Resolve(
            cursorX: 55, measureFollowingWidth: () => 7, stops,
            defaultTabStopPoints: 36, leftIndentPoints: 0,
            availableEndX: 244);

        await Assert.That(dest).IsEqualTo(237.0);
        await Assert.That(suppressFollowing).IsFalse();
        await Assert.That(stop!.PositionPoints).IsEqualTo(245.0);
    }

    [Test]
    public async Task Right_DoesNotClamp_WhenStopFitsInsideAvailableEndX()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 200,
                Alignment = TabAlignment.Right,
                Leader = TabLeader.Dot
            }
        ];

        var (dest, _, suppressFollowing) = TabStopResolver.Resolve(
            cursorX: 30, measureFollowingWidth: () => 8, stops,
            defaultTabStopPoints: 36, leftIndentPoints: 0,
            availableEndX: 250);

        await Assert.That(dest).IsEqualTo(192.0);
        await Assert.That(suppressFollowing).IsFalse();
    }

    [Test]
    public async Task Center_ClampsToAvailableEndX_WhenStopExceedsIt()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 540,
                Alignment = TabAlignment.Center
            }
        ];

        // The 540pt centre stop clamps to the 250pt edge, and the centred text (60pt), which would then run
        // 30pt past it, is pulled back to end there: it starts at 250 − 60 (Word-probed, TabPullBackTests).
        var (dest, _, suppressFollowing) = TabStopResolver.Resolve(
            cursorX: 30, measureFollowingWidth: () => 60, stops,
            defaultTabStopPoints: 36, leftIndentPoints: 0,
            availableEndX: 250);

        await Assert.That(dest).IsEqualTo(190.0);
        await Assert.That(suppressFollowing).IsFalse();
    }

    [Test]
    public async Task Left_DoesNotClampToAvailableEndX()
    {
        // Left tabs past the available area collapse via the cursor check; the renderer drops them
        // separately. We just assert the resolver does not silently relocate them.
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 540,
                Alignment = TabAlignment.Left
            }
        ];

        var (dest, stop, _) = TabStopResolver.Resolve(
            cursorX: 30, measureFollowingWidth: () => 8, stops,
            defaultTabStopPoints: 36, leftIndentPoints: 0,
            availableEndX: 250);

        await Assert.That(dest).IsEqualTo(540.0);
        await Assert.That(stop!.Alignment).IsEqualTo(TabAlignment.Left);
    }

    [Test]
    public async Task Decimal_AlignsDecimalPointAtStop()
    {
        // followingWidth=50 (whole "12.50"), decimalPrefixWidth=20 (just "12") → decimal lands at 144,
        // so destination = 144 - 20 = 124.
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 144,
                Alignment = TabAlignment.Decimal
            }
        ];

        var (dest, stop, _) = TabStopResolver.Resolve(
            cursorX: 20,
            measureFollowingWidth: () => 50,
            stops,
            defaultTabStopPoints: 36,
            leftIndentPoints: 0,
            decimalPrefixWidth: 20);

        await Assert.That(dest).IsEqualTo(124.0);
        await Assert.That(stop!.PositionPoints).IsEqualTo(144.0);
    }

    // === Bar stops ===
    // Word-probed over COM (Word 16, modes 14 and 15, 2026-12-06): a bar stop draws a rule and is no stop.

    // A bar stop at 100pt and a left stop at 200pt: "A⇥TARGET" set TARGET at 199.8pt.
    [Test]
    public async Task Bar_IsPassedOver()
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 100,
                Alignment = TabAlignment.Bar
            },
            new()
            {
                PositionPoints = 200,
                Alignment = TabAlignment.Left
            }
        ];

        var (dest, stop, _) = TabStopResolver.Resolve(cursorX: 8, measureFollowingWidth: () => 0, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(200.0);
        await Assert.That(stop!.Alignment).IsEqualTo(TabAlignment.Left);
    }

    // A bar stop at 100pt alone: the default stops still run from the margin, 36pt and, from text ending
    // near 136pt, 144pt, not from the bar.
    [Test]
    [Arguments(8.0, 36.0)]
    [Arguments(136.0, 144.0)]
    public async Task Bar_DoesNotMoveTheDefaultStops(double cursor, double expected)
    {
        List<TabStop> stops =
        [
            new()
            {
                PositionPoints = 100,
                Alignment = TabAlignment.Bar
            }
        ];

        var (dest, stop, _) = TabStopResolver.Resolve(cursorX: cursor, measureFollowingWidth: () => 0, stops, defaultTabStopPoints: 36, leftIndentPoints: 0);

        await Assert.That(dest).IsEqualTo(expected);
        await Assert.That(stop).IsNull();
    }
}
