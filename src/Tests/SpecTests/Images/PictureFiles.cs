/// <summary>Builds Word documents and slides that hold pictures, out of the markup of what is done to them.</summary>
static class PictureFiles
{
    const int emu = 12700;

    const string namespaces =
        """
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        """;

    /// <summary>A Word document of one 100 by 60pt picture in the line.</summary>
    public static ParsedDocument Inline(byte[] png, string blip = "", string properties = "") =>
        Parse(png, $"""<wp:inline><wp:extent cx="{100 * emu}" cy="{60 * emu}"/><wp:docPr id="1" name="Picture"/>{Picture(blip, properties)}</wp:inline>""");

    /// <summary>A Word document of one 100 by 60pt picture that floats 50pt down and across the page.</summary>
    public static ParsedDocument Floating(byte[] png, string blip = "", string properties = "") =>
        Parse(png, Anchor(Picture(blip, properties)));

    /// <summary>A Word document of one 100 by 60pt shape filled with the picture, 50pt down and across.</summary>
    public static ParsedDocument Filled(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>") =>
        Parse(
            png,
            Anchor(
                $"""
                 <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/>
                 <wps:spPr>{Frame}<a:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{fill}</a:blipFill>{properties}</wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>
                 """));

    /// <summary>A slide of one 100 by 60pt picture, 50pt down and across.</summary>
    public static List<DocumentElement> Slide(byte[] png, string blip = "", string properties = "") =>
        Slide(
            png,
            $"""
             <p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
             <p:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{Frame}{properties}</p:spPr></p:pic>
             """);

    /// <summary>A slide of one 100 by 60pt shape filled with the picture, 50pt down and across.</summary>
    public static List<DocumentElement> SlideFilled(byte[] png, string blip = "", string properties = "", string fill = "<a:stretch><a:fillRect/></a:stretch>") =>
        Slide(
            png,
            $"""
             <p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
             <p:spPr>{Frame}<a:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip>{fill}</a:blipFill>{properties}</p:spPr></p:sp>
             """);

    /// <summary>A slide of one embedded object, 200pt square in the corner, over the EMF it is previewed by.</summary>
    public static List<DocumentElement> SlideObject(byte[] emf) =>
        TestDeck.Parse(new TestSlide(
            $"""
             <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
             <p:xfrm><a:off x="0" y="0"/><a:ext cx="{200 * emu}" cy="{200 * emu}"/></p:xfrm>
             <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Chart" progId="MSGraph.Chart.8"><p:embed/>
             <p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>
             </p:oleObj></a:graphicData></a:graphic></p:graphicFrame>
             """)
        {
            Picture = emf,
            PictureType = "image/x-emf"
        })[0];

    static List<DocumentElement> Slide(byte[] png, string shape) =>
        TestDeck.Parse(new TestSlide(shape)
        {
            Picture = png
        })[0];

    static string Frame { get; } =
        $"""<a:xfrm><a:off x="{50 * emu}" y="{50 * emu}"/><a:ext cx="{100 * emu}" cy="{60 * emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>""";

    static string Picture(string blip, string properties) =>
        $"""
         <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>
         <pic:blipFill><a:blip r:embed="rIdPicture">{blip}</a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>{Frame.Replace($"""<a:off x="{50 * emu}" y="{50 * emu}"/>""", """<a:off x="0" y="0"/>""")}{properties}</pic:spPr></pic:pic></a:graphicData></a:graphic>
         """;

    static string Anchor(string graphic) =>
        $"""
         <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
         <wp:positionH relativeFrom="page"><wp:posOffset>{50 * emu}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>{50 * emu}</wp:posOffset></wp:positionV>
         <wp:extent cx="{100 * emu}" cy="{60 * emu}"/><wp:wrapNone/><wp:docPr id="1" name="Picture"/>{graphic}</wp:anchor>
         """;

    static ParsedDocument Parse(byte[] png, string drawing)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            var image = main.AddNewPart<ImagePart>("image/png", "rIdPicture");
            using (var data = new MemoryStream(png))
            {
                image.FeedData(data);
            }

            main.Document = new($"""<w:document {namespaces}><w:body><w:p><w:r><w:drawing>{drawing}</w:drawing></w:r></w:p><w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>""");
        }

        stream.Position = 0;
        return new DocumentParser().Parse(stream);
    }
}
