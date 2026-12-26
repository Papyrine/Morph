using C = OfficeOpenXml.Drawing.Charts;

/// <summary>
/// A chart keeps a date system of its own (<c>c:date1904</c>), apart from its workbook's, and its date
/// categories are serials of that system: 1 and 44105 are 1904-01-02 and 2024-10-02 under it, and
/// 1900-01-01 and 2020-10-01 without it. A <c>c:date1904</c> with no <c>val</c> is on, as every
/// CT_Boolean is.
/// </summary>
class ChartDateSystemTests
{
    [Test]
    [Arguments("<c:date1904 val=\"1\"/>", "1904-01-02|2024-10-02")]
    [Arguments("<c:date1904/>", "1904-01-02|2024-10-02")]
    [Arguments("<c:date1904 val=\"0\"/>", "1900-01-01|2020-10-01")]
    [Arguments("", "1900-01-01|2020-10-01")]
    public async Task DateCategoriesAreSerialsOfTheChartsSystem(string date1904, string expected)
    {
        var chartSpace = new C.ChartSpace(
            $"""
             <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
               {date1904}
               <c:chart>
                 <c:plotArea>
                   <c:barChart>
                     <c:barDir val="col"/>
                     <c:ser>
                       <c:idx val="0"/>
                       <c:order val="0"/>
                       <c:cat>
                         <c:numRef>
                           <c:f>Sheet1!$A$1:$A$2</c:f>
                           <c:numCache>
                             <c:formatCode>yyyy-mm-dd</c:formatCode>
                             <c:ptCount val="2"/>
                             <c:pt idx="0"><c:v>1</c:v></c:pt>
                             <c:pt idx="1"><c:v>44105</c:v></c:pt>
                           </c:numCache>
                         </c:numRef>
                       </c:cat>
                       <c:val>
                         <c:numRef>
                           <c:f>Sheet1!$B$1:$B$2</c:f>
                           <c:numCache>
                             <c:formatCode>General</c:formatCode>
                             <c:ptCount val="2"/>
                             <c:pt idx="0"><c:v>3</c:v></c:pt>
                             <c:pt idx="1"><c:v>5</c:v></c:pt>
                           </c:numCache>
                         </c:numRef>
                       </c:val>
                     </c:ser>
                   </c:barChart>
                 </c:plotArea>
               </c:chart>
             </c:chartSpace>
             """);

        var chart = new ChartReader(null, null).Read(chartSpace);

        await Assert.That(chart).IsNotNull();
        await Assert.That(string.Join("|", chart!.Categories)).IsEqualTo(expected);
    }
}
