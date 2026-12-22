"""REC-V15-001-R2: source of native Apoyos charts in V10-V15.

Actual formula references and sanitized structural XML from the private
checkpoints, plus chart anchors. Cached and literal values, rich text,
external-data references, opaque extensions, and absolute axis bounds
were removed deliberately. The XML is reference source, NOT a complete or
ready-to-import chart and NOT the original Python patch. No workbooks,
data caches or measurements are included. None marks a deleted chart.
"""
CHART_CHANGES = {10: {'xl/charts/chart2.xml': (("'Dashboard Apoyos'!$CU$2:$CU$31", "'Dashboard Apoyos'!$DE$2:$DE$31", "'Dashboard Apoyos'!$CV$2:$CV$31",
                                "'Dashboard Apoyos'!$DF$2:$DF$31", "'Dashboard Apoyos'!$CW$2:$CW$31", "'Dashboard Apoyos'!$DG$2:$DG$31",
                                "'Dashboard Apoyos'!$CX$2:$CX$31", "'Dashboard Apoyos'!$DH$2:$DH$31", "'Dashboard Apoyos'!$CY$2:$CY$31",
                                "'Dashboard Apoyos'!$DI$2:$DI$31", "'Dashboard Apoyos'!$CZ$2:$CZ$31", "'Dashboard Apoyos'!$DJ$2:$DJ$31",
                                "'Dashboard Apoyos'!$DA$2:$DA$31", "'Dashboard Apoyos'!$DK$2:$DK$31", "'Dashboard Apoyos'!$BW$24",
                                "'Dashboard Apoyos'!$DM$2:$DM$3", "'Dashboard Apoyos'!$DB$2:$DB$3", "'Dashboard Apoyos'!$BW$25",
                                "'Dashboard Apoyos'!$DM$2:$DM$3", "'Dashboard Apoyos'!$DC$2:$DC$3", "'Dashboard Apoyos'!$DN$2:$DN$211",
                                "'Dashboard Apoyos'!$DO$2:$DO$211", "'Dashboard Apoyos'!$DL$2:$DL$211", "'Dashboard Apoyos'!$DD$2:$DD$211"),
                               '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                               'xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart"><c:date1904 val="0"/><c:lang '
                               'val="es-MX"/><c:roundedCorners val="1"/><c:style val="2"/><c:chart><c:autoTitleDeleted '
                               'val="1"/><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode '
                               'val="edge"/><c:x val="0.0625"/><c:y val="0.035"/><c:w val="0.875"/><c:h '
                               'val="0.93"/></c:manualLayout></c:layout><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors '
                               'val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$CU$2:$CU$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DE$2:$DE$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="1"/><c:order '
                               'val="1"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$CV$2:$CV$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DF$2:$DF$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="2"/><c:order '
                               'val="2"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$CW$2:$CW$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DG$2:$DG$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="3"/><c:order '
                               'val="3"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$CX$2:$CX$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DH$2:$DH$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="4"/><c:order '
                               'val="4"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$CY$2:$CY$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DI$2:$DI$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="5"/><c:order '
                               'val="5"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$CZ$2:$CZ$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DJ$2:$DJ$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="6"/><c:order '
                               'val="6"/><c:tx/><c:spPr><a:ln w="14000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$DA$2:$DA$31</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DK$2:$DK$31</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="7"/><c:order '
                               'val="7"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$BW$24</c:f></c:strRef></c:tx><c:spPr><a:ln '
                               'w="17500"><a:solidFill><a:srgbClr val="F15C69"/></a:solidFill><a:prstDash '
                               'val="dash"/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:dLbls><c:dLbl><c:idx val="0"/><c:delete '
                               'val="1"/></c:dLbl><c:dLbl><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="41232E"/></a:solidFill><a:ln '
                               'w="8500"><a:solidFill><a:srgbClr val="F15C69"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr lIns="25000" '
                               'rIns="25000" tIns="18000" bIns="18000" anchor="ctr" wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr '
                               'sz="700" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos val="r"/><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="1"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$DM$2:$DM$3</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DB$2:$DB$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="8"/><c:order '
                               'val="8"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$BW$25</c:f></c:strRef></c:tx><c:spPr><a:ln '
                               'w="17500"><a:solidFill><a:srgbClr val="F15C69"/></a:solidFill><a:prstDash '
                               'val="dash"/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:dLbls><c:dLbl><c:idx val="0"/><c:delete '
                               'val="1"/></c:dLbl><c:dLbl><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="41232E"/></a:solidFill><a:ln '
                               'w="8500"><a:solidFill><a:srgbClr val="F15C69"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr lIns="25000" '
                               'rIns="25000" tIns="18000" bIns="18000" anchor="ctr" wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr '
                               'sz="700" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos val="r"/><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="1"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$DM$2:$DM$3</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DC$2:$DC$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="9"/><c:order '
                               'val="9"/><c:tx/><c:spPr><a:ln w="12000"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size '
                               'val="4"/><c:spPr><a:solidFill><a:srgbClr val="28C5E8"/></a:solidFill><a:ln w="4000"><a:solidFill><a:srgbClr '
                               'val="28C5E8"/></a:solidFill></a:ln></c:spPr></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$DN$2:$DN$211</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DO$2:$DO$211</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="10"/><c:order '
                               'val="10"/><c:tx/><c:spPr><a:ln w="12000"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size '
                               'val="5"/><c:spPr><a:solidFill><a:srgbClr val="F04458"/></a:solidFill><a:ln w="3800"><a:solidFill><a:srgbClr '
                               'val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$DL$2:$DL$211</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DD$2:$DD$211</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:dLbls><c:showLegendKey '
                               'val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent '
                               'val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId '
                               'val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt '
                               'formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos '
                               'val="none"/><c:spPr><a:ln w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="750" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="2"/><c:crosses '
                               'val="min"/><c:crossBetween val="midCat"/></c:valAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation '
                               'val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln '
                               'w="6400"><a:solidFill><a:srgbClr val="294153"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt '
                               'formatCode="0.0000" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos '
                               'val="low"/><c:spPr><a:ln w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="1"/><c:crosses '
                               'val="min"/><c:crossBetween val="midCat"/></c:valAx><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr></c:plotArea><c:plotVisOnly val="0"/><c:dispBlanksAs '
                               'val="gap"/><c:showDLblsOverMax val="1"/></c:chart><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" '
                               'b="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" '
                               'header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>'),
      'xl/charts/chart3.xml': (("'Dashboard Apoyos'!$BU$2:$BU$17", "'Dashboard Apoyos'!$DR$2:$DR$17", "'Dashboard Apoyos'!$BU$2:$BU$17",
                                "'Dashboard Apoyos'!$DQ$2:$DQ$17", "'Dashboard Apoyos'!$BW$18", "'Dashboard Apoyos'!$BW$2:$BW$3",
                                "'Dashboard Apoyos'!$BZ$2:$BZ$3", "'Dashboard Apoyos'!$BX$2:$BX$3", "'Dashboard Apoyos'!$BZ$2:$BZ$3",
                                "'Dashboard Apoyos'!$BW$21", "'Dashboard Apoyos'!$BY$2:$BY$3", "'Dashboard Apoyos'!$BZ$2:$BZ$3",
                                "'Dashboard Apoyos'!$BW$19", "'Dashboard Apoyos'!$BX$18", "'Dashboard Apoyos'!$BZ$3", "'Dashboard Apoyos'!$BW$20",
                                "'Dashboard Apoyos'!$BX$19", "'Dashboard Apoyos'!$BZ$3"),
                               '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                               'xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart"><c:date1904 val="0"/><c:lang '
                               'val="es-MX"/><c:roundedCorners val="1"/><c:style val="2"/><c:chart><c:autoTitleDeleted '
                               'val="1"/><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode '
                               'val="edge"/><c:x val="0.12"/><c:y val="0.30"/><c:w val="0.84"/><c:h '
                               'val="0.58"/></c:manualLayout></c:layout><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors '
                               'val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr '
                               'val="32B8F2"/></a:gs><a:gs pos="100000"><a:srgbClr val="175D99"/></a:gs></a:gsLst><a:lin ang="5400000" '
                               'scaled="0"/></a:gradFill><a:ln w="7000"><a:solidFill><a:srgbClr '
                               'val="0B1C2B"/></a:solidFill></a:ln></c:spPr><c:invertIfNegative val="1"/><c:cat><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BU$2:$BU$17</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DR$2:$DR$17</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="1"/><c:order '
                               'val="1"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F04458"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="98263B"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="7000"><a:solidFill><a:srgbClr val="0B1C2B"/></a:solidFill></a:ln></c:spPr><c:invertIfNegative '
                               'val="1"/><c:cat><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BU$2:$BU$17</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$DQ$2:$DQ$17</c:f></c:numRef></c:val></c:ser><c:dLbls><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbls><c:gapWidth val="0"/><c:overlap val="100"/><c:axId val="1"/><c:axId '
                               'val="2"/></c:barChart><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="1"/><c:ser><c:idx '
                               'val="2"/><c:order val="2"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$BW$18</c:f></c:strRef></c:tx><c:spPr><a:ln '
                               'w="21500"><a:solidFill><a:srgbClr val="F15C69"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl><c:dLbl><c:idx '
                               'val="1"/><c:spPr><a:solidFill><a:srgbClr val="41232E"/></a:solidFill><a:ln w="10500"><a:solidFill><a:srgbClr '
                               'val="F15C69"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr lIns="165000" rIns="165000" tIns="28000" bIns="28000" '
                               'anchor="ctr" wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="850" b="1"><a:solidFill><a:srgbClr '
                               'val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos '
                               'val="t"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName '
                               'val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbls><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BW$2:$BW$3</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$BZ$2:$BZ$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="3"/><c:order '
                               'val="3"/><c:tx/><c:spPr><a:ln w="21500"><a:solidFill><a:srgbClr val="E8BA55"/></a:solidFill><a:prstDash '
                               'val="dash"/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BX$2:$BX$3</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$BZ$2:$BZ$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="4"/><c:order '
                               'val="4"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$BW$21</c:f></c:strRef></c:tx><c:spPr><a:ln '
                               'w="21500"><a:solidFill><a:srgbClr val="F15C69"/></a:solidFill></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl><c:dLbl><c:idx '
                               'val="1"/><c:spPr><a:solidFill><a:srgbClr val="41232E"/></a:solidFill><a:ln w="10500"><a:solidFill><a:srgbClr '
                               'val="F15C69"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr lIns="179000" rIns="179000" tIns="28000" bIns="28000" '
                               'anchor="ctr" wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="850" b="1"><a:solidFill><a:srgbClr '
                               'val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos '
                               'val="t"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName '
                               'val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbls><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BY$2:$BY$3</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$BZ$2:$BZ$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="5"/><c:order '
                               'val="5"/><c:tx><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$BW$19</c:f></c:strRef></c:tx><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol "
                               'val="none"/></c:marker><c:dLbls><c:dLbl><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="142D43"/></a:solidFill><a:ln w="10500"><a:solidFill><a:srgbClr '
                               'val="365D78"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr lIns="173000" rIns="173000" tIns="28000" bIns="28000" '
                               'anchor="ctr" wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="850" b="1"><a:solidFill><a:srgbClr '
                               'val="32B8F2"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos '
                               'val="t"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName '
                               'val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbls><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BX$18</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$BZ$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:ser><c:idx val="6"/><c:order '
                               'val="6"/><c:tx><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$BW$20</c:f></c:strRef></c:tx><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol "
                               'val="none"/></c:marker><c:dLbls><c:dLbl><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="142D43"/></a:solidFill><a:ln w="10500"><a:solidFill><a:srgbClr '
                               'val="365D78"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr lIns="45000" rIns="45000" tIns="28000" bIns="28000" '
                               'anchor="ctr" wrap="none"/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:defRPr sz="850" b="1"><a:solidFill><a:srgbClr '
                               'val="32B8F2"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr></a:p></c:txPr><c:dLblPos '
                               'val="t"/><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName '
                               'val="1"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbls><c:xVal><c:numRef><c:f>\'Dashboard '
                               "Apoyos'!$BX$19</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$BZ$3</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser><c:dLbls><c:showLegendKey val="0"/><c:showVal '
                               'val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize '
                               'val="0"/></c:dLbls><c:axId val="3"/><c:axId val="4"/></c:scatterChart><c:catAx><c:axId '
                               'val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt '
                               'formatCode="0.0000" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos '
                               'val="low"/><c:spPr><a:ln w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="750" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="2"/><c:crosses '
                               'val="min"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:tickLblSkip val="3"/><c:noMultiLvlLbl '
                               'val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete '
                               'val="0"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="6400"><a:solidFill><a:srgbClr '
                               'val="294153"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="0" '
                               'sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln '
                               'w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="1"/><c:crosses '
                               'val="min"/><c:crossBetween val="between"/></c:valAx><c:valAx><c:axId val="3"/><c:scaling><c:orientation '
                               'val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="t"/><c:numFmt formatCode="General" '
                               'sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="none"/><c:spPr><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:crossAx val="4"/><c:crosses val="max"/><c:crossBetween '
                               'val="midCat"/></c:valAx><c:valAx><c:axId val="4"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete '
                               'val="0"/><c:axPos val="r"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark '
                               'val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="none"/><c:spPr><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:crossAx val="3"/><c:crosses val="max"/><c:crossBetween '
                               'val="midCat"/></c:valAx><c:spPr><a:noFill/><a:ln w="12000"><a:noFill/></a:ln></c:spPr></c:plotArea><c:plotVisOnly '
                               'val="0"/><c:dispBlanksAs val="gap"/><c:showDLblsOverMax val="1"/></c:chart><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" '
                               'b="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" '
                               'header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>'),
      'xl/charts/chart4.xml': (("'Dashboard Apoyos'!$CF$2:$CF$8", "'Dashboard Apoyos'!$CH$2:$CH$8", "'Dashboard Apoyos'!$CF$2:$CF$8",
                                "'Dashboard Apoyos'!$CI$2:$CI$8", "'Dashboard Apoyos'!$CF$2:$CF$8", "'Dashboard Apoyos'!$CJ$2:$CJ$8",
                                "'Dashboard Apoyos'!$CF$2:$CF$8", "'Dashboard Apoyos'!$CK$2:$CK$8", "'Dashboard Apoyos'!$CF$2:$CF$8",
                                "'Dashboard Apoyos'!$CL$2:$CL$8"),
                               '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                               'xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart"><c:date1904 val="0"/><c:lang '
                               'val="es-MX"/><c:roundedCorners val="1"/><c:style '
                               'val="2"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="es-US" '
                               'sz="800"/></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted '
                               'val="0"/><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode '
                               'val="edge"/><c:x val="0.15749999999999997"/><c:y val="0.38148594071927533"/><c:w val="0.875"/><c:h '
                               'val="0.61499999999999999"/></c:manualLayout></c:layout><c:barChart><c:barDir val="col"/><c:grouping '
                               'val="clustered"/><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order '
                               'val="0"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="36C879"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="126B43"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:dLbls><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="950" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:dLblPos '
                               'val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines '
                               'val="0"/></c:dLbls><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$8</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CH$2:$CH$8</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="1"/><c:order '
                               'val="1"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="9DD65B"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="4B8428"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:dLbls><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="950" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:dLblPos '
                               'val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines '
                               'val="0"/></c:dLbls><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$8</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CI$2:$CI$8</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="2"/><c:order '
                               'val="2"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F7D24E"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="B58A17"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:dLbls><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="950" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:dLblPos '
                               'val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines '
                               'val="0"/></c:dLbls><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$8</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CJ$2:$CJ$8</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="3"/><c:order '
                               'val="3"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F05265"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="98263B"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:dLbls><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="950" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:dLblPos '
                               'val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines '
                               'val="0"/></c:dLbls><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$8</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CK$2:$CK$8</c:f></c:numRef></c:val></c:ser><c:dLbls><c:dLblPos val="outEnd"/><c:showLegendKey '
                               'val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent '
                               'val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:gapWidth val="45"/><c:overlap val="100"/><c:axId val="1"/><c:axId '
                               'val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/><c:varyColors val="1"/><c:ser><c:idx '
                               'val="4"/><c:order val="4"/><c:tx/><c:spPr><a:ln w="21000"><a:solidFill><a:srgbClr '
                               'val="F15C69"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$8</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CL$2:$CL$8</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser><c:dLbls><c:showLegendKey '
                               'val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent '
                               'val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:marker val="1"/><c:smooth val="0"/><c:axId val="1"/><c:axId '
                               'val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete '
                               'val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark '
                               'val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="750" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="2"/><c:crosses '
                               'val="min"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:tickLblSkip val="1"/><c:noMultiLvlLbl '
                               'val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete '
                               'val="0"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="6400"><a:solidFill><a:srgbClr '
                               'val="294153"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln '
                               'w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="1"/><c:crosses '
                               'val="min"/><c:crossBetween val="between"/></c:valAx><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr></c:plotArea><c:plotVisOnly val="0"/><c:dispBlanksAs '
                               'val="gap"/><c:showDLblsOverMax val="1"/></c:chart><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" '
                               'b="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" '
                               'header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>'),
      'xl/charts/chart5.xml': (("'Dashboard Apoyos'!$AL$51:$AL$52", "'Dashboard Apoyos'!$AM$51:$AM$52"),
                               '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                               'xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart"><c:date1904 val="0"/><c:lang '
                               'val="es-MX"/><c:roundedCorners val="1"/><c:style val="2"/><c:chart><c:autoTitleDeleted '
                               'val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors '
                               'val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx/><c:spPr><a:gradFill rotWithShape="1"><a:gsLst><a:gs '
                               'pos="0"><a:srgbClr val="9F1239"/></a:gs><a:gs pos="100000"><a:srgbClr val="FB607D"/></a:gs></a:gsLst><a:lin ang="0" '
                               'scaled="1"/></a:gradFill></c:spPr><c:invertIfNegative val="1"/><c:dLbls><c:numFmt formatCode="0" '
                               'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="1100"><a:solidFill><a:srgbClr val="E0EDF5"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:dLblPos '
                               'val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines '
                               'val="0"/></c:dLbls><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$AL$51:$AL$52</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$AM$51:$AM$52</c:f></c:numRef></c:val></c:ser><c:dLbls><c:numFmt formatCode="0" '
                               'sourceLinked="0"/><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName '
                               'val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:gapWidth '
                               'val="65"/><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation '
                               'val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" '
                               'sourceLinked="0"/><c:majorTickMark val="cross"/><c:minorTickMark val="cross"/><c:tickLblPos '
                               'val="low"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="950"><a:solidFill><a:srgbClr '
                               'val="E0EDF5"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:crossAx val="2"/><c:crosses val="min"/><c:auto val="1"/><c:lblAlgn '
                               'val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="1"/></c:catAx><c:valAx><c:axId '
                               'val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos '
                               'val="t"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr '
                               'val="335065"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr '
                               'lang="es-US" sz="1000"><a:solidFill><a:srgbClr '
                               'val="D9EFF8"/></a:solidFill></a:rPr></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:numFmt '
                               'formatCode="0" sourceLinked="0"/><c:majorTickMark val="cross"/><c:minorTickMark val="cross"/><c:tickLblPos '
                               'val="low"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="950"><a:solidFill><a:srgbClr '
                               'val="E0EDF5"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween '
                               'val="between"/></c:valAx><c:spPr><a:solidFill><a:srgbClr val="0B1D2D"/></a:solidFill><a:ln '
                               'w="11430"><a:solidFill><a:srgbClr val="35556E"/></a:solidFill></a:ln></c:spPr></c:plotArea><c:plotVisOnly '
                               'val="0"/><c:dispBlanksAs val="gap"/><c:showDLblsOverMax val="1"/></c:chart><c:spPr><a:solidFill><a:srgbClr '
                               'val="0B1D2D"/></a:solidFill><a:ln w="11430"><a:solidFill><a:srgbClr '
                               'val="35556E"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="1000"><a:solidFill><a:srgbClr val="D9EFF8"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" '
                               'header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>')},
 11: {'xl/charts/chart5.xml': None},
 12: {'xl/charts/chart4.xml': (("'Dashboard Apoyos'!$CF$2:$CF$9", "'Dashboard Apoyos'!$CH$2:$CH$9", "'Dashboard Apoyos'!$CF$2:$CF$9",
                                "'Dashboard Apoyos'!$CI$2:$CI$9", "'Dashboard Apoyos'!$CF$2:$CF$9", "'Dashboard Apoyos'!$CJ$2:$CJ$9",
                                "'Dashboard Apoyos'!$CF$2:$CF$9", "'Dashboard Apoyos'!$CK$2:$CK$9", "'Dashboard Apoyos'!$CM$2",
                                "'Dashboard Apoyos'!$CM$3", "'Dashboard Apoyos'!$CM$4", "'Dashboard Apoyos'!$CM$5", "'Dashboard Apoyos'!$CM$6",
                                "'Dashboard Apoyos'!$CM$7", "'Dashboard Apoyos'!$CM$8", "'Dashboard Apoyos'!$CM$9", "'Dashboard Apoyos'!$CF$2:$CF$9",
                                "'Dashboard Apoyos'!$CG$2:$CG$9", "'Dashboard Apoyos'!$CF$2:$CF$9", "'Dashboard Apoyos'!$CL$2:$CL$9"),
                               '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                               'xmlns:c16r2="http://schemas.microsoft.com/office/drawing/2015/06/chart"><c:date1904 val="0"/><c:lang '
                               'val="es-MX"/><c:roundedCorners val="1"/><c:style '
                               'val="2"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="es-US" '
                               'sz="800"/></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted '
                               'val="0"/><c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode '
                               'val="edge"/><c:x val="0.10"/><c:y val="0.09"/><c:w val="0.86"/><c:h '
                               'val="0.77"/></c:manualLayout></c:layout><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors '
                               'val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr '
                               'val="36C879"/></a:gs><a:gs pos="100000"><a:srgbClr val="126B43"/></a:gs></a:gsLst><a:lin ang="5400000" '
                               'scaled="0"/></a:gradFill><a:ln w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative '
                               'val="0"/><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CH$2:$CH$9</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="1"/><c:order '
                               'val="1"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="9DD65B"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="4B8428"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CI$2:$CI$9</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="2"/><c:order '
                               'val="2"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F7D24E"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="B58A17"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CJ$2:$CJ$9</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="3"/><c:order '
                               'val="3"/><c:tx/><c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="F05265"/></a:gs><a:gs '
                               'pos="100000"><a:srgbClr val="98263B"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CK$2:$CK$9</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="5"/><c:order '
                               'val="4"/><c:tx/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:invertIfNegative '
                               'val="0"/><c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:strRef><c:f>\'Dashboard '
                               'Apoyos\'!$CM$2</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal val="1"/></c:dLbl><c:dLbl><c:idx '
                               'val="1"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$CM$3</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal '
                               'val="1"/></c:dLbl><c:dLbl><c:idx val="2"/><c:tx><c:strRef><c:f>\'Dashboard '
                               'Apoyos\'!$CM$4</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal val="1"/></c:dLbl><c:dLbl><c:idx '
                               'val="3"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$CM$5</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal '
                               'val="1"/></c:dLbl><c:dLbl><c:idx val="4"/><c:tx><c:strRef><c:f>\'Dashboard '
                               'Apoyos\'!$CM$6</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal val="1"/></c:dLbl><c:dLbl><c:idx '
                               'val="5"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$CM$7</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal '
                               'val="1"/></c:dLbl><c:dLbl><c:idx val="6"/><c:tx><c:strRef><c:f>\'Dashboard '
                               'Apoyos\'!$CM$8</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal val="1"/></c:dLbl><c:dLbl><c:idx '
                               'val="7"/><c:tx><c:strRef><c:f>\'Dashboard Apoyos\'!$CM$9</c:f></c:strRef></c:tx><c:dLblPos val="outEnd"/><c:showVal '
                               'val="1"/></c:dLbl><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr '
                               'sz="950" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:dLblPos '
                               'val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName '
                               'val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines '
                               'val="0"/></c:dLbls><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CG$2:$CG$9</c:f></c:numRef></c:val></c:ser><c:dLbls><c:dLblPos val="outEnd"/><c:showLegendKey '
                               'val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent '
                               'val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:gapWidth val="45"/><c:overlap val="100"/><c:axId val="1"/><c:axId '
                               'val="2"/></c:barChart><c:lineChart><c:grouping val="standard"/><c:varyColors val="1"/><c:ser><c:idx '
                               'val="4"/><c:order val="5"/><c:tx/><c:spPr><a:ln w="21000"><a:solidFill><a:srgbClr '
                               'val="F15C69"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr><c:marker><c:symbol '
                               'val="none"/></c:marker><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$CF$2:$CF$9</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$CL$2:$CL$9</c:f></c:numRef></c:val><c:smooth val="1"/></c:ser><c:dLbls><c:showLegendKey '
                               'val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent '
                               'val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:marker val="1"/><c:smooth val="0"/><c:axId val="1"/><c:axId '
                               'val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete '
                               'val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark '
                               'val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr rot="0"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="750" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="2"/><c:crosses '
                               'val="min"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:tickLblSkip val="1"/><c:noMultiLvlLbl '
                               'val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete '
                               'val="0"/><c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="6400"><a:solidFill><a:srgbClr '
                               'val="294153"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="0.00" '
                               'sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:spPr><a:ln '
                               'w="7400"><a:solidFill><a:srgbClr '
                               'val="8EA8BB"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" '
                               'b="0"><a:solidFill><a:srgbClr val="B6C9D9"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="es-US"/></a:p></c:txPr><c:crossAx val="1"/><c:crosses '
                               'val="min"/><c:crossBetween val="between"/></c:valAx><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr></c:plotArea><c:plotVisOnly val="0"/><c:dispBlanksAs '
                               'val="gap"/><c:showDLblsOverMax val="1"/></c:chart><c:spPr><a:noFill/><a:ln '
                               'w="12000"><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" '
                               'b="0"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin '
                               'typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr '
                               'lang="es-US"/></a:p></c:txPr><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" '
                               'header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>')},
 13: {},
 14: {},
 15: {'xl/charts/chart5.xml': (("'Dashboard Apoyos'!$FD$2:$FD$6", "'Dashboard Apoyos'!$FF$2:$FF$6", "'Dashboard Apoyos'!$FD$2:$FD$6",
                                "'Dashboard Apoyos'!$FE$2:$FE$6"),
                               '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
                               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang '
                               'val="es-MX"/><c:roundedCorners val="0"/><c:chart><c:autoTitleDeleted '
                               'val="1"/><c:plotArea><c:layout/><c:doughnutChart><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order '
                               'val="0"/><c:tx/><c:dPt><c:idx val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="1"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="2"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="3"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="4"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$FD$2:$FD$6</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$FF$2:$FF$6</c:f></c:numRef></c:val></c:ser><c:ser><c:idx val="1"/><c:order val="1"/><c:tx/><c:dPt><c:idx '
                               'val="0"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="E64D65"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="1"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="F28F42"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="2"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="F1C653"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="3"/><c:spPr><a:solidFill><a:srgbClr '
                               'val="35BC7A"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:dPt><c:idx '
                               'val="4"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:dPt><c:cat><c:strRef><c:f>\'Dashboard '
                               "Apoyos'!$FD$2:$FD$6</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Dashboard "
                               'Apoyos\'!$FE$2:$FE$6</c:f></c:numRef></c:val></c:ser><c:firstSliceAng val="270"/><c:holeSize '
                               'val="43"/></c:doughnutChart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea><c:plotVisOnly '
                               'val="0"/><c:dispBlanksAs val="gap"/><c:showDLblsOverMax '
                               'val="0"/></c:chart><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>')}}

ANCHORS = {10: {'chart2.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '16'), ('rowOff', '0'))),
                     ('to', (('col', '16'), ('colOff', '0'), ('row', '28'), ('rowOff', '0')))),
      'chart3.xml': (('from', (('col', '16'), ('colOff', '0'), ('row', '13'), ('rowOff', '0'))),
                     ('to', (('col', '24'), ('colOff', '0'), ('row', '30'), ('rowOff', '0')))),
      'chart4.xml': (('from', (('col', '7'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '15'), ('colOff', '0'), ('row', '47'), ('rowOff', '0')))),
      'chart5.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '7'), ('colOff', '0'), ('row', '47'), ('rowOff', '0'))))},
 11: {'chart2.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '16'), ('rowOff', '0'))),
                     ('to', (('col', '16'), ('colOff', '0'), ('row', '28'), ('rowOff', '0')))),
      'chart3.xml': (('from', (('col', '16'), ('colOff', '0'), ('row', '13'), ('rowOff', '0'))),
                     ('to', (('col', '24'), ('colOff', '0'), ('row', '30'), ('rowOff', '0')))),
      'chart4.xml': (('from', (('col', '7'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '15'), ('colOff', '0'), ('row', '47'), ('rowOff', '0'))))},
 12: {'chart2.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '16'), ('rowOff', '0'))),
                     ('to', (('col', '16'), ('colOff', '0'), ('row', '28'), ('rowOff', '0')))),
      'chart3.xml': (('from', (('col', '16'), ('colOff', '0'), ('row', '13'), ('rowOff', '0'))),
                     ('to', (('col', '24'), ('colOff', '0'), ('row', '30'), ('rowOff', '0')))),
      'chart4.xml': (('from', (('col', '7'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '15'), ('colOff', '0'), ('row', '47'), ('rowOff', '0'))))},
 13: {'chart2.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '16'), ('rowOff', '0'))),
                     ('to', (('col', '16'), ('colOff', '0'), ('row', '28'), ('rowOff', '0')))),
      'chart3.xml': (('from', (('col', '16'), ('colOff', '0'), ('row', '13'), ('rowOff', '0'))),
                     ('to', (('col', '24'), ('colOff', '0'), ('row', '30'), ('rowOff', '0')))),
      'chart4.xml': (('from', (('col', '7'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '15'), ('colOff', '0'), ('row', '47'), ('rowOff', '0'))))},
 14: {'chart2.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '16'), ('rowOff', '0'))),
                     ('to', (('col', '16'), ('colOff', '0'), ('row', '28'), ('rowOff', '0')))),
      'chart3.xml': (('from', (('col', '16'), ('colOff', '0'), ('row', '13'), ('rowOff', '0'))),
                     ('to', (('col', '24'), ('colOff', '0'), ('row', '30'), ('rowOff', '0')))),
      'chart4.xml': (('from', (('col', '7'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '15'), ('colOff', '0'), ('row', '47'), ('rowOff', '0'))))},
 15: {'chart2.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '16'), ('rowOff', '0'))),
                     ('to', (('col', '16'), ('colOff', '0'), ('row', '28'), ('rowOff', '0')))),
      'chart3.xml': (('from', (('col', '16'), ('colOff', '0'), ('row', '13'), ('rowOff', '0'))),
                     ('to', (('col', '24'), ('colOff', '0'), ('row', '30'), ('rowOff', '0')))),
      'chart4.xml': (('from', (('col', '7'), ('colOff', '0'), ('row', '32'), ('rowOff', '0'))),
                     ('to', (('col', '15'), ('colOff', '0'), ('row', '47'), ('rowOff', '0')))),
      'chart5.xml': (('from', (('col', '0'), ('colOff', '0'), ('row', '33'), ('rowOff', '0'))),
                     ('to', (('col', '4'), ('colOff', '0'), ('row', '39'), ('rowOff', '0'))))}}

def charts_for(version):
    if version not in CHART_CHANGES:
        raise ValueError("version must be 10..15")
    out = {}
    for v in range(10, version + 1):
        for part, value in CHART_CHANGES[v].items():
            if value is None:
                del out[part]
            else:
                out[part] = value
    return out
