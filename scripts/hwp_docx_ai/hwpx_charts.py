"""Repair Hancom chart element order without rewriting formulas, caches or points."""
from lxml import etree as E

if __package__:
    from .hwpx_xml import local,q,xml
else:
    from hwpx_xml import local,q,xml

AXIS="axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt"
ORDERS={
    "chartSpace":"date1904 lang roundedCorners AlternateContent style clrMapOvr pivotSource protection chart spPr txPr externalData printSettings userShapes extLst",
    "catAx":AXIS+" auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl extLst",
    "valAx":AXIS+" crossBetween majorUnit minorUnit dispUnits extLst",
    "dateAx":AXIS+" auto lblOffset baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit extLst",
    "serAx":AXIS+" tickLblSkip tickMarkSkip extLst",
}


def normalize_chart(data):
    root=xml(data)
    if root.tag!=q("c:chartSpace"):raise ValueError("Unsupported chart namespace")
    for el in list(root.iter()):
        name=local(el)
        order=ORDERS.get(name)
        if name=="ser" and local(el.getparent()) in ("barChart","bar3DChart"):
            order="idx order tx spPr invertIfNegative pictureOptions dPt dLbls trendline errBars cat val shape extLst"
        if name=="dLbls":
            delete=el.find(q("c:delete"))
            if delete is not None and len(el)>1:
                # ECMA-376 defines mutually exclusive delete and formatting choices.
                if delete.get("val","1") in ("1","true"):
                    for child in list(el):
                        if child is not delete and local(child) not in ("dLbl","extLst"):el.remove(child)
                else:el.remove(delete)
        if order:
            rank={k:i for i,k in enumerate(order.split())}
            el[:]=sorted(el,key=lambda c:rank.get(local(c),len(rank)))
    # Word rejects some stacked charts with Excel's outside-end data label
    # placement. Inside-center is valid for both stacked bar variants.
    for chart in root.iter(q("c:barChart")):
        grouping=chart.find(q("c:grouping"))
        if grouping is not None and grouping.get("val") in ("stacked","percentStacked"):
            for position in chart.iter(q("c:dLblPos")):
                if position.get("val")=="outEnd":position.set("val","ctr")
    return E.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)


def series_signature(data):
    root=xml(data)
    return [(local(ser.getparent()),tuple((local(n),tuple(sorted(n.attrib.items())),n.text or "")
            for node in ser if local(node) in ("idx","order","tx","cat","val","xVal","yVal","bubbleSize")
            for n in node.iter())) for ser in root.iter(q("c:ser"))]

