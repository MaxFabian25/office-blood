/**
 * A deck that has everything the package reads, written so that a test can repeat any element of it. `{n}` is the number of the copy, and
 * `{100+n}` a number that starts at 100. The first slide has one of each kind of shape, and shapes for each kind of change.
 */
import { workbook } from "./workbook.ts";

const FORMATS = "http://schemas.openxmlformats.org";
const OFFICE = `${FORMATS}/officeDocument/2006/relationships`;
const PACKAGE = `${FORMATS}/package/2006`;
const MICROSOFT = "http://schemas.microsoft.com/office";
const NAMES = `xmlns:a="${FORMATS}/drawingml/2006/main" xmlns:r="${OFFICE}" xmlns:p="${FORMATS}/presentationml/2006/main" xmlns:mc="${FORMATS}/markup-compatibility/2006" xmlns:p14="${MICROSOFT}/powerpoint/2010/main"`;
const PRESENTATION =
  "application/vnd.openxmlformats-officedocument.presentationml.";
const OFFICE_TYPE = "application/vnd.openxmlformats-officedocument.";

/** The content type of each part besides the lists that the package keeps itself. */
const TYPES: Readonly<Record<string, string>> = {
  "ppt/presentation.xml": `${PRESENTATION}presentation.main+xml`,
  "ppt/viewProps.xml": `${PRESENTATION}viewProps+xml`,
  "ppt/tableStyles.xml": `${PRESENTATION}tableStyles+xml`,
  "ppt/fonts/font1.fntdata": "application/x-fontdata",
  "ppt/slides/slide1.xml": `${PRESENTATION}slide+xml`,
  "ppt/slides/slide2.xml": `${PRESENTATION}slide+xml`,
  "ppt/slides/slide3.xml": `${PRESENTATION}slide+xml`,
  "ppt/slides/slide4.xml": `${PRESENTATION}slide+xml`,
  "ppt/slideLayouts/slideLayout1.xml": `${PRESENTATION}slideLayout+xml`,
  "ppt/slideMasters/slideMaster1.xml": `${PRESENTATION}slideMaster+xml`,
  "ppt/notesMasters/notesMaster1.xml": `${PRESENTATION}notesMaster+xml`,
  "ppt/notesSlides/notesSlide1.xml": `${PRESENTATION}notesSlide+xml`,
  "ppt/comments/comment1.xml": `${PRESENTATION}comments+xml`,
  "ppt/tags/tag1.xml": `${PRESENTATION}tags+xml`,
  "ppt/theme/theme1.xml": `${OFFICE_TYPE}theme+xml`,
  "ppt/charts/chart1.xml": `${OFFICE_TYPE}drawingml.chart+xml`,
  "ppt/charts/chart2.xml": `${OFFICE_TYPE}drawingml.chart+xml`,
  "ppt/diagrams/data1.xml": `${OFFICE_TYPE}drawingml.diagramData+xml`,
  "ppt/diagrams/drawing1.xml":
    "application/vnd.ms-office.drawingml.diagramDrawing+xml",
  "ppt/ink/ink1.xml": "application/inkml+xml",
};

const relations = (
  ...list: ReadonlyArray<
    readonly [id: string, type: string, target: string, more?: string]
  >
) =>
  `<Relationships xmlns="${PACKAGE}/relationships">${list.map(([id, type, target, more]) => `<Relationship Id="${id}" Type="${type.includes(":") ? type : `${OFFICE}/${type}`}" Target="${target}"${more ?? ""}/>`).join("")}</Relationships>`;

const about = (kind: string, id: string, name: string, mark = "", more = "") =>
  `<p:nv${kind}Pr><p:cNvPr id="${id}" name="${name}"${more}/><p:cNv${kind}Pr/>${mark === "" ? "<p:nvPr/>" : `<p:nvPr>${mark}</p:nvPr>`}</p:nv${kind}Pr>`;
const AREA = `<a:off x="100" y="200"/><a:ext cx="3000" cy="400"/>`;
const HEAD = `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>`;
const words = (text: string) => `<a:p><a:r><a:t>${text}</a:t></a:r></a:p>`;
const shape = (id: string, name: string, body: string, mark = "") =>
  `<p:sp>${about("Sp", id, name, mark)}<p:spPr/><p:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="none"/></p:style><p:txBody><a:bodyPr/>${body}</p:txBody></p:sp>`;
const frame = (id: string, name: string, uri: string, inside: string) =>
  `<p:graphicFrame>${about("GraphicFrame", id, name)}<p:xfrm>${AREA}</p:xfrm><a:graphic><a:graphicData uri="${uri}">${inside}</a:graphicData></a:graphic></p:graphicFrame>`;
const picture = (id: string, name: string, blip: string, mark = "") =>
  `<p:pic>${about("Pic", id, name, mark, ` descr="Says"`)}<p:blipFill>${blip}<a:srcRect l="1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>${AREA}</a:xfrm></p:spPr></p:pic>`;
const page = (shapes: string, more = "") =>
  `<p:cSld><p:spTree>${HEAD}${shapes}</p:spTree>${more}</p:cSld>`;
const forms = (space: string, now: string, old: string) =>
  `<mc:AlternateContent><mc:Choice xmlns:n="${MICROSOFT}/${space}" Requires="n">${now}</mc:Choice><mc:Fallback>${old}</mc:Fallback></mc:AlternateContent>`;
const SVG_FORM = `<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><s:svgBlip xmlns:s="${MICROSOFT}/drawing/2016/SVG/main" r:embed="rId4"/></a:ext>`;
const LOOK = `<a:rPr lang="en-GB" sz="1800" b="1" i="0" kern="1200"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="Arial"/><a:hlinkClick r:id="rId5" tooltip="a"/></a:rPr>`;
const points = (name: string, texts: ReadonlyArray<string>) =>
  `<c:${name}><c:ptCount val="${String(texts.length)}"/>${texts.map((text, i) => `<c:pt idx="${String(i)}"><c:v>${text}</c:v></c:pt>`).join("")}</c:${name}>`;

const FIRST = [
  `<p:sp><p:nvSpPr><p:cNvPr id="{1000+n}" name="Title"><a:hlinkClick r:id="rId6" action="ppaction://hlinksldjump"/><a:hlinkHover r:id="rId6" action="ppaction://hlinksldjump"/><a:extLst><a:ext uri="i"><i:creationId xmlns:i="${MICROSOFT}/drawing/2014/main" id="{{n}}"/></a:ext></a:extLst></p:cNvPr><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title" idx="0"/><p:custDataLst><p:tags r:id="rId7"/></p:custDataLst></p:nvPr></p:nvSpPr><p:spPr><a:xfrm>${AREA}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00AAFF"/></a:solidFill><a:ln w="1"><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns="1" anchor="ctr"><a:prstTxWarp prst="textNoShape"/><a:normAutofit fontScale="90000"/></a:bodyPr><a:lstStyle/><a:p><a:pPr marL="1" indent="2" lvl="1" algn="ctr"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buChar char="x"/></a:pPr><a:r>${LOOK}<a:t>One {{x}}</a:t></a:r><a:br><a:rPr/></a:br><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr/><a:t>1</a:t></a:fld><a:r><a:rPr><a:hlinkClick r:id="rId6" action="ppaction://hlinksldjump"/></a:rPr><a:t>{{</a:t></a:r><a:r><a:t>x}}</a:t></a:r><a:endParaRPr lang="da-DK"/></a:p><a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr></a:p></p:txBody></p:sp>`,
  picture(
    "3",
    "Photo",
    `<a:blip r:embed="rId3"><a:alphaModFix amt="1"/><a:extLst><a:ext uri="e"><n:imgProps xmlns:n="${MICROSOFT}/drawing/2010/main"><n:imgLayer r:embed="rId8"><n:imgEffect/></n:imgLayer></n:imgProps></a:ext>${SVG_FORM}</a:extLst></a:blip>`,
  ),
  picture(
    "4",
    "Film",
    `<a:blip r:embed="rId3"/>`,
    `<a:videoFile r:link="rId9"/><p:extLst><p:ext uri="m"><p14:media r:embed="rId9"/></p:ext></p:extLst>`,
  ),
  frame("5", "Drawing", "d/diagram", `<d:relIds xmlns:d="d" r:dm="more10"/>`),
  frame(
    "6",
    "Numbers",
    "c/chart",
    `<c:chart xmlns:c="${FORMATS}/drawingml/2006/chart" r:id="more11"/>`,
  ),
  frame(
    "21",
    "More numbers",
    "c/chart",
    `<c:chart xmlns:c="${FORMATS}/drawingml/2006/chart" r:id="more16"/>`,
  ),
  forms(
    "powerpoint/2016/slidezoom",
    frame(
      "7",
      "Zoom",
      "n/slidezoom",
      `<n:sldZm><n:sldZmObj sldId="258" cId="1"><n:zmPr><a:blip r:embed="rId3"/></n:zmPr></n:sldZmObj></n:sldZm>`,
    ),
    picture(
      "7",
      "Zoom",
      `<a:blip r:embed="rId3"><a:hlinkClick r:id="more12" action="ppaction://hlinksldjump"/></a:blip>`,
    ),
  ),
  forms(
    "powerpoint/2016/sectionzoom",
    frame(
      "8",
      "Section",
      "n/sectionzoom",
      `<n:sectionZm><n:sectionZmObj sectionId="{0}"/></n:sectionZm><n:summaryZm><n:summaryZmObj sectionId="{0}"/></n:summaryZm>`,
    ),
    picture("8", "Section", `<a:blip r:embed="rId3"/>`),
  ),
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="9" name="Line"/><p:cNvCxnSpPr><a:stCxn id="3" idx="0"/><a:endCxn id="4" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>`,
  `<p:contentPart r:id="more13"><p14:nvContentPartPr><p14:cNvPr id="10" name="Ink"/></p14:nvContentPartPr></p:contentPart>`,
  `<p:grpSp>${about("GrpSp", "11", "Group")}<p:grpSpPr><a:xfrm>${AREA}</a:xfrm></p:grpSpPr>${shape("12", "Inside", words("in {{x}}"))}<p:grpSp>${about("GrpSp", "13", "Deep")}<p:grpSpPr/>${shape("14", "Deeper", words("in"))}</p:grpSp></p:grpSp>`,
  forms(
    "powerpoint/2012/main",
    shape("15", "New", words("new {{x}}")),
    shape("15", "New", words("old {{x}}")),
  ),
  frame(
    "16",
    "Table",
    "t/table",
    `<a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{T}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="10"/><a:gridCol w="10"/></a:tblGrid><a:tr h="5"><a:tc><a:txBody><a:bodyPr/>${words("cell {{x}}")}</a:txBody><a:tcPr marL="1" anchor="ctr"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:tcPr></a:tc><a:tc gridSpan="1"><a:txBody><a:bodyPr/>${words("b")}</a:txBody></a:tc></a:tr></a:tbl>`,
  ),
  shape(
    "17",
    "Words",
    `<a:p><a:pPr lvl="0"/><a:r><a:rPr sz="900"/><a:t>one {{x}}</a:t></a:r></a:p>${words("two")}`,
    `<p:ph type="body" sz="half" idx="1"/>`,
  ),
  shape(
    "20",
    "Formula",
    `<a:p>${forms("drawing/2010/main", `<n:m><m:r xmlns:m="m"><m:t>y</m:t></m:r></n:m>`, "<a:r><a:t>y {{x}}</a:t></a:r>")}</a:p>`,
  ),
  picture("18", "Last photo", `<a:blip r:embed="rId3"/>`),
  shape("19", "Last", words("last")),
].join("");

const EFFECT = (p14: string) =>
  `<p:transition spd="slow"${p14} advTm="100"><p:push dir="r"/><p:sndAc><p:stSnd><p:snd r:embed="more14" name="ding"/></p:stSnd></p:sndAc></p:transition>`;
const SLIDE = (shapes: string) =>
  `<p:sld ${NAMES}>${page(shapes)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
const LAYOUT = ["slideLayout", "../slideLayouts/slideLayout1.xml"] as const;

/** An ID with the number of a copy behind it is never one of the others, so those from the tenth on have another name. */
export const DECK: Readonly<Record<string, string>> = {
  "[Content_Types].xml": `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/><Default Extension="mp4" ContentType="video/mp4"/><Default Extension="xlsx" ContentType="${OFFICE_TYPE}spreadsheetml.sheet"/><Default Extension="x{n}" ContentType="application/xml"/>${Object.entries(
    TYPES,
  )
    .map(
      ([name, type]) => `<Override PartName="/${name}" ContentType="${type}"/>`,
    )
    .join(
      "",
    )}<Override PartName="/gone{n}.xml" ContentType="application/xml"/></Types>`,
  "_rels/.rels": relations(
    ["rId1", "officeDocument", "ppt/presentation.xml"],
    ["rId{n}x", "extra", "docProps/app.xml"],
  ),
  "ppt/presentation.xml": `<p:presentation ${NAMES}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId3"/><p:sldId id="257" r:id="rId4"/><p:sldId id="258" r:id="rId5"/><p:sldId id="259" r:id="rId6"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/><p:embeddedFontLst><p:embeddedFont><p:font typeface="Font{n}"/><p:regular r:id="fontA"/></p:embeddedFont></p:embeddedFontLst><p:custShowLst><p:custShow name="Short{n}" id="{n}"><p:sldLst><p:sld r:id="rId4"/><p:sld r:id="rId3"/></p:sldLst></p:custShow></p:custShowLst><p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1400" b="1"><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle><p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst><p14:section name="Part" id="{{n}}"><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/><p14:sldId id="258"/><p14:sldId id="{1000+n}"/></p14:sldIdLst></p14:section><p14:section name="End" id="{E}"><p14:sldIdLst><p14:sldId id="259"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst></p:presentation>`,
  "ppt/_rels/presentation.xml.rels": relations(
    ["rId1", "slideMaster", "slideMasters/slideMaster1.xml"],
    ["rId2", "notesMaster", "notesMasters/notesMaster1.xml"],
    ["rId3", "slide", "slides/slide1.xml"],
    ["rId4", "slide", "slides/slide2.xml"],
    ["rId5", "slide", "slides/slide3.xml"],
    ["rId6", "slide", "slides/slide4.xml"],
    ["rId7", "viewProps", "viewProps.xml"],
    ["rId8", "theme", "theme/theme1.xml"],
    ["styles", "tableStyles", "tableStyles.xml"],
    ["fontA", "font", "fonts/font1.fntdata"],
    ["rId{n}x", "extra", "extra.xml"],
  ),
  "ppt/tableStyles.xml": `<a:tblStyleLst ${NAMES} def="{T}"><a:tblStyle styleId="{T}" styleName="Style{n}"><a:wholeTbl><a:tcTxStyle b="on"/><a:tcStyle/></a:wholeTbl></a:tblStyle></a:tblStyleLst>`,
  "ppt/fonts/font1.fntdata": "font",
  "ppt/viewProps.xml": `<p:viewPr ${NAMES}><p:outlineViewPr><p:cViewPr/><p:sldLst><p:sld r:id="rId1" collapse="1"/><p:sld r:id="rId2"/></p:sldLst></p:outlineViewPr></p:viewPr>`,
  "ppt/_rels/viewProps.xml.rels": relations(
    ["rId1", "slide", "slides/slide1.xml"],
    ["rId2", "slide", "slides/slide2.xml"],
  ),
  "ppt/slides/slide1.xml": `<p:sld ${NAMES} show="1">${page(FIRST, `<p:custDataLst><p:tags r:id="rId7"/></p:custDataLst><p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId val="1"/></p:ext></p:extLst>`)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${forms("powerpoint/2010/main", EFFECT(` p14:dur="100"`), EFFECT(""))}<p:timing><p:tnLst><p:par><p:cTn id="1" nodeType="tmRoot"><p:childTnLst><p:par><p:cTn id="{2+n}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="3"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="3" grpId="0"/></p:bldLst></p:timing><p:extLst><p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><q:commentRel xmlns:q="${MICROSOFT}/powerpoint/2018/8/main" r:id="more15"/></p:ext></p:extLst></p:sld>`,
  "ppt/slides/_rels/slide1.xml.rels": relations(
    ["rId1", ...LAYOUT],
    ["rId2", "notesSlide", "../notesSlides/notesSlide1.xml"],
    ["rId3", "image", "../media/image1.png"],
    ["rId4", "image", "../media/image2.svg"],
    ["rId5", "hyperlink", "https://example.com/", ` TargetMode="External"`],
    ["rId6", "slide", "slide2.xml"],
    ["rId7", "tags", "../tags/tag1.xml"],
    [
      "rId8",
      "http://schemas.microsoft.com/office/2007/relationships/hdphoto",
      "../media/image1.png",
    ],
    ["rId9", "video", "../media/media1.mp4"],
    ["more10", "diagramData", "../diagrams/data1.xml"],
    ["more11", "chart", "../charts/chart1.xml"],
    ["more12", "slide", "slide3.xml"],
    ["more13", "customXml", "../ink/ink1.xml"],
    ["more14", "audio", "../media/media1.mp4"],
    ["more15", "comments", "../comments/comment1.xml"],
    ["more16", "chart", "../charts/chart2.xml"],
    [
      "more17",
      "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing",
      "../diagrams/drawing1.xml",
    ],
    ["rId{n}x", "hyperlink", "https://example.com/", ` TargetMode="External"`],
    ["rId{n}y", "slide", "slide2.xml"],
    ["rId{n}z", "extra", "extra{n}.xml"],
  ),
  "ppt/slides/slide2.xml": SLIDE(shape("2", "Second", words("two {{x}}"))),
  "ppt/slides/_rels/slide2.xml.rels": relations(
    ["rId1", ...LAYOUT],
    ["rId{n}x", "extra", "../tags/tag1.xml"],
  ),
  "ppt/slides/slide3.xml": SLIDE(
    shape(
      "2",
      "Third",
      `<a:p><a:r><a:rPr><a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump"/></a:rPr><a:t>to the second</a:t></a:r></a:p>`,
    ),
  ),
  "ppt/slides/_rels/slide3.xml.rels": relations(
    ["rId1", ...LAYOUT],
    ["rId2", "slide", "slide2.xml"],
  ),
  "ppt/slides/slide4.xml": SLIDE(shape("2", "Fourth", words("four"))),
  "ppt/slides/_rels/slide4.xml.rels": relations(["rId1", ...LAYOUT]),
  "ppt/slideLayouts/slideLayout1.xml": `<p:sldLayout ${NAMES} type="obj"><p:cSld name="Title and text"><p:spTree>${HEAD}<p:sp>${about("Sp", "2", "Title", `<p:ph type="title"/>`)}<p:spPr><a:xfrm>${AREA}</a:xfrm></p:spPr></p:sp><p:sp>${about("Sp", "3", "Words", `<p:ph idx="{1+n}"/>`)}<p:spPr><a:xfrm>${AREA}</a:xfrm></p:spPr></p:sp><p:sp>${about("Sp", "4", "Free", `<p:ph type="body" idx="{100000+n}"/>`)}<p:spPr><a:xfrm>${AREA}</a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>`,
  "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relations(
    ["rId1", "slideMaster", "../slideMasters/slideMaster1.xml"],
    ["rId{n}x", "extra", "extra.xml"],
  ),
  "ppt/slideMasters/slideMaster1.xml": `<p:sldMaster ${NAMES}>${page("")}<p:clrMap bg1="lt1" tx1="dk1"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:titleStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`,
  "ppt/slideMasters/_rels/slideMaster1.xml.rels": relations(
    ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
    ["rId2", "theme", "../theme/theme1.xml"],
    ["rId{n}x", "extra", "extra.xml"],
  ),
  "ppt/notesMasters/notesMaster1.xml": `<p:notesMaster ${NAMES}>${page(shape("2", "Notes", words("a"), `<p:ph type="body" idx="1"/>`))}</p:notesMaster>`,
  "ppt/notesMasters/_rels/notesMaster1.xml.rels": relations([
    "rId1",
    "theme",
    "../theme/theme1.xml",
  ]),
  "ppt/notesSlides/notesSlide1.xml": `<p:notes ${NAMES}>${page(`${shape("2", "Page", "<a:p/>", `<p:ph type="sldImg"/>`)}${shape("3", "Notes", words("note {{x}}"), `<p:ph type="body" idx="1"/>`)}`)}</p:notes>`,
  "ppt/notesSlides/_rels/notesSlide1.xml.rels": relations(
    ["rId1", "notesMaster", "../notesMasters/notesMaster1.xml"],
    ["rId2", "slide", "../slides/slide1.xml"],
    ["rId{n}x", "extra", "extra.xml"],
  ),
  "ppt/comments/comment1.xml": `<p:cmLst ${NAMES}><p:cm authorId="0"><p:text>a</p:text></p:cm></p:cmLst>`,
  "ppt/tags/tag1.xml": `<p:tagLst ${NAMES}><p:tag name="A" val="b"/></p:tagLst>`,
  "ppt/theme/theme1.xml": `<a:theme ${NAMES} name="T"><a:themeElements><a:clrScheme name="C"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme></a:themeElements></a:theme>`,
  "ppt/charts/chart1.xml": `<c:chartSpace xmlns:c="${FORMATS}/drawingml/2006/chart" ${NAMES}><c:chart><c:plotArea><c:layout/><c:barChart><c:ser><c:idx val="0"/><c:order val="{n}"/><c:tx><c:strRef><c:f>A1</c:f>${points("strCache", ["Name"])}</c:strRef></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></c:spPr><c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>a</c:v></c:pt><c:pt idx="1"><c:v>b</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>c</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val><c:numRef><c:f>B1</c:f>${points("numCache", ["1", "2.5"])}</c:numRef></c:val></c:ser><c:axId val="1"/></c:barChart><c:lineChart><c:ser><c:order val="0"/><c:tx><c:v>Own</c:v></c:tx><c:cat><c:strRef>${points("strCache", ["a"])}</c:strRef></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>`,
  "ppt/charts/_rels/chart1.xml.rels": relations(
    ["rId1", "package", "../embeddings/book1.xlsx"],
    ["rId{n}x", "extra", "extra.xml"],
  ),
  // Each series has a row of the workbook.
  "ppt/charts/chart2.xml": `<c:chartSpace xmlns:c="${FORMATS}/drawingml/2006/chart" ${NAMES}><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="{n}"/><c:order val="{n}"/><c:tx><c:strRef><c:f>S1!$A\${2+n}</c:f>${points("strCache", ["North"])}</c:strRef></c:tx><c:spPr><a:custGeom><a:pathLst/></a:custGeom><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></c:spPr><c:dLbls><c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl><c:showVal val="1"/></c:dLbls><c:cat><c:strRef><c:f>S1!$B$1:$C$1</c:f>${points("strCache", ["a", "b"])}</c:strRef></c:cat><c:val><c:numRef><c:f>S1!$B\${2+n}:$C\${2+n}</c:f>${points("numCache", ["1", "2.5"]).replace("<c:ptCount", "<c:formatCode>0.0</c:formatCode><c:ptCount")}</c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>`,
  "ppt/charts/_rels/chart2.xml.rels": relations([
    "rId1",
    "package",
    "../embeddings/book2.xlsx",
  ]),
  "ppt/diagrams/data1.xml": `<d:dataModel xmlns:d="d"><d:ptLst><d:pt modelId="1"/></d:ptLst></d:dataModel>`,
  "ppt/diagrams/drawing1.xml": `<d:drawing xmlns:d="${MICROSOFT}/drawing/2008/diagram" ${NAMES}><d:spTree><d:grpSpPr><a:xfrm><a:off x="{n}" y="0"/><a:ext cx="9" cy="9"/><a:chOff x="0" y="0"/><a:chExt cx="9" cy="9"/></a:xfrm></d:grpSpPr></d:spTree></d:drawing>`,
};

/** The smallest PNG, SVG and film that a deck can name. Nothing here looks into them. */
export const MEDIA: ReadonlyArray<readonly [name: string, bytes: Buffer]> = [
  [
    "ppt/media/image1.png",
    Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==",
      "base64",
    ),
  ],
  [
    "ppt/media/image2.svg",
    Buffer.from(
      `<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"/>`,
    ),
  ],
  ["ppt/media/media1.mp4", Buffer.from("film")],
  ["ppt/embeddings/book1.xlsx", Buffer.from("book")],
  [
    "ppt/embeddings/book2.xlsx",
    workbook([
      [
        ["Name", "a", "b"],
        ["North", 1, 2.5],
      ],
    ]),
  ],
  ["ppt/ink/ink1.xml", Buffer.from("<ink/>")],
];

/** The text of a copy, with its number in place of `{n}` and of `{100+n}`. */
export const numbered = (xml: string, n: number) =>
  xml
    .replaceAll("{n}", String(n))
    .replace(/\{(\d+)\+n\}/g, (_, start) => String(Number(start) + n));
