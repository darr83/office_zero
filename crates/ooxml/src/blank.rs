//! Blank documents Office Zero creates itself.
//!
//! Each package is the smallest one that is valid against ECMA-376 and opens
//! cleanly: no placeholder content, A4 pages, widescreen slides.

use oz_opc::{Compression, OpcError, Package, Part};

use crate::DocumentKind;

const XML_DECL: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS_CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const NS_PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_S: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
const NS_A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CT_PREFIX: &str = "application/vnd.openxmlformats-officedocument";

/// Creates a blank document of the given kind.
pub fn create(kind: DocumentKind) -> Result<Package, OpcError> {
    match kind {
        DocumentKind::Writer => document(),
        DocumentKind::Sheets => workbook(),
        DocumentKind::Slides => presentation(),
    }
}

/// A blank A4 Word document with one empty paragraph.
pub fn document() -> Result<Package, OpcError> {
    let content_types = content_types(&[
        ("/word/document.xml", "wordprocessingml.document.main+xml"),
        ("/word/styles.xml", "wordprocessingml.styles+xml"),
    ]);
    let body = format!(
        r#"{XML_DECL}
<w:document xmlns:w="{NS_W}"><w:body><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>"#
    );
    let styles = format!(
        r#"{XML_DECL}
<w:styles xmlns:w="{NS_W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Times New Roman"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>"#
    );
    Package::from_parts(vec![
        part("[Content_Types].xml", content_types),
        part("_rels/.rels", root_rels("word/document.xml")),
        part("word/document.xml", body),
        part(
            "word/_rels/document.xml.rels",
            rels(&[("rId1", "styles", "styles.xml")]),
        ),
        part("word/styles.xml", styles),
    ])
}

/// A blank Excel workbook with one empty sheet.
pub fn workbook() -> Result<Package, OpcError> {
    let content_types = content_types(&[
        ("/xl/workbook.xml", "spreadsheetml.sheet.main+xml"),
        ("/xl/worksheets/sheet1.xml", "spreadsheetml.worksheet+xml"),
        ("/xl/styles.xml", "spreadsheetml.styles+xml"),
    ]);
    let workbook = format!(
        r#"{XML_DECL}
<workbook xmlns="{NS_S}" xmlns:r="{NS_REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let sheet = format!(
        r#"{XML_DECL}
<worksheet xmlns="{NS_S}"><sheetData/></worksheet>"#
    );
    let styles = format!(
        r#"{XML_DECL}
<styleSheet xmlns="{NS_S}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
    );
    Package::from_parts(vec![
        part("[Content_Types].xml", content_types),
        part("_rels/.rels", root_rels("xl/workbook.xml")),
        part("xl/workbook.xml", workbook),
        part(
            "xl/_rels/workbook.xml.rels",
            rels(&[
                ("rId1", "worksheet", "worksheets/sheet1.xml"),
                ("rId2", "styles", "styles.xml"),
            ]),
        ),
        part("xl/worksheets/sheet1.xml", sheet),
        part("xl/styles.xml", styles),
    ])
}

/// A blank widescreen PowerPoint presentation with one empty slide.
pub fn presentation() -> Result<Package, OpcError> {
    let content_types = content_types(&[
        (
            "/ppt/presentation.xml",
            "presentationml.presentation.main+xml",
        ),
        (
            "/ppt/slideMasters/slideMaster1.xml",
            "presentationml.slideMaster+xml",
        ),
        (
            "/ppt/slideLayouts/slideLayout1.xml",
            "presentationml.slideLayout+xml",
        ),
        ("/ppt/slides/slide1.xml", "presentationml.slide+xml"),
        ("/ppt/theme/theme1.xml", "theme+xml"),
    ]);
    let ns = format!(r#"xmlns:a="{NS_A}" xmlns:r="{NS_REL}" xmlns:p="{NS_P}""#);
    let empty_tree = r#"<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>"#;

    let presentation = format!(
        r#"{XML_DECL}
<p:presentation {ns}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>"#
    );
    let master = format!(
        r#"{XML_DECL}
<p:sldMaster {ns}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>{empty_tree}</p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>"#
    );
    let layout = format!(
        r#"{XML_DECL}
<p:sldLayout {ns} type="blank" preserve="1"><p:cSld name="Blank">{empty_tree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"#
    );
    let slide = format!(
        r#"{XML_DECL}
<p:sld {ns}><p:cSld>{empty_tree}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"#
    );

    Package::from_parts(vec![
        part("[Content_Types].xml", content_types),
        part("_rels/.rels", root_rels("ppt/presentation.xml")),
        part("ppt/presentation.xml", presentation),
        part(
            "ppt/_rels/presentation.xml.rels",
            rels(&[
                ("rId1", "slideMaster", "slideMasters/slideMaster1.xml"),
                ("rId2", "slide", "slides/slide1.xml"),
                ("rId3", "theme", "theme/theme1.xml"),
            ]),
        ),
        part("ppt/slideMasters/slideMaster1.xml", master),
        part(
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            rels(&[
                ("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                ("rId2", "theme", "../theme/theme1.xml"),
            ]),
        ),
        part("ppt/slideLayouts/slideLayout1.xml", layout),
        part(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            rels(&[("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")]),
        ),
        part("ppt/slides/slide1.xml", slide),
        part(
            "ppt/slides/_rels/slide1.xml.rels",
            rels(&[("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")]),
        ),
        part("ppt/theme/theme1.xml", theme()),
    ])
}

fn theme() -> String {
    let colour =
        |name: &str, hex: &str| format!(r#"<a:{name}><a:srgbClr val="{hex}"/></a:{name}>"#);
    let colours = [
        colour("dk2", "1B1D22"),
        colour("lt2", "F3F4F6"),
        colour("accent1", "2563EB"),
        colour("accent2", "C2410C"),
        colour("accent3", "15803D"),
        colour("accent4", "B58100"),
        colour("accent5", "7C3AED"),
        colour("accent6", "0E7490"),
        colour("hlink", "1D4ED8"),
        colour("folHlink", "6D28D9"),
    ]
    .concat();
    let fill = r#"<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>"#;
    let fills = fill.repeat(3);
    let lines: String = [6350, 12700, 19050]
        .iter()
        .map(|width| {
            format!(
                r#"<a:ln w="{width}" cap="flat" cmpd="sng" algn="ctr">{fill}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>"#
            )
        })
        .collect();
    let effects = "<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3);
    let fonts = |tag: &str, face: &str| {
        format!(
            r#"<a:{tag}><a:latin typeface="{face}"/><a:ea typeface=""/><a:cs typeface=""/></a:{tag}>"#
        )
    };
    format!(
        r#"{XML_DECL}
<a:theme xmlns:a="{NS_A}" name="Office Zero"><a:themeElements><a:clrScheme name="Office Zero"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>{colours}</a:clrScheme><a:fontScheme name="Office Zero">{major}{minor}</a:fontScheme><a:fmtScheme name="Office Zero"><a:fillStyleLst>{fills}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst><a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{fills}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#,
        major = fonts("majorFont", "Calibri Light"),
        minor = fonts("minorFont", "Calibri"),
    )
}

fn part(name: &str, xml: String) -> Part {
    Part {
        name: name.to_string(),
        data: xml.into_bytes(),
        compression: Compression::Deflated,
    }
}

fn content_types(overrides: &[(&str, &str)]) -> String {
    let overrides: String = overrides
        .iter()
        .map(|(name, kind)| {
            format!(r#"<Override PartName="{name}" ContentType="{CT_PREFIX}.{kind}"/>"#)
        })
        .collect();
    format!(
        r#"{XML_DECL}
<Types xmlns="{NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>"#
    )
}

fn root_rels(main_part: &str) -> String {
    rels(&[("rId1", "officeDocument", main_part)])
}

fn rels(entries: &[(&str, &str, &str)]) -> String {
    let entries: String = entries
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{NS_REL}/{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(
        r#"{XML_DECL}
<Relationships xmlns="{NS_PKG_REL}">{entries}</Relationships>"#
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::inspect;

    fn assert_well_formed(part: &Part) {
        if let Err(error) = oz_opc::xml::check_well_formed(&part.name, &part.data) {
            panic!("{error}");
        }
    }

    fn assert_sound(kind: DocumentKind) {
        let package = create(kind).expect("creates");
        for part in package.parts() {
            assert_well_formed(part);
            assert!(
                package.content_type_of(&part.name).is_some(),
                "{} has no content type",
                part.name
            );
        }
        // Every relationship must point at a part that exists.
        let mut sources = vec![String::new()];
        sources.extend(package.parts().iter().map(|p| p.name.clone()));
        for source in sources {
            for rel in package.relationships(&source).expect("rels parse") {
                let target = rel.resolve(&source).expect("internal target");
                assert!(
                    package.part(&target).is_some(),
                    "{source} points at missing part {target}"
                );
            }
        }
        let info = inspect(&package).expect("inspects");
        assert_eq!(info.kind, kind);
        assert!(!info.has_macros);
        assert_eq!(info.external_links, 0);

        // And it must survive being written and read back.
        let again = Package::from_bytes(&package.to_bytes().expect("writes")).expect("reads");
        assert_eq!(package, again);
    }

    #[test]
    fn blank_document_is_sound() {
        assert_sound(DocumentKind::Writer);
    }

    #[test]
    fn blank_workbook_is_sound() {
        assert_sound(DocumentKind::Sheets);
    }

    #[test]
    fn blank_presentation_is_sound() {
        assert_sound(DocumentKind::Slides);
    }
}
