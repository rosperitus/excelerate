//! Copying a sheet: Excel's Move or Copy with "Create a copy" ticked.
//!
//! A sheet is more than its cells. Its drawing, charts, pictures, comment
//! boxes and pivot tables live in parts of the package, and two sheets
//! pointing at one drawing is a file Excel repairs. So the copy gets parts of
//! its own: every part the sheet reaches through its relationships is copied
//! under a fresh name, and the relationships between the copies point at the
//! copies. What belongs to the workbook rather than to the sheet - a pivot
//! cache, a picture's bytes - stays shared.
//!
//! Everything on the copy that names the original sheet is pointed at the
//! copy instead: `=Data!A1` written on `Data` reads `'Data (2)'!A1` on the
//! copy, and so does a chart series, a validation list, a conditional format
//! and a name that belonged to the sheet. Formulas elsewhere in the workbook
//! keep reading the original.

use super::{chart, extension, render_qualifier};
use crate::coordinate::scan_formula;
use crate::error::{Error, Result};
use crate::model::sparkline::SparklineGroup;
use crate::model::{CellValue, DefinedName, OpaquePart, Spreadsheet, Worksheet};
use crate::reader::chart::children;
use crate::reader::xlsx::{rels_path_for, resolve};
use core::ops::Range;

/// Relationship kinds the copy shares with the original rather than copying:
/// parts of the workbook, and a picture's bytes, which nothing edits.
const SHARED: [&str; 4] = [
    "pivotCacheDefinition",
    "slicerCache",
    "timelineCache",
    "image",
];

/// Relationship kinds the copy goes without.
///
/// A slicer and a timeline carry a name unique in the workbook and a cache
/// that lists the reports it drives, and a threaded comment carries an id
/// unique in the workbook. The comment's note stays, written from the model.
// ponytail: the copy loses slicers, timelines and threads; giving it its own
// needs fresh names and ids, and the caches told about the copied reports.
const DROPPED: [&str; 3] = ["slicer", "timeline", "threadedComment"];

/// Copies the sheet at `sheet` to the end of the tab bar under `title`, and
/// answers with the index of the copy.
///
/// The copy has the cells, formatting, merges, objects and settings of the
/// original. A formula on the copy that names the original sheet reads the
/// copy; one anywhere else keeps reading the original. A name that belonged
/// to the sheet gets a twin that belongs to the copy, and so does a workbook
/// name that points into the sheet, as Excel does. A table gets the next free
/// name - `Sales` becomes `Sales2` - and the formulas on the copy that used it
/// use the new one. A slicer, a timeline and a threaded comment do not come
/// along; the note under a threaded comment does.
///
/// [`move_sheet`](super::move_sheet) puts the copy elsewhere.
///
/// # Errors
/// [`Error::SheetIndexOutOfRange`] if there is no such sheet,
/// [`Error::DuplicateSheetName`] if a sheet already has the title, and
/// whatever [`Worksheet::set_title`] rejects the title with. The workbook is
/// left as it was.
pub fn copy_sheet(book: &mut Spreadsheet, sheet: usize, title: &str) -> Result<usize> {
    let source = book
        .sheet(sheet)
        .ok_or(Error::SheetIndexOutOfRange(sheet))?;
    let from = source.title().to_owned();
    let mut copy = source.clone();
    copy.set_title(title)?;
    if book.sheet_by_name(title).is_some() {
        return Err(Error::DuplicateSheetName(title.to_owned()));
    }
    // Two selected tabs is a group in Excel: whatever is typed goes into both.
    copy.view.tab_selected = false;
    let renamed = rename_tables(book, &mut copy);
    let rewrite = |formula: &str| {
        let formula = scan_formula(
            formula,
            |_, _| None,
            |names: &[String]| match names {
                [one] if one.eq_ignore_ascii_case(&from) => {
                    Some(render_qualifier(&[title.to_owned()], Clone::clone))
                }
                _ => None,
            },
        );
        retable(&formula, &renamed)
    };

    copy.attachments.retain(|a| !DROPPED.contains(&a.role()));
    copy.slicers.clear();
    copy.extensions = copy.extensions.take().and_then(|ext| without_dropped(&ext));
    let roots: Vec<String> = copy
        .attachments
        .iter()
        .filter(|a| !SHARED.contains(&a.role()))
        .map(|a| a.target.clone())
        .collect();
    let moved = copy_parts(book, &roots);
    repoint(&mut copy, &moved);
    for (_, fresh) in &moved {
        rewrite_chart_part(book, fresh, &rewrite);
    }
    rewrite_formulas(&mut copy, &rewrite);

    let index = book.sheets().len();
    let names = twin_names(book, sheet, index, &from, &rewrite);
    book.add_sheet(copy)?;
    book.defined_names.extend(names);
    Ok(index)
}

/// Gives every table of the copy a name and an id nothing in the workbook
/// uses, and answers with the old and new names.
fn rename_tables(book: &Spreadsheet, copy: &mut Worksheet) -> Vec<(String, String)> {
    let mut taken: Vec<String> = book
        .sheets()
        .iter()
        .flat_map(|s| &s.tables)
        .flat_map(|t| [t.name.clone(), t.display_name.clone()])
        .chain(book.defined_names.iter().map(|n| n.name.clone()))
        .collect();
    let mut next_id = book
        .sheets()
        .iter()
        .flat_map(|s| &s.tables)
        .map(|t| t.id)
        .max()
        .unwrap_or(0);
    let mut renamed = Vec::new();
    for table in &mut copy.tables {
        let stem = table
            .display_name
            .trim_end_matches(|c: char| c.is_ascii_digit());
        let fresh = (2..=u32::MAX)
            .map(|n| format!("{stem}{n}"))
            .find(|name| !taken.iter().any(|t| t.eq_ignore_ascii_case(name)))
            .unwrap_or_default();
        taken.push(fresh.clone());
        next_id += 1;
        table.id = next_id;
        renamed.push((table.display_name.clone(), fresh.clone()));
        table.name.clone_from(&fresh);
        table.display_name = fresh;
    }
    renamed
}

/// A formula with every table in `renamed` called by its new name.
///
/// A table is named in front of `[` or alone; a name in front of `(` is a
/// function.
fn retable(formula: &str, renamed: &[(String, String)]) -> String {
    if renamed.is_empty() {
        return formula.to_owned();
    }
    scan_formula(
        formula,
        |_, s| {
            let len = s
                .iter()
                .take_while(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\'))
                .count();
            if len == 0 || s.get(len) == Some(&'(') {
                return None;
            }
            let word: String = s[..len].iter().collect();
            renamed
                .iter()
                .find(|(old, _)| old.eq_ignore_ascii_case(&word))
                .map(|(_, new)| (len, new.clone()))
        },
        |_| None,
    )
}

/// Runs `rewrite` over every formula of the copy: cells, rules, sparklines,
/// charts, controls and table columns.
fn rewrite_formulas(copy: &mut Worksheet, rewrite: &impl Fn(&str) -> String) {
    let changed: Vec<_> = copy
        .iter()
        .filter_map(|(at, cell)| match &cell.value {
            CellValue::Formula { formula, .. } => {
                let text = rewrite(formula);
                (&text != formula).then_some((at, text))
            }
            _ => None,
        })
        .collect();
    for (at, text) in changed {
        // The cached value stays: the copy holds what the original did, so
        // the formula answers the same.
        if let CellValue::Formula { formula, .. } = &mut copy.entry(at).value {
            *formula = text;
        }
    }
    for formula in super::rule_formulas(copy) {
        *formula = rewrite(formula);
    }
    for formula in copy
        .sparklines
        .iter_mut()
        .flat_map(SparklineGroup::formulas_mut)
    {
        *formula = rewrite(formula);
    }
    if let Some(ext) = copy.extensions.take() {
        copy.extensions = Some(extension::rewrite(&ext, rewrite, None));
    }
    chart::rewrite_sheet_model(copy, rewrite);
}

/// The names the copy gets: a twin of each name that belonged to the
/// original, and a twin of each workbook name pointing into it, both
/// belonging to the copy and reading it.
fn twin_names(
    book: &Spreadsheet,
    sheet: usize,
    index: usize,
    from: &str,
    rewrite: &impl Fn(&str) -> String,
) -> Vec<DefinedName> {
    let own = |name: &DefinedName| name.sheet == Some(sheet);
    let points_in = |name: &DefinedName| {
        name.sheet.is_none()
            // A name of the sheet's own shadows the workbook's.
            && !book
                .defined_names
                .iter()
                .any(|n| own(n) && n.name.eq_ignore_ascii_case(&name.name))
            && mentions(&name.formula, from)
    };
    book.defined_names
        .iter()
        .filter(|n| own(n) || points_in(n))
        .map(|n| DefinedName {
            sheet: Some(index),
            formula: rewrite(&n.formula),
            ..n.clone()
        })
        .collect()
}

/// Whether a formula names the sheet `title` on its own (not as the end of a
/// 3-D span).
fn mentions(formula: &str, title: &str) -> bool {
    let mut found = false;
    scan_formula(
        formula,
        |_, _| None,
        |names: &[String]| {
            found |= matches!(names, [one] if one.eq_ignore_ascii_case(title));
            None
        },
    );
    found
}

/// Copies each part in `roots` and everything it reaches through its
/// relationships, but for what [`SHARED`] names, under fresh names. Answers
/// with the old and new path of every part copied, in the order copied.
fn copy_parts(book: &mut Spreadsheet, roots: &[String]) -> Vec<(String, String)> {
    let mut moved: Vec<(String, String)> = Vec::new();
    let mut queue: Vec<String> = roots.iter().rev().cloned().collect();
    while let Some(path) = queue.pop() {
        if moved.iter().any(|(old, _)| *old == path) || part(book, &path).is_none() {
            continue;
        }
        let fresh = free_name(book, &path, &moved);
        moved.push((path.clone(), fresh));
        let rels = part(book, &rels_path_for(&path)).map(|p| relationships(&p.data, &path));
        for rel in rels.into_iter().flatten().rev() {
            if !rel.external && !SHARED.contains(&role(&rel.kind)) {
                queue.push(rel.target);
            }
        }
    }
    for (old, new) in &moved {
        let Some(original) = part(book, old) else {
            continue;
        };
        let mut copied = vec![OpaquePart {
            path: new.clone(),
            ..original.clone()
        }];
        if let Some(rels) = part(book, &rels_path_for(old)) {
            copied.push(OpaquePart {
                path: rels_path_for(new),
                content_type: rels.content_type.clone(),
                data: repointed_rels(&rels.data, old, &moved),
            });
        }
        book.parts.extend(copied);
    }
    moved
}

fn part<'a>(book: &'a Spreadsheet, path: &str) -> Option<&'a OpaquePart> {
    book.parts.iter().find(|p| p.path == path)
}

fn role(kind: &str) -> &str {
    kind.rsplit('/').next().unwrap_or(kind)
}

/// A name for a copy of `path` in the same folder, numbered as the format
/// numbers parts - `drawing1.xml`, `drawing2.xml` - and used by nothing yet.
fn free_name(book: &Spreadsheet, path: &str, moved: &[(String, String)]) -> String {
    let (dir, file) = path.rsplit_once('/').unwrap_or(("", path));
    let (stem, ext) = file.rsplit_once('.').map_or((file, ""), |(s, e)| (s, e));
    let stem = stem.trim_end_matches(|c: char| c.is_ascii_digit());
    (1..=u32::MAX)
        .map(|n| {
            let name = if ext.is_empty() {
                format!("{stem}{n}")
            } else {
                format!("{stem}{n}.{ext}")
            };
            if dir.is_empty() {
                name
            } else {
                format!("{dir}/{name}")
            }
        })
        .find(|p| part(book, p).is_none() && !moved.iter().any(|(_, new)| new == p))
        .unwrap_or_default()
}

/// One entry of a relationship part.
struct Relationship {
    kind: String,
    /// The package path it resolves to.
    target: String,
    /// The `Target` attribute as written.
    written: String,
    external: bool,
    /// Where the element sits in the part.
    span: Range<usize>,
}

fn relationships(data: &[u8], part: &str) -> Vec<Relationship> {
    let Ok(xml) = core::str::from_utf8(data) else {
        return Vec::new();
    };
    let base = part.rsplit_once('/').map_or("", |(dir, _)| dir);
    let Some(root) = children(xml)
        .into_iter()
        .find(|n| n.name == "Relationships")
    else {
        return Vec::new();
    };
    root.children()
        .iter()
        .filter(|n| n.name == "Relationship")
        .filter_map(|n| {
            let written = n.attr("Target")?.to_owned();
            Some(Relationship {
                kind: n.attr("Type")?.to_owned(),
                target: resolve(base, &n.attr_text("Target")?),
                written,
                external: n.attr("TargetMode") == Some("External"),
                span: root.inner_start + n.span.start..root.inner_start + n.span.end,
            })
        })
        .collect()
}

/// A copied relationship part, with each target that was copied pointing at
/// its copy. A copy sits in the folder of its original, so only the file
/// name in the target changes.
fn repointed_rels(data: &[u8], part: &str, moved: &[(String, String)]) -> Vec<u8> {
    let Ok(xml) = core::str::from_utf8(data) else {
        return data.to_vec();
    };
    let mut out = String::with_capacity(xml.len());
    let mut last = 0;
    for rel in relationships(data, part) {
        let Some((_, new)) = moved.iter().find(|(old, _)| *old == rel.target) else {
            continue;
        };
        let file = new.rsplit_once('/').map_or(new.as_str(), |(_, f)| f);
        let target = match rel.written.rsplit_once('/') {
            Some((dir, _)) => format!("{dir}/{file}"),
            None => file.to_owned(),
        };
        let element = &xml[rel.span.clone()];
        out.push_str(&xml[last..rel.span.start]);
        out.push_str(&element.replacen(
            &format!("Target=\"{}\"", rel.written),
            &format!("Target=\"{target}\""),
            1,
        ));
        last = rel.span.end;
    }
    out.push_str(&xml[last..]);
    out.into_bytes()
}

/// Points the copy's attachments, and the objects that remember the part
/// they were read from, at the copied parts.
fn repoint(copy: &mut Worksheet, moved: &[(String, String)]) {
    let map = |path: &mut String| {
        if let Some((_, new)) = moved.iter().find(|(old, _)| old == path) {
            path.clone_from(new);
        }
    };
    for attached in &mut copy.attachments {
        map(&mut attached.target);
    }
    for origin in copy.charts.iter_mut().filter_map(|c| c.origin.as_mut()) {
        map(&mut origin.drawing);
        map(&mut origin.part);
    }
    for chart in &mut copy.extended_charts {
        map(&mut chart.part);
        if let Some(origin) = &mut chart.origin {
            map(&mut origin.drawing);
            map(&mut origin.read.part);
        }
    }
    for origin in copy.images.iter_mut().filter_map(|i| i.origin.as_mut()) {
        map(&mut origin.drawing);
    }
    for origin in copy.shapes.iter_mut().filter_map(|s| s.origin.as_mut()) {
        map(&mut origin.drawing);
    }
    for origin in copy
        .pivot_tables
        .iter_mut()
        .filter_map(|p| p.origin.as_mut())
    {
        map(&mut origin.part);
    }
}

/// Rewrites the series of a copied chart part; any other part is left alone.
#[expect(
    clippy::case_sensitive_file_extension_comparisons,
    reason = "a part name inside a package, not a path on a filesystem"
)]
fn rewrite_chart_part(book: &mut Spreadsheet, path: &str, rewrite: &impl Fn(&str) -> String) {
    if !path.starts_with("xl/charts/chart") || !path.ends_with(".xml") {
        return;
    }
    let Some(part) = book.parts.iter_mut().find(|p| p.path == path) else {
        return;
    };
    if let Ok(text) = core::str::from_utf8(&part.data) {
        part.data = chart::map_series(text, rewrite).into_bytes();
    }
}

/// The sheet's `<extLst>` without the entries pointing at what the copy goes
/// without; `None` when nothing is left.
fn without_dropped(ext: &str) -> Option<String> {
    let mut out = String::with_capacity(ext.len());
    let mut rest = ext;
    while let Some(start) = rest.find("<ext ") {
        out.push_str(&rest[..start]);
        let Some(len) = rest[start..].find("</ext>") else {
            break;
        };
        let end = start + len + "</ext>".len();
        let entry = &rest[start..end];
        if !(entry.contains("slicerList") || entry.contains("timelineRef")) {
            out.push_str(entry);
        }
        rest = &rest[end..];
    }
    out.push_str(rest);
    out.contains("<ext ").then_some(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_table_is_renamed_where_formulas_name_it() {
        let renamed = vec![("Sales".to_owned(), "Sales2".to_owned())];
        assert_eq!(
            retable("SUM(Sales[Amount])+COUNT(sales)+Sales2", &renamed),
            "SUM(Sales2[Amount])+COUNT(Sales2)+Sales2"
        );
        assert_eq!(
            retable("\"Sales[x]\"&SALES(1)", &renamed),
            "\"Sales[x]\"&SALES(1)"
        );
    }

    #[test]
    fn a_free_name_keeps_the_folder_and_numbering() {
        let mut book = Spreadsheet::default();
        for path in ["xl/drawings/drawing1.xml", "xl/drawings/drawing2.xml"] {
            book.parts.push(OpaquePart {
                path: path.to_owned(),
                content_type: None,
                data: Vec::new(),
            });
        }
        let moved = vec![(String::new(), "xl/drawings/drawing3.xml".to_owned())];
        assert_eq!(
            free_name(&book, "xl/drawings/drawing1.xml", &moved),
            "xl/drawings/drawing4.xml"
        );
    }

    #[test]
    fn copied_relationships_point_at_the_copies() {
        let rels = br#"<Relationships xmlns="x"><Relationship Id="rId1" Type="t/chart" Target="../charts/chart1.xml"/><Relationship Id="rId2" Type="t/image" Target="../media/image1.png"/></Relationships>"#;
        let moved = vec![(
            "xl/charts/chart1.xml".to_owned(),
            "xl/charts/chart7.xml".to_owned(),
        )];
        let out = String::from_utf8(repointed_rels(rels, "xl/drawings/drawing1.xml", &moved))
            .unwrap_or_default();
        assert!(out.contains(r#"Target="../charts/chart7.xml""#), "{out}");
        assert!(out.contains(r#"Target="../media/image1.png""#), "{out}");
    }

    #[test]
    fn slicer_entries_leave_the_extension_list() {
        let ext = r#"<extLst><ext uri="a"><x14:slicerList/></ext><ext uri="b"><x14:sparklineGroups/></ext></extLst>"#;
        assert_eq!(
            without_dropped(ext).as_deref(),
            Some(r#"<extLst><ext uri="b"><x14:sparklineGroups/></ext></extLst>"#)
        );
        assert_eq!(
            without_dropped(r#"<extLst><ext uri="a"><x14:slicerList/></ext></extLst>"#),
            None
        );
    }
}
