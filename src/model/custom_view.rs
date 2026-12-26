//! Custom views: Excel's View, Custom Views.
//!
//! A custom view is saved state under a name, kept in two places. The
//! workbook lists the views (`<customWorkbookViews>`: the name, the window,
//! the sheet active in it) and each sheet says how it looks in each of them
//! (`<customSheetViews>`, joined to the workbook's by the GUID): zoom,
//! scroll position, panes, selection, whether its rows, columns and filter
//! are part of the view, and the print settings.
//!
//! Which rows and columns a view hides, its print area and its filter's
//! criteria are not in either element: Excel keeps them in hidden defined
//! names, `Z_<GUID without braces and with '_' for '-'>_.wvu.Rows`, `.Cols`,
//! `.PrintArea`, `.PrintTitles` and `.FilterData`, which
//! [`crate::model::Spreadsheet::defined_names`] holds like any other.

use super::{Pane, Selection, SheetViewType, SheetVisibility};
use crate::CellRef;

/// One custom view as the workbook lists it (`<customWorkbookView>`).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct CustomWorkbookView {
    /// The name the Custom Views dialog lists.
    pub name: String,
    /// The view's GUID with its braces, `{2F1A…}`: what each sheet's
    /// [`CustomSheetView::guid`] joins on.
    pub guid: String,
    /// The tab index of the sheet active in the view (`activeSheetId`,
    /// which names a sheet by its id and is renumbered on write).
    pub active_sheet: usize,
    /// The other attributes - the window's size and place, which bars show,
    /// whether print settings and hidden rows and columns are part of the
    /// view (`includePrintSettings`, `includeHiddenRowCol`) - as the file
    /// wrote them. A view made in code with none gets Excel's window.
    pub attributes: Vec<(String, String)>,
}

/// How one sheet looks in one custom view (`<customSheetView>`).
///
/// A new field joins this struct when the model learns more of the element,
/// so build one with `..CustomSheetView::default()`.
#[expect(
    clippy::struct_excessive_bools,
    reason = "the independent switches of one <customSheetView> element"
)]
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CustomSheetView {
    /// The view's GUID with its braces, as in [`CustomWorkbookView::guid`].
    pub guid: String,
    /// Zoom, in percent.
    pub scale: u32,
    /// Display mode.
    pub view: SheetViewType,
    /// First visible cell.
    pub top_left_cell: Option<CellRef>,
    /// Whether the sheet is shown or hidden in the view.
    pub state: SheetVisibility,
    /// Frozen or split panes.
    pub pane: Option<Pane>,
    /// Selection, one entry per pane.
    pub selections: Vec<Selection>,
    /// Whether the view hides rows (`hiddenRows`): which, says the defined
    /// name `.wvu.Rows`.
    pub hidden_rows: bool,
    /// Whether the view hides columns (`hiddenColumns`), named by `.wvu.Cols`.
    pub hidden_columns: bool,
    /// Whether the view has a filter applied (`filter`), its criteria in
    /// `.wvu.FilterData` and the `<autoFilter>` kept in [`Self::markup`].
    pub filter: bool,
    /// Whether the filter's buttons show (`showAutoFilter`).
    pub show_auto_filter: bool,
    /// Whether the view has a print area (`printArea`), named by
    /// `.wvu.PrintArea`.
    pub print_area: bool,
    /// Whether the page is fitted to a number of pages (`fitToPage`).
    pub fit_to_page: bool,
    /// Whether automatic page breaks are drawn (`showPageBreaks`).
    pub show_page_breaks: bool,
    /// Whether cells show formulas (`showFormulas`).
    pub show_formulas: bool,
    /// Whether grid lines are drawn (`showGridLines`).
    pub show_grid_lines: bool,
    /// Whether row and column headings are drawn (`showRowCol`).
    pub show_row_col: bool,
    /// Whether outline symbols are drawn (`outlineSymbols`).
    pub outline_symbols: bool,
    /// Whether zeros are shown (`zeroValues`).
    pub zero_values: bool,
    /// Whether the filter shows unique records only (`filterUnique`).
    pub filter_unique: bool,
    /// Whether the ruler is drawn in page layout (`showRuler`).
    pub show_ruler: bool,
    /// Grid line colour, an index into the palette (`colorId`, 64 for the
    /// automatic colour).
    pub color_id: u32,
    /// The children after the selection - page breaks, margins, print
    /// options, page setup, header and footer, the filter, extensions - as
    /// the file wrote them, each declaring the namespaces it uses. Empty for
    /// a view made in code.
    ///
    /// ponytail: the print settings of a view are carried, not modelled;
    /// parse them with the sheet's own readers if a program has to change
    /// them.
    pub markup: String,
}

impl Default for CustomSheetView {
    fn default() -> Self {
        Self {
            guid: String::new(),
            scale: 100,
            view: SheetViewType::Normal,
            top_left_cell: None,
            state: SheetVisibility::Visible,
            pane: None,
            selections: Vec::new(),
            hidden_rows: false,
            hidden_columns: false,
            filter: false,
            show_auto_filter: false,
            print_area: false,
            fit_to_page: false,
            show_page_breaks: false,
            show_formulas: false,
            show_grid_lines: true,
            show_row_col: true,
            outline_symbols: true,
            zero_values: true,
            filter_unique: false,
            show_ruler: true,
            color_id: 64,
            markup: String::new(),
        }
    }
}

impl CustomSheetView {
    /// The switches by the attribute each is written as, in schema order.
    /// The writer leaves out those equal to [`CustomSheetView::default`].
    pub(crate) fn switches_mut(&mut self) -> [(&'static str, &mut bool); 14] {
        [
            ("showPageBreaks", &mut self.show_page_breaks),
            ("showFormulas", &mut self.show_formulas),
            ("showGridLines", &mut self.show_grid_lines),
            ("showRowCol", &mut self.show_row_col),
            ("outlineSymbols", &mut self.outline_symbols),
            ("zeroValues", &mut self.zero_values),
            ("fitToPage", &mut self.fit_to_page),
            ("printArea", &mut self.print_area),
            ("filter", &mut self.filter),
            ("showAutoFilter", &mut self.show_auto_filter),
            ("hiddenRows", &mut self.hidden_rows),
            ("hiddenColumns", &mut self.hidden_columns),
            ("filterUnique", &mut self.filter_unique),
            ("showRuler", &mut self.show_ruler),
        ]
    }
}
