use rust_xlsxwriter::{Color, Format, FormatAlign, FormatBorder};

/// 按逻辑类型成组保存的普通/高亮单元格样式。
pub(crate) struct CellFormats {
    pub(crate) text_left: Format,
    pub(crate) text_center: Format,
    pub(crate) text_right: Format,
    pub(crate) money: Format,
    pub(crate) percent: Format,
    pub(crate) date: Format,
    pub(crate) datetime: Format,
}

impl CellFormats {
    fn with_background(&self, bg: Color) -> Self {
        Self {
            text_left: self.text_left.clone().set_background_color(bg),
            text_center: self.text_center.clone().set_background_color(bg),
            text_right: self.text_right.clone().set_background_color(bg),
            money: self.money.clone().set_background_color(bg),
            percent: self.percent.clone().set_background_color(bg),
            date: self.date.clone().set_background_color(bg),
            datetime: self.datetime.clone().set_background_color(bg),
        }
    }
}

/// Shared styling formats for Excel generation
pub(crate) struct StylePool {
    pub(crate) title: Format,
    pub(crate) subtitle: Format,
    pub(crate) section_header: Format,
    pub(crate) col_header: Format,
    pub(crate) col_header_center: Format,
    pub(crate) tip_row: Format,

    pub(crate) text_left: Format,
    pub(crate) text_center: Format,
    pub(crate) text_right: Format,

    pub(crate) int_count: Format,
    pub(crate) money: Format,
    pub(crate) percent: Format,

    pub(crate) subtotal_text_center: Format,
    pub(crate) subtotal_text_right: Format,
    pub(crate) subtotal_int_count: Format,
    pub(crate) subtotal_money: Format,
    pub(crate) subtotal_percent: Format,

    pub(crate) date: Format,
    pub(crate) datetime: Format,

    pub(crate) normal_cells: CellFormats,
    pub(crate) highlight_cells: CellFormats,
}

impl Default for StylePool {
    fn default() -> Self {
        let border_color = Color::RGB(0xD9D9D9);
        let border_style = FormatBorder::Thin;
        let font_family = "微软雅黑";

        let base = Format::new()
            .set_font_name(font_family)
            .set_font_size(11)
            .set_align(FormatAlign::VerticalCenter)
            .set_border(border_style)
            .set_border_color(border_color);

        let title = Format::new()
            .set_font_name(font_family)
            .set_font_size(18)
            .set_bold()
            .set_font_color(Color::White)
            .set_background_color(Color::RGB(0x1F4E78))
            .set_align(FormatAlign::Center)
            .set_align(FormatAlign::VerticalCenter);

        let subtitle = Format::new()
            .set_font_name(font_family)
            .set_font_size(11)
            .set_align(FormatAlign::Left)
            .set_align(FormatAlign::VerticalCenter);

        let section_header = base
            .clone()
            .set_font_size(12)
            .set_bold()
            .set_font_color(Color::White)
            .set_background_color(Color::RGB(0x1F4E78))
            .set_align(FormatAlign::Center);

        let col_header = base
            .clone()
            .set_bold()
            .set_font_color(Color::White)
            .set_background_color(Color::RGB(0x5B9BD5))
            .set_align(FormatAlign::Left);

        let col_header_center = col_header.clone().set_align(FormatAlign::Center);

        let tip_row = base
            .clone()
            .set_bold()
            .set_font_color(Color::Black)
            .set_background_color(Color::RGB(0xD9EAF7))
            .set_align(FormatAlign::Left);

        let text_left = base.clone().set_align(FormatAlign::Left);
        let text_center = base.clone().set_align(FormatAlign::Center);
        let text_right = base.clone().set_align(FormatAlign::Right);

        let int_count = base
            .clone()
            .set_num_format("#,##0")
            .set_align(FormatAlign::Right);

        let money = base
            .clone()
            .set_num_format("#,##0.00;[Red]-#,##0.00")
            .set_align(FormatAlign::Right);

        let percent = base
            .clone()
            .set_num_format("0.00%")
            .set_align(FormatAlign::Right);

        let subtotal_bg = Color::RGB(0xD9EAF7);
        let subtotal_text_center = text_center
            .clone()
            .set_bold()
            .set_background_color(subtotal_bg);
        let subtotal_text_right = text_right
            .clone()
            .set_bold()
            .set_background_color(subtotal_bg);
        let subtotal_int_count = int_count
            .clone()
            .set_bold()
            .set_background_color(subtotal_bg);
        let subtotal_money = money.clone().set_bold().set_background_color(subtotal_bg);
        let subtotal_percent = percent.clone().set_bold().set_background_color(subtotal_bg);

        let date = base
            .clone()
            .set_num_format("yyyy-mm-dd")
            .set_align(FormatAlign::Center);

        let datetime = base
            .clone()
            .set_num_format("yyyy-mm-dd hh:mm:ss")
            .set_align(FormatAlign::Center);

        let normal_cells = CellFormats {
            text_left: text_left.clone(),
            text_center: text_center.clone(),
            text_right: text_right.clone(),
            money: money.clone(),
            percent: percent.clone(),
            date: date.clone(),
            datetime: datetime.clone(),
        };
        let highlight_cells = normal_cells.with_background(Color::RGB(0xFFF2CC));

        Self {
            title,
            subtitle,
            section_header,
            col_header,
            col_header_center,
            tip_row,
            text_left,
            text_center,
            text_right,
            int_count,
            money,
            percent,
            subtotal_text_center,
            subtotal_text_right,
            subtotal_int_count,
            subtotal_money,
            subtotal_percent,
            date,
            datetime,
            normal_cells,
            highlight_cells,
        }
    }
}
