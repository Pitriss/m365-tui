//! All rendering. Pure function of `&App` — no state mutation here.

use ratatui::layout::{Constraint, Direction, Layout, Rect};
use ratatui::style::{Color, Modifier, Style};
use ratatui::text::{Line, Span};
use ratatui::widgets::{Block, Borders, Clear, List, ListItem, ListState, Paragraph, Wrap};
use ratatui::Frame;
use ratatui_image::{Resize, StatefulImage};

use m365_core::models::SystemEventClass;

use crate::app::{
    filter_commands, outlook_color_slot_for_preset, App, CalendarView, ChatPollTier, Compose,
    OutlookFocus, Overlay, Screen, TeamsFocus, TeamsMode, NTFY_SNOOZE_HOURS, OUTLOOK_COLOR_SLOTS,
    POLL_SECONDS, POLL_STALE_SECONDS,
};
use crate::diagnostics;

const ACCENT: Color = Color::Cyan;
const DIM: Color = Color::DarkGray;

pub fn render(f: &mut Frame, app: &App) {
    reset_mouse_regions();
    let chunks = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Length(1),
            Constraint::Min(0),
            Constraint::Length(1),
        ])
        .split(f.area());

    // Copy mode takes over the whole frame: one hint row plus borderless,
    // full-width text so a terminal drag-select grabs only the message body.
    if app.copy_mode {
        render_copy_mode(f, app);
        return;
    }

    render_tabs(f, chunks[0], app);
    match app.screen {
        Screen::Outlook => render_outlook(f, chunks[1], app),
        Screen::Teams => render_teams(f, chunks[1], app),
        Screen::Calendar => render_calendar(f, chunks[1], app),
    }
    render_status(f, chunks[2], app);

    if let Some(overlay) = &app.overlay {
        render_overlay(f, app, overlay);
    }
}

/// Full-screen, borderless view of the current message/conversation. No side
/// panes and no borders, so mouse selection captures exactly the text.
fn render_copy_mode(f: &mut Frame, app: &App) {
    let rows = Layout::default()
        .direction(Direction::Vertical)
        .constraints([Constraint::Length(1), Constraint::Min(0)])
        .split(f.area());

    f.render_widget(
        Paragraph::new(Line::from(Span::styled(
            " COPY MODE — drag to select · y yank all · j/k scroll · z/Esc exit ",
            Style::default()
                .fg(Color::Black)
                .bg(ACCENT)
                .add_modifier(Modifier::BOLD),
        ))),
        rows[0],
    );

    let lines = match app.screen {
        Screen::Outlook => email_lines(app).unwrap_or_default(),
        // Copy mode has no sticky date row, so keep the first inline day
        // separator there.
        Screen::Teams => conversation_lines(app, false, true).0,
        Screen::Calendar => Vec::new(),
    };
    let (wrapped, _) = crate::wrap::wrap_all(&lines, rows[1].width as usize);
    let max = (wrapped.len() as u16).saturating_sub(rows[1].height);
    f.render_widget(
        Paragraph::new(wrapped).scroll((app.copy_scroll.min(max), 0)),
        rows[1],
    );
}

const OUTLOOK_TAB_IDLE: &str = "Outlook (F1)  ";
const TEAMS_TAB_IDLE: &str = "Teams (F2)  ";
const CALENDAR_TAB_IDLE: &str = "Calendar (F3)  ";
const TAB_GAP_WIDTH: u16 = 2;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum MouseTarget {
    Screen(Screen),
    Overlay,
    PresenceIndicator,
    PollIndicator,
    NtfyIndicator,
    PresenceOption(usize),
    NtfyOption(usize),
    LinkOption(usize),
    AttachmentOption(usize),
    OutlookCategoryOption(usize),
    OutlookColorOption(usize),
    OutlookInlineLink(usize),
    TeamsInlineLink(usize, usize),
    OutlookFolders,
    OutlookFolderRow(usize),
    OutlookMessages,
    OutlookMessageRow(usize),
    OutlookAttachmentsSummary,
    OutlookReading,
    Calendar,
    CalendarEvent(usize),
    TeamsList,
    TeamsChatRow(usize),
    TeamsBrowseRow(usize),
    TeamsMessages,
    TeamsComposer,
}

#[derive(Default)]
struct MouseRegions {
    overlay: Option<Rect>,
    presence_indicator: Option<Rect>,
    poll_indicator: Option<Rect>,
    ntfy_indicator: Option<Rect>,
    presence_rows: Option<ListRows>,
    ntfy_rows: Option<ListRows>,
    link_options: Vec<(Rect, usize)>,
    attachment_rows: Option<ListRows>,
    outlook_category_rows: Option<ListRows>,
    outlook_color_rows: Option<ListRows>,
    outlook_inline_links: Vec<(Rect, usize)>,
    teams_inline_links: Vec<(Rect, usize, usize)>,
    outlook_tab: Option<Rect>,
    teams_tab: Option<Rect>,
    calendar_tab: Option<Rect>,
    outlook_folders: Option<Rect>,
    outlook_folder_rows: Option<ListRows>,
    outlook_messages: Option<Rect>,
    outlook_message_rows: Option<ListRows>,
    outlook_attachments_summary: Option<Rect>,
    outlook_reading: Option<Rect>,
    calendar: Option<Rect>,
    calendar_rows: Option<ListRows>,
    calendar_events: Vec<(Rect, usize)>,
    teams_list: Option<Rect>,
    teams_chat_rows: Option<ListRows>,
    teams_browse_rows: Option<ListRows>,
    teams_messages: Option<Rect>,
    teams_composer: Option<Rect>,
}

#[derive(Clone, Copy)]
struct ListRows {
    area: Rect,
    offset: usize,
    len: usize,
}

impl ListRows {
    fn index_at(self, column: u16, row: u16) -> Option<usize> {
        if !rect_contains(self.area, column, row) {
            return None;
        }

        let visible_row = usize::from(row.saturating_sub(self.area.y));
        let index = self.offset.saturating_add(visible_row);
        (index < self.len).then_some(index)
    }
}

#[derive(Clone, Copy)]
enum MouseList {
    OutlookFolders,
    OutlookMessages,
    CalendarAgenda,
    TeamsChats,
    TeamsBrowse,
    PresenceOptions,
    NtfyOptions,
    Attachments,
    OutlookCategories,
    OutlookColors,
}

static MOUSE_REGIONS: std::sync::OnceLock<std::sync::Mutex<MouseRegions>> =
    std::sync::OnceLock::new();

fn with_mouse_regions<R>(f: impl FnOnce(&mut MouseRegions) -> R) -> R {
    let mutex = MOUSE_REGIONS.get_or_init(|| std::sync::Mutex::new(MouseRegions::default()));
    let mut regions = mutex
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    f(&mut regions)
}

fn reset_mouse_regions() {
    with_mouse_regions(|regions| *regions = MouseRegions::default());
}

fn register_overlay_region(area: Rect) {
    if area.width == 0 || area.height == 0 {
        return;
    }
    with_mouse_regions(|regions| regions.overlay = Some(area));
}

pub(crate) fn overlay_contains(column: u16, row: u16) -> Option<bool> {
    with_mouse_regions(|regions| regions.overlay.map(|area| rect_contains(area, column, row)))
}

fn rect_contains(rect: Rect, column: u16, row: u16) -> bool {
    column >= rect.x
        && column < rect.x.saturating_add(rect.width)
        && row >= rect.y
        && row < rect.y.saturating_add(rect.height)
}

fn inline_link_marker_index(span: &Span<'_>) -> Option<usize> {
    if span.style.fg != Some(Color::LightBlue)
        || span.style.add_modifier.contains(Modifier::UNDERLINED)
    {
        return None;
    }

    let text = span.content.trim();
    let number = text
        .strip_prefix('[')?
        .strip_suffix(']')?
        .parse::<usize>()
        .ok()?;
    number.checked_sub(1)
}

fn register_inline_link_regions<F>(
    rows: &[Line<'static>],
    area: Rect,
    scroll: u16,
    mut target_for: F,
) where
    F: FnMut(usize, usize) -> Option<MouseTarget>,
{
    if area.width == 0 || area.height == 0 {
        return;
    }

    let viewport_start = usize::from(scroll);
    let viewport_end = viewport_start.saturating_add(usize::from(area.height));
    // A link can wrap over several terminal rows. Keep every underlined chunk
    // until its trailing [n] marker tells us which URL index owns the chunks.
    let mut pending: Vec<(usize, u16, u16)> = Vec::new();

    for (row_index, line) in rows.iter().enumerate() {
        let mut x = 0u16;
        for span in &line.spans {
            let width = u16::try_from(span.width()).unwrap_or(u16::MAX);
            let is_link_text = span.style.fg == Some(Color::LightBlue)
                && span.style.add_modifier.contains(Modifier::UNDERLINED);

            if is_link_text {
                if width > 0 {
                    pending.push((row_index, x, width));
                }
            } else if let Some(link_index) = inline_link_marker_index(span) {
                if width > 0 {
                    pending.push((row_index, x, width));
                }

                if let Some(target) = target_for(row_index, link_index) {
                    for (chunk_row, chunk_x, chunk_width) in pending.drain(..) {
                        if chunk_row < viewport_start || chunk_row >= viewport_end {
                            continue;
                        }
                        if chunk_x >= area.width {
                            continue;
                        }
                        let width = chunk_width.min(area.width.saturating_sub(chunk_x));
                        if width == 0 {
                            continue;
                        }
                        register_mouse_region(
                            target,
                            Rect::new(
                                area.x.saturating_add(chunk_x),
                                area.y.saturating_add((chunk_row - viewport_start) as u16),
                                width,
                                1,
                            ),
                        );
                    }
                } else {
                    pending.clear();
                }
            } else if !span.content.trim().is_empty() {
                // Ordinary visible content ends any unfinished candidate. Pure
                // whitespace is ignored because wrap_line() inserts indentation
                // before a link continuation on the next terminal row.
                pending.clear();
            }

            x = x.saturating_add(width);
        }
    }
}

fn register_list_rows(target: MouseList, area: Rect, offset: usize, len: usize) {
    if area.width == 0 || area.height == 0 || len == 0 {
        return;
    }

    let rows = ListRows { area, offset, len };
    with_mouse_regions(|regions| match target {
        MouseList::OutlookFolders => regions.outlook_folder_rows = Some(rows),
        MouseList::OutlookMessages => regions.outlook_message_rows = Some(rows),
        MouseList::CalendarAgenda => regions.calendar_rows = Some(rows),
        MouseList::TeamsChats => regions.teams_chat_rows = Some(rows),
        MouseList::TeamsBrowse => regions.teams_browse_rows = Some(rows),
        MouseList::PresenceOptions => regions.presence_rows = Some(rows),
        MouseList::NtfyOptions => regions.ntfy_rows = Some(rows),
        MouseList::Attachments => regions.attachment_rows = Some(rows),
        MouseList::OutlookCategories => regions.outlook_category_rows = Some(rows),
        MouseList::OutlookColors => regions.outlook_color_rows = Some(rows),
    });
}

fn register_mouse_region(target: MouseTarget, area: Rect) {
    if area.width == 0 || area.height == 0 {
        return;
    }

    with_mouse_regions(|regions| match target {
        MouseTarget::Screen(Screen::Outlook) => regions.outlook_tab = Some(area),
        MouseTarget::Screen(Screen::Teams) => regions.teams_tab = Some(area),
        MouseTarget::Screen(Screen::Calendar) => regions.calendar_tab = Some(area),
        MouseTarget::OutlookFolders => regions.outlook_folders = Some(area),
        MouseTarget::OutlookMessages => regions.outlook_messages = Some(area),
        MouseTarget::OutlookAttachmentsSummary => regions.outlook_attachments_summary = Some(area),
        MouseTarget::OutlookReading => regions.outlook_reading = Some(area),
        MouseTarget::Calendar => regions.calendar = Some(area),
        MouseTarget::CalendarEvent(index) => regions.calendar_events.push((area, index)),
        MouseTarget::TeamsList => regions.teams_list = Some(area),
        MouseTarget::TeamsMessages => regions.teams_messages = Some(area),
        MouseTarget::TeamsComposer => regions.teams_composer = Some(area),
        MouseTarget::PresenceIndicator => regions.presence_indicator = Some(area),
        MouseTarget::PollIndicator => regions.poll_indicator = Some(area),
        MouseTarget::NtfyIndicator => regions.ntfy_indicator = Some(area),
        MouseTarget::LinkOption(index) => regions.link_options.push((area, index)),
        MouseTarget::OutlookInlineLink(index) => regions.outlook_inline_links.push((area, index)),
        MouseTarget::TeamsInlineLink(message, index) => {
            regions.teams_inline_links.push((area, message, index))
        }
        MouseTarget::Overlay
        | MouseTarget::PresenceOption(_)
        | MouseTarget::NtfyOption(_)
        | MouseTarget::AttachmentOption(_)
        | MouseTarget::OutlookCategoryOption(_)
        | MouseTarget::OutlookColorOption(_)
        | MouseTarget::OutlookFolderRow(_)
        | MouseTarget::OutlookMessageRow(_)
        | MouseTarget::TeamsChatRow(_)
        | MouseTarget::TeamsBrowseRow(_) => {}
    });
}

pub(crate) fn mouse_target_at(column: u16, row: u16) -> Option<MouseTarget> {
    with_mouse_regions(|regions| {
        // Overlay-specific rows take precedence over the background panes they
        // visually cover. Otherwise a link popup could accidentally resolve to
        // an Outlook/Teams row underneath it.
        if let Some((_, index)) = regions
            .link_options
            .iter()
            .rev()
            .find(|(area, _)| rect_contains(*area, column, row))
        {
            return Some(MouseTarget::LinkOption(*index));
        }
        if let Some(index) = regions
            .attachment_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::AttachmentOption(index));
        }
        if let Some(index) = regions
            .outlook_category_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::OutlookCategoryOption(index));
        }
        if let Some(index) = regions
            .outlook_color_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::OutlookColorOption(index));
        }
        if let Some((_, index)) = regions
            .outlook_inline_links
            .iter()
            .rev()
            .find(|(area, _)| rect_contains(*area, column, row))
        {
            return Some(MouseTarget::OutlookInlineLink(*index));
        }
        if let Some((_, message, index)) = regions
            .teams_inline_links
            .iter()
            .rev()
            .find(|(area, _, _)| rect_contains(*area, column, row))
        {
            return Some(MouseTarget::TeamsInlineLink(*message, *index));
        }

        if let Some(index) = regions
            .outlook_folder_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::OutlookFolderRow(index));
        }
        if let Some(index) = regions
            .outlook_message_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::OutlookMessageRow(index));
        }
        if let Some(index) = regions
            .calendar_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::CalendarEvent(index));
        }
        if let Some((_, index)) = regions
            .calendar_events
            .iter()
            .rev()
            .find(|(area, _)| rect_contains(*area, column, row))
        {
            return Some(MouseTarget::CalendarEvent(*index));
        }
        if let Some(index) = regions
            .teams_chat_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::TeamsChatRow(index));
        }
        if let Some(index) = regions
            .teams_browse_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::TeamsBrowseRow(index));
        }

        if let Some(index) = regions
            .presence_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::PresenceOption(index));
        }
        if let Some(index) = regions
            .ntfy_rows
            .and_then(|rows| rows.index_at(column, row))
        {
            return Some(MouseTarget::NtfyOption(index));
        }

        [
            (regions.outlook_tab, MouseTarget::Screen(Screen::Outlook)),
            (regions.teams_tab, MouseTarget::Screen(Screen::Teams)),
            (regions.calendar_tab, MouseTarget::Screen(Screen::Calendar)),
            (regions.outlook_folders, MouseTarget::OutlookFolders),
            (regions.outlook_messages, MouseTarget::OutlookMessages),
            (
                regions.outlook_attachments_summary,
                MouseTarget::OutlookAttachmentsSummary,
            ),
            (regions.outlook_reading, MouseTarget::OutlookReading),
            (regions.calendar, MouseTarget::Calendar),
            (regions.teams_list, MouseTarget::TeamsList),
            (regions.teams_messages, MouseTarget::TeamsMessages),
            (regions.teams_composer, MouseTarget::TeamsComposer),
            (regions.presence_indicator, MouseTarget::PresenceIndicator),
            (regions.poll_indicator, MouseTarget::PollIndicator),
            (regions.ntfy_indicator, MouseTarget::NtfyIndicator),
        ]
        .into_iter()
        .find_map(|(area, target)| {
            area.filter(|area| rect_contains(*area, column, row))
                .map(|_| target)
        })
    })
}

fn rendered_tab_width(label: &str) -> u16 {
    label.chars().count() as u16 + 2
}

fn clipped_tab_rect(area: Rect, offset: u16, requested_width: u16) -> Rect {
    if offset >= area.width || area.height == 0 {
        return Rect::new(area.x.saturating_add(area.width), area.y, 0, 0);
    }

    Rect::new(
        area.x.saturating_add(offset),
        area.y,
        requested_width.min(area.width - offset),
        1,
    )
}

fn register_tab_regions(area: Rect) {
    let outlook_w = rendered_tab_width(OUTLOOK_TAB_IDLE);
    let teams_w = rendered_tab_width(TEAMS_TAB_IDLE);
    let calendar_w = rendered_tab_width(CALENDAR_TAB_IDLE);

    let outlook_offset = 0;
    let teams_offset = outlook_w.saturating_add(TAB_GAP_WIDTH);
    let calendar_offset = teams_offset
        .saturating_add(teams_w)
        .saturating_add(TAB_GAP_WIDTH);

    register_mouse_region(
        MouseTarget::Screen(Screen::Outlook),
        clipped_tab_rect(area, outlook_offset, outlook_w),
    );
    register_mouse_region(
        MouseTarget::Screen(Screen::Teams),
        clipped_tab_rect(area, teams_offset, teams_w),
    );
    register_mouse_region(
        MouseTarget::Screen(Screen::Calendar),
        clipped_tab_rect(area, calendar_offset, calendar_w),
    );
}

/// Top row: which app is active on the left, live state on the right.
/// No key hints live here; those belong in the bottom bar.
fn render_tabs(f: &mut Frame, area: Rect, app: &App) {
    register_tab_regions(area);
    let tab = |name: &str, active: bool, unread: bool| {
        let style = if active {
            Style::default()
                .fg(Color::Black)
                .bg(ACCENT)
                .add_modifier(Modifier::BOLD)
        } else if unread {
            Style::default()
                .fg(Color::Yellow)
                .add_modifier(Modifier::BOLD)
        } else {
            Style::default()
                .fg(Color::Gray)
                .add_modifier(Modifier::BOLD)
        };
        Span::styled(format!(" {name} "), style)
    };
    let outlook_unread = app
        .outlook
        .folders
        .iter()
        .any(|folder| folder.unread_item_count.unwrap_or(0) > 0);
    let outlook_tab = if outlook_unread {
        "Outlook (F1) *"
    } else {
        OUTLOOK_TAB_IDLE
    };
    let teams_has_unread = app
        .teams
        .chat_unread_counts
        .values()
        .any(|count| *count > 0);
    let teams_tab = if app.teams_unread {
        "Teams (F2) *"
    } else if teams_has_unread {
        "Teams (F2) •"
    } else {
        TEAMS_TAB_IDLE
    };
    let tabs = Line::from(vec![
        tab(outlook_tab, app.screen == Screen::Outlook, outlook_unread),
        Span::raw("  "),
        tab(
            teams_tab,
            app.screen == Screen::Teams,
            app.teams_unread || teams_has_unread,
        ),
        Span::raw("  "),
        tab(CALENDAR_TAB_IDLE, app.screen == Screen::Calendar, false),
    ]);

    // Right-hand state: presence · poll health · ntfy · memory · local clock.
    let (dot, avail) = presence_indicator(app);
    let presence_label = format!("{dot} {avail}");
    let (poll_label, poll_colour) = poll_indicator(app.poll_elapsed());
    let (ntfy_label, ntfy_colour) = ntfy_indicator(app);
    let ram = match app.rss_kb {
        Some(kb) if kb >= 1024 => format!("{:.0} MB", kb as f64 / 1024.0),
        Some(kb) => format!("{kb} KB"),
        None => "—".to_string(),
    };
    let clock = chrono::Local::now().format("%H:%M").to_string();
    let sep = || Span::styled(" · ", Style::default().fg(DIM));
    let state = Line::from(vec![
        Span::styled(presence_label.clone(), presence_style(app)),
        sep(),
        Span::styled(poll_label.as_str(), Style::default().fg(poll_colour)),
        sep(),
        Span::styled(ntfy_label.as_str(), Style::default().fg(ntfy_colour)),
        sep(),
        Span::styled(format!("rss {ram}"), Style::default().fg(Color::Gray)),
        sep(),
        Span::styled(clock, Style::default().fg(Color::Green)),
        Span::raw(" "),
    ]);

    let state_w = line_width(&state).min(area.width);
    let cols = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([Constraint::Min(0), Constraint::Length(state_w)])
        .split(area);

    // Register only the visible spans, not the separators between them.
    let presence_w = presence_label.chars().count() as u16;
    let poll_w = poll_label.chars().count() as u16;
    let ntfy_w = ntfy_label.chars().count() as u16;
    let poll_offset = presence_w.saturating_add(3);
    let ntfy_offset = poll_offset.saturating_add(poll_w).saturating_add(3);
    register_mouse_region(
        MouseTarget::PresenceIndicator,
        clipped_tab_rect(cols[1], 0, presence_w),
    );
    register_mouse_region(
        MouseTarget::PollIndicator,
        clipped_tab_rect(cols[1], poll_offset, poll_w),
    );
    register_mouse_region(
        MouseTarget::NtfyIndicator,
        clipped_tab_rect(cols[1], ntfy_offset, ntfy_w),
    );

    f.render_widget(Paragraph::new(tabs), cols[0]);
    f.render_widget(Paragraph::new(state), cols[1]);
}

/// Bottom row: the latest transient message on the left, the keys available
/// right now on the right.
fn render_status(f: &mut Frame, area: Rect, app: &App) {
    let bg = Color::Rgb(30, 30, 40);
    let hints = format!(" {} · ? help ", context_hints(app));
    let requested_hints_w = (hints.chars().count() as u16).min(area.width);
    let status_w = app.status.chars().count() as u16 + 2;
    let hints_w =
        if app.status.is_empty() || status_w.saturating_add(requested_hints_w) <= area.width {
            requested_hints_w
        } else {
            0
        };

    let cols = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([Constraint::Min(0), Constraint::Length(hints_w)])
        .split(area);

    let status_style = if app.status.is_empty() {
        Style::default().fg(Color::White).bg(bg)
    } else {
        Style::default()
            .fg(Color::Black)
            .bg(ACCENT)
            .add_modifier(Modifier::BOLD)
    };
    let status_bg = if app.status.is_empty() { bg } else { ACCENT };

    f.render_widget(
        Paragraph::new(Line::from(Span::styled(
            format!(" {}", app.status),
            status_style,
        )))
        .style(Style::default().bg(status_bg)),
        cols[0],
    );

    if hints_w > 0 {
        f.render_widget(
            Paragraph::new(Line::from(Span::styled(
                hints,
                Style::default().fg(DIM).bg(bg),
            ))),
            cols[1],
        );
    }
}

fn line_width(line: &Line) -> u16 {
    line.spans
        .iter()
        .map(|s| s.content.chars().count())
        .sum::<usize>() as u16
}

fn bar_with_label(label: &str) -> String {
    const INNER: usize = 10;
    let label_len = label.chars().count().min(INNER);
    let remaining = INNER.saturating_sub(label_len);
    let left = remaining / 2;
    let right = remaining - left;
    format!("[{}{}{}]", "█".repeat(left), label, "█".repeat(right))
}

fn poll_indicator(elapsed: std::time::Duration) -> (String, Color) {
    let seconds = elapsed.as_secs();

    if seconds >= POLL_STALE_SECONDS {
        return (bar_with_label("STALE"), Color::Red);
    }

    if seconds > POLL_SECONDS {
        let late = seconds - POLL_SECONDS;
        let label = if late < 60 {
            format!("+{late}s")
        } else {
            format!("+{}m", late / 60)
        };
        return (bar_with_label(&label), Color::Yellow);
    }

    let filled = ((seconds.saturating_mul(10) / POLL_SECONDS) as usize).min(10);
    (
        format!("[{}{}]", "█".repeat(filled), "░".repeat(10 - filled)),
        DIM,
    )
}

fn format_snooze_remaining(remaining: std::time::Duration) -> String {
    let minutes = remaining.as_secs().saturating_add(59) / 60;
    if minutes >= 60 {
        format!("N:{}h{:02}", minutes / 60, minutes % 60)
    } else {
        format!("N:{}m", minutes.max(1))
    }
}

fn ntfy_indicator(app: &App) -> (String, Color) {
    let (label, colour) = if !app.session.config.ntfy.enabled() {
        (String::new(), DIM)
    } else if let Some(remaining) = app.ntfy_snooze_remaining() {
        (format_snooze_remaining(remaining), Color::Red)
    } else {
        ("NTFY ON".to_string(), Color::White)
    };

    // Fixed 7-column slot: "NTFY ON" and the longest snooze form "N:24h00"
    // both fit exactly, so neighbouring status fields never jump.
    (format!("{label:<7}"), colour)
}

/// Key hints for whatever currently has focus.
fn context_hints(app: &App) -> &'static str {
    if let Some(overlay) = &app.overlay {
        return match overlay {
            Overlay::Notice(_) => "any key dismisses · auto-closes in 3s",
            Overlay::Compose(_) => "Ctrl+S send · Esc cancel",
            Overlay::Links => "double-click open · 1-9 open · y copy · Esc close",
            Overlay::Attachments => "double-click save · 1-9 save · Esc close",
            Overlay::OutlookCategories { .. } => "wheel/j/k choose · Enter/Space toggle · e color · r refresh · Esc close",
            Overlay::OutlookCategoryColor { .. } => "wheel/j/k choose · 1-9/Enter set · b back · Esc close",
            Overlay::React { .. } => "hjkl/arrows choose · Enter react · Esc close",
            Overlay::PinnedMessages { .. } => "j/k move · Enter jump · u unpin · Esc close",
            Overlay::ConfirmRename { .. } => "y rename · any other key cancel",
            Overlay::ConfirmReplacePin { .. } => "y replace current pin · any other key cancel",
            Overlay::ConfirmDelete { .. } => "y delete · any other key cancel",
            Overlay::ConfirmAutomationPeer { .. } => "y add automation peer · any other key cancel",
            Overlay::Presence => "wheel choose · Enter/double-click apply · 1-6 set · o override · m message · c clear · a auto · Esc close",
            Overlay::PresenceMessage(_) => "Enter set · Esc cancel",
            Overlay::OutOfOffice(_) => "s set/edit · c clear · w web · Esc close",
            Overlay::OutOfOfficeEdit(_) => "Tab next · ←/→ audience · PgUp/PgDn scroll · Enter save · Space types normally",
            Overlay::ConfirmOutOfOfficeClear => "y clear · any other key cancel",
            Overlay::NtfySnooze { .. } => "wheel/j/k choose · double-click/Enter apply · c/0 resume · Esc close",
            Overlay::Search { .. } => "Enter search · Esc cancel",
            Overlay::Palette { .. } => "↑↓ choose · Enter run · Esc close",
            Overlay::CalendarEvent => "o open meeting · Esc close",
            Overlay::ContactProfile => "j/k scroll · Esc close",
            Overlay::Diagnostics => "c copy · l log · r refresh · wheel/j/k scroll · Esc close",
            Overlay::ContactDiagnostics => "i peer ID · a autom. · c copy · l log · r refresh · wheel/j/k scroll · Esc close",
            Overlay::Calendar => "Esc close",
            Overlay::TeamsCommands => "wheel/j/k scroll · PgUp/PgDn · Home/End · Esc close",
            Overlay::Help => "wheel/j/k scroll · PgUp/PgDn · Esc close",
        };
    }
    match app.screen {
        Screen::Outlook => match app.outlook_focus {
            OutlookFocus::Folders => "j/k move · l open folder",
            OutlookFocus::Messages => {
                "j/k move · l read · C categories · Ctrl+1-9 filter · Ctrl+0 all · u read/unread · h back"
            }
            OutlookFocus::Reading => {
                "wheel/j/k scroll · C categories · Ctrl+1-9 filter · Ctrl+0 all · u read/unread · h back"
            }
        },
        Screen::Teams => match app.teams.focus {
            TeamsFocus::List => "j/k move · Enter open/drawer · x archive/restore · X stay · g profile · c chats/channels",
            TeamsFocus::Messages => "wheel/j/k select · h back · r reply · t react · e edit · i write",
            TeamsFocus::Composer => "Enter send/run/save · ▶ selected target · Shift+Enter newline · Esc leave",
        },
        Screen::Calendar => match app.calendar.view {
            CalendarView::Agenda => "j/k move · Enter/g detail · o join · n today · a/d/t RSVP · r refresh · w range · v month",
            CalendarView::Month => "j/k event · Enter/g detail · o join · n today · ←/→ month · a/d/t RSVP · v agenda",
        },
    }
}

// ---------------------------------------------------------------------------
// Outlook
// ---------------------------------------------------------------------------

fn outlook_slot_color(slot: usize) -> Color {
    match slot {
        0 => Color::Red,
        1 => Color::Rgb(255, 140, 0),
        2 => Color::Yellow,
        3 => Color::Green,
        4 => Color::Blue,
        5 => Color::Magenta,
        6 => Color::Gray,
        7 => Color::Rgb(128, 0, 0),
        8 => Color::Rgb(0, 0, 128),
        _ => DIM,
    }
}

/// Split the tree decoration encoded by the folder loader from the actual
/// Outlook folder name. Tree glyphs are rendered separately so they can use
/// the same unobtrusive DIM colour as the polling progress indicator.
fn split_folder_tree_label(label: &str) -> (&str, &str) {
    let split = label
        .char_indices()
        .find(|(_, ch)| !matches!(ch, '│' | '├' | '└' | ' '))
        .map(|(index, _)| index)
        .unwrap_or(label.len());
    label.split_at(split)
}

fn render_outlook(f: &mut Frame, area: Rect, app: &App) {
    let cols = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([
            Constraint::Length(26),
            Constraint::Percentage(40),
            Constraint::Min(20),
        ])
        .split(area);

    register_mouse_region(MouseTarget::OutlookFolders, cols[0]);
    register_mouse_region(MouseTarget::OutlookMessages, cols[1]);
    register_mouse_region(MouseTarget::OutlookReading, cols[2]);

    // Folders
    let folder_inner_width = cols[0].width.saturating_sub(3) as usize;
    let items: Vec<ListItem> = app
        .outlook
        .folders
        .iter()
        .map(|folder| {
            let unread = folder.unread_item_count.unwrap_or(0);
            let full_name = folder.display_name.as_deref().unwrap_or("");
            let (tree, name) = split_folder_tree_label(full_name);
            let suffix = match unread {
                0 => String::new(),
                1..=99 => format!("[{unread}]"),
                _ => "[+]".to_string(),
            };
            let tree_width = tree.chars().count();
            let suffix_width = suffix.chars().count();
            let name_width = folder_inner_width.saturating_sub(tree_width + suffix_width);
            let name = truncate(name, name_width);
            let padding =
                folder_inner_width.saturating_sub(tree_width + name.chars().count() + suffix_width);

            ListItem::new(Line::from(vec![
                Span::styled(tree.to_string(), Style::default().fg(DIM)),
                Span::raw(name),
                Span::raw(" ".repeat(padding)),
                Span::raw(suffix),
            ]))
        })
        .collect();
    let mut fstate = ListState::default();
    fstate.select(Some(app.outlook.folder_sel));
    f.render_stateful_widget(
        selectable_list(items, "Folders", app.outlook_focus == OutlookFocus::Folders),
        cols[0],
        &mut fstate,
    );
    let folder_inner =
        panel_block("Folders", app.outlook_focus == OutlookFocus::Folders).inner(cols[0]);
    register_list_rows(
        MouseList::OutlookFolders,
        folder_inner,
        fstate.offset(),
        app.outlook.folders.len(),
    );

    // Messages. Filtering changes only the displayed row mapping; msg_sel
    // remains a raw index into outlook.messages so every existing mail action keeps
    // addressing the real Graph message.
    let visible_indices = app.outlook_visible_message_indices();
    let msgs: Vec<ListItem> = visible_indices
        .iter()
        .filter_map(|raw_index| app.outlook.messages.get(*raw_index))
        .map(|m| {
            let unread = !m.is_read.unwrap_or(true);
            let marker = if unread { "●" } else { " " };
            let clip = if m.has_attachments.unwrap_or(false) {
                "📎"
            } else {
                ""
            };
            let subject = m.subject.clone().unwrap_or_else(|| "(no subject)".into());
            let slots = app.outlook_message_color_slots(m);
            let mut spans = Vec::new();
            for display_slot in 0..3 {
                match slots.get(display_slot).copied() {
                    Some(slot) => spans.push(Span::styled(
                        " ",
                        Style::default().bg(outlook_slot_color(slot)),
                    )),
                    None => spans.push(Span::raw(" ")),
                }
            }
            spans.extend([
                Span::styled(format!("{marker} "), Style::default().fg(ACCENT)),
                Span::styled(
                    truncate(&m.sender_name(), 18),
                    Style::default().fg(Color::LightGreen),
                ),
                Span::raw("  "),
                Span::styled(clip.to_string(), Style::default().fg(DIM)),
                Span::styled(
                    subject,
                    if unread {
                        Style::default().add_modifier(Modifier::BOLD)
                    } else {
                        Style::default()
                    },
                ),
            ]);
            ListItem::new(Line::from(spans))
        })
        .collect();
    let selected_visible = visible_indices
        .iter()
        .position(|raw_index| *raw_index == app.outlook.msg_sel);
    let mut mstate = ListState::default()
        .with_offset(app.outlook_message_list_offset.get())
        .with_selected(selected_visible);
    let count = if let Some(filter) = app.outlook.color_filter {
        let label = app.outlook_color_filter_label(filter);
        format!(
            "{}/{} · ^{} {}",
            visible_indices.len(),
            app.outlook.messages.len(),
            filter + 1,
            label
        )
    } else {
        app.outlook.messages.len().to_string()
    };
    let msg_title = if app.outlook.messages_next.is_some() {
        format!("Messages ({count} · ↓ for more)")
    } else {
        format!("Messages ({count})")
    };
    f.render_stateful_widget(
        selectable_list(
            msgs,
            &msg_title,
            app.outlook_focus == OutlookFocus::Messages,
        ),
        cols[1],
        &mut mstate,
    );
    app.outlook_message_list_offset.set(mstate.offset());
    let message_inner =
        panel_block(&msg_title, app.outlook_focus == OutlookFocus::Messages).inner(cols[1]);
    register_list_rows(
        MouseList::OutlookMessages,
        message_inner,
        mstate.offset(),
        visible_indices.len(),
    );

    // Reading pane — scrollable when focused, like the Teams conversation.
    let focused = app.outlook_focus == OutlookFocus::Reading;
    let title = if focused {
        "Reading (j/k scroll · Esc back)"
    } else {
        "Reading"
    };
    let block = panel_block(title, focused);
    let inner = block.inner(cols[2]);
    f.render_widget(block, cols[2]);

    // Kitty preview is additive: without decoded images, text uses the exact
    // same reading area as before.
    let image_height = if app.outlook.reading_images.is_empty() || inner.height < 8 {
        0
    } else {
        (inner.height / 3).clamp(4, 12)
    };

    let (image_area, text_area) = if image_height > 0 {
        let rows = Layout::default()
            .direction(Direction::Vertical)
            .constraints([Constraint::Length(image_height), Constraint::Min(1)])
            .split(inner);
        (Some(rows[0]), rows[1])
    } else {
        (None, inner)
    };

    if let Some(image_area) = image_area {
        let count = app.outlook.reading_images.len().min(4);
        if count > 0 {
            let constraints = vec![Constraint::Ratio(1, count as u32); count];
            let image_cols = Layout::default()
                .direction(Direction::Horizontal)
                .constraints(constraints)
                .split(image_area);

            for (mail_image, area) in app
                .outlook
                .reading_images
                .iter()
                .take(count)
                .zip(image_cols.iter().copied())
            {
                if let Ok(mut state) = mail_image.state.try_borrow_mut() {
                    f.render_stateful_widget(
                        StatefulImage::new().resize(Resize::Fit(None)),
                        area,
                        &mut *state,
                    );
                }
            }
        }
    }

    match email_lines(app) {
        Some(lines) => {
            let (rows, row_of_line) = crate::wrap::wrap_all(&lines, text_area.width as usize);
            // Tell the key handler how far it can usefully scroll.
            app.reading_max_scroll
                .set((rows.len() as u16).saturating_sub(text_area.height));
            let scroll = app.outlook.reading_scroll.min(app.reading_max_scroll.get());

            if !app.outlook.reading_attachments.is_empty() {
                let attachment_start = row_of_line.get(3).copied().unwrap_or(0);
                let attachment_end = row_of_line.get(4).copied().unwrap_or(rows.len());
                let viewport_start = usize::from(scroll);
                let viewport_end = viewport_start.saturating_add(usize::from(text_area.height));
                let visible_start = attachment_start.max(viewport_start);
                let visible_end = attachment_end.min(viewport_end);

                if visible_start < visible_end {
                    register_mouse_region(
                        MouseTarget::OutlookAttachmentsSummary,
                        Rect::new(
                            text_area.x,
                            text_area.y + (visible_start - viewport_start) as u16,
                            text_area.width,
                            (visible_end - visible_start) as u16,
                        ),
                    );
                }
            }

            register_inline_link_regions(&rows, text_area, scroll, |_, link_index| {
                (link_index < app.outlook.reading_links.len())
                    .then_some(MouseTarget::OutlookInlineLink(link_index))
            });

            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), text_area);
        }
        None => {
            app.reading_max_scroll.set(0);
            f.render_widget(
                // Keys live in the bottom bar; keep the pane itself uncluttered.
                Paragraph::new("Select a message and press Enter to read.")
                    .wrap(Wrap { trim: false })
                    .style(Style::default().fg(DIM)),
                inner,
            );
        }
    }
}

/// Headers + rendered body of the open email, or `None` if nothing is open.
/// Shared by the reading pane and copy mode.
pub fn email_lines(app: &App) -> Option<Vec<Line<'static>>> {
    let m = app.outlook.reading.as_ref()?;
    let mut lines = vec![
        kv("Subject", &m.subject.clone().unwrap_or_default()),
        kv("From", &m.sender_name()),
        kv("Date", &m.received_date_time.clone().unwrap_or_default()),
        Line::raw(""),
    ];
    if !app.outlook.reading_attachments.is_empty() {
        let names: Vec<String> = app
            .outlook
            .reading_attachments
            .iter()
            .map(|a| format!("{} ({})", a.display_name(), a.human_size()))
            .collect();
        let action = if names.len() == 1 {
            "double-click to download · A list"
        } else {
            "double-click to choose · A list"
        };
        lines.insert(
            3,
            kv(
                "Attachments",
                &format!("📎 {}  — {action}", names.join(", ")),
            ),
        );
    }
    if let Some(body) = &app.outlook.reading_body {
        lines.extend(body.lines.iter().cloned());
    }
    Some(lines)
}

fn is_teams_inline_image_attachment_name(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.ends_with(".png")
        || lower.ends_with(".jpg")
        || lower.ends_with(".jpeg")
        || lower.ends_with(".gif")
}

/// Lines of the open Teams conversation, plus the starting line index of each
/// message. `selectable` adds the `▶` cursor and selection highlight (off in
/// copy mode so the text copies cleanly).
pub fn conversation_lines(
    app: &App,
    selectable: bool,
    show_first_day_separator: bool,
) -> (Vec<Line<'static>>, Vec<usize>) {
    let mut lines: Vec<Line<'static>> = Vec::new();
    let mut starts: Vec<usize> = Vec::with_capacity(app.teams.messages.len());
    // Emit a "Today"/"Yesterday"/date separator whenever the day changes.
    let mut last_day: Option<chrono::NaiveDate> = None;
    // Track the previous message so consecutive ones from the same person can
    // share a single author header.
    let mut prev: Option<(String, Option<chrono::DateTime<chrono::Local>>)> = None;

    for (i, m) in app.teams.messages.iter().enumerate() {
        if !app.teams_message_visible(m) {
            starts.push(lines.len());
            continue;
        }

        let when = local_time(m.created_date_time.as_deref());
        let mut day_changed = false;
        // A deleted message may still be kept in the Graph page/cache so the UI
        // can show "(message deleted)", but it must not create or keep a day
        // separator by itself.
        if message_has_day_context(m) {
            if let Some(when) = when {
                let day = when.date_naive();
                if last_day != Some(day) {
                    let first_day = last_day.is_none();
                    if !first_day {
                        lines.push(Line::from(""));
                    }
                    // The normal Teams pane already has a pinned/sticky date row.
                    // Suppress only the first inline separator there so a freshly
                    // opened conversation does not show the same date twice.
                    // Copy mode has no sticky row and asks to keep it.
                    if show_first_day_separator || !first_day {
                        lines.push(day_separator(&day_label(day)));
                    }
                    last_day = Some(day);
                    day_changed = true;
                }
            }
        }
        // Record the start *after* any separator, so scrolling to a message
        // puts the message itself at the top — the pinned header carries the
        // date, and we avoid showing the same date twice.
        starts.push(lines.len());
        let selected = selectable && i == app.teams.msg_sel;
        let marker = if !selectable {
            ""
        } else if selected {
            "▶ "
        } else {
            "  "
        };

        // Every message opens with its own local time, so a run sharing one
        // author header still shows when each line was sent. Wrapped body lines
        // line up past that gutter.
        let ts = when
            .map(|w| w.format("%H:%M").to_string())
            .unwrap_or_else(|| " ".repeat(TIME_WIDTH));
        let gutter = " ".repeat(marker.chars().count() + TIME_WIDTH + 1);
        let lead = |time_style: Style, extra: Vec<Span<'static>>| {
            let mut spans = vec![
                Span::styled(marker.to_string(), Style::default().fg(ACCENT)),
                Span::styled(format!("{ts} "), time_style),
            ];
            spans.extend(extra);
            Line::from(spans)
        };
        let normal_time_style = Style::default().fg(Color::Gray);

        if m.deleted_date_time.is_some() {
            let deleted_style = Style::default()
                .fg(Color::LightRed)
                .add_modifier(Modifier::BOLD);
            lines.push(lead(
                deleted_style,
                vec![Span::styled(
                    "── Message deleted ────────────",
                    deleted_style,
                )],
            ));
            prev = None; // a deletion breaks the run
            continue;
        }

        if let Some(event) = m.system_event_display() {
            let style = match event.class {
                SystemEventClass::Useful => Style::default().fg(Color::LightRed),
                SystemEventClass::Noise | SystemEventClass::Unknown => Style::default()
                    .fg(Color::DarkGray)
                    .add_modifier(Modifier::DIM),
            };
            lines.push(lead(
                style,
                vec![Span::styled(format!("── {}", event.text), style)],
            ));
            prev = None; // system events deliberately break an author run
            continue;
        }

        let author = m.author();
        let grouped = !day_changed
            && prev
                .as_ref()
                .is_some_and(|(a, t)| continues_run(a, *t, &author, when));

        let mut body: Vec<Line<'static>> = app
            .teams
            .messages_rendered
            .get(i)
            .map(|b| b.lines.clone())
            .unwrap_or_default();

        // A reply carries the message it answers as a `messageReference`
        // attachment, not as HTML, so it has to be drawn explicitly — and it
        // has to come *before* the reply text to read correctly.
        let quote = m.quoted().map(|q| {
            vec![
                Span::styled("┃ ", Style::default().fg(ACCENT)),
                Span::styled(
                    format!("{}: ", q.author),
                    Style::default().fg(Color::LightGreen),
                ),
                Span::styled(truncate(&q.preview, 70), Style::default().fg(Color::White)),
            ]
        });

        match (grouped, quote) {
            // Grouped reply: the quote takes the lead line, the text follows.
            (true, Some(quote)) => lines.push(lead(normal_time_style, quote)),
            // Grouped message: the text starts right after the time.
            (true, None) => {
                let first = if body.is_empty() {
                    Vec::new()
                } else {
                    body.remove(0).spans
                };
                lines.push(lead(normal_time_style, first));
            }
            // New author: name on the lead line, then the quote if there is one.
            (false, quote) => {
                lines.push(lead(
                    normal_time_style,
                    vec![Span::styled(
                        author.clone(),
                        Style::default()
                            .fg(if selected {
                                Color::Cyan
                            } else {
                                Color::LightGreen
                            })
                            .add_modifier(Modifier::BOLD),
                    )],
                ));
                if let Some(quote) = quote {
                    let mut spans = vec![Span::raw(gutter.clone())];
                    spans.extend(quote);
                    lines.push(Line::from(spans));
                }
            }
        }

        for line in body {
            let mut spans = vec![Span::raw(gutter.clone())];
            spans.extend(line.spans);
            lines.push(Line::from(spans));
        }
        for att in &m.attachments {
            if let Some(name) = &att.name {
                // Attachment rows are added here, after the rendered HTML body.
                // Hide an image attachment only after the selected message has
                // at least one successfully decoded Kitty image; until then the
                // normal attachment row remains the fallback.
                let replaced_by_inline_image = i == app.teams.msg_sel
                    && !app.teams.selected_images.is_empty()
                    && is_teams_inline_image_attachment_name(name);
                if replaced_by_inline_image {
                    continue;
                }

                lines.push(Line::from(vec![
                    Span::raw(gutter.clone()),
                    Span::styled(format!("📎 {name}"), Style::default().fg(Color::LightBlue)),
                ]));
            }
        }
        if let Some(reactions) = m.reactions_summary() {
            lines.push(Line::from(vec![
                Span::raw(gutter.clone()),
                Span::styled(reactions, Style::default().fg(DIM)),
            ]));
        }
        prev = Some((author, when));
    }
    (lines, starts)
}

/// Width of the `HH:MM` timestamp column.
const TIME_WIDTH: usize = 5;

/// Whether a message continues the previous one's run: same author, and close
/// enough in time that repeating the name would just be noise.
fn continues_run(
    prev_author: &str,
    prev_at: Option<chrono::DateTime<chrono::Local>>,
    author: &str,
    at: Option<chrono::DateTime<chrono::Local>>,
) -> bool {
    if prev_author != author {
        return false;
    }
    match (prev_at, at) {
        // Messages are newest-first, so the gap can run either way.
        (Some(a), Some(b)) => (a - b).num_minutes().abs() <= RUN_GAP_MINUTES,
        _ => true,
    }
}

/// A pause this long starts a fresh header even for the same person.
const RUN_GAP_MINUTES: i64 = 15;

// ---------------------------------------------------------------------------
// Calendar
// ---------------------------------------------------------------------------

fn calendar_local_datetime(
    value: &m365_core::models::DateTimeTimeZone,
) -> Option<chrono::DateTime<chrono::Local>> {
    if let Ok(parsed) = chrono::DateTime::parse_from_rfc3339(&value.date_time) {
        return Some(parsed.with_timezone(&chrono::Local));
    }

    let naive = chrono::NaiveDateTime::parse_from_str(&value.date_time, "%Y-%m-%dT%H:%M:%S%.f")
        .or_else(|_| chrono::NaiveDateTime::parse_from_str(&value.date_time, "%Y-%m-%dT%H:%M:%S"))
        .ok()?;

    Some(
        chrono::DateTime::<chrono::Utc>::from_naive_utc_and_offset(naive, chrono::Utc)
            .with_timezone(&chrono::Local),
    )
}

fn calendar_response_marker(event: &m365_core::models::Event) -> (&'static str, Color) {
    if event.is_cancelled.unwrap_or(false) {
        return ("!", Color::Red);
    }
    if event.is_organizer.unwrap_or(false) {
        return ("O", ACCENT);
    }

    let response = event
        .response_status
        .as_ref()
        .and_then(|status| status.response.as_deref())
        .unwrap_or("")
        .to_ascii_lowercase();

    match response.as_str() {
        "accepted" => ("A", Color::Green),
        "tentativelyaccepted" => ("T", Color::Yellow),
        "declined" => ("D", Color::Red),
        "notresponded" | "none" => ("?", Color::Yellow),
        "organizer" => ("O", ACCENT),
        _ => (" ", DIM),
    }
}

fn calendar_response_label(event: &m365_core::models::Event) -> &'static str {
    if event.is_cancelled.unwrap_or(false) {
        return "cancelled";
    }
    if event.is_organizer.unwrap_or(false) {
        return "organizer";
    }

    let response = event
        .response_status
        .as_ref()
        .and_then(|status| status.response.as_deref())
        .unwrap_or("");

    if response.eq_ignore_ascii_case("accepted") {
        "accepted"
    } else if response.eq_ignore_ascii_case("tentativelyAccepted") {
        "tentative"
    } else if response.eq_ignore_ascii_case("declined") {
        "declined"
    } else if response.eq_ignore_ascii_case("notResponded") || response.eq_ignore_ascii_case("none")
    {
        "waiting"
    } else if response.eq_ignore_ascii_case("organizer") {
        "organizer"
    } else {
        "unknown"
    }
}

// Join availability is independent of RSVP and the isOnlineMeeting flag.
fn calendar_has_join_url(event: &m365_core::models::Event) -> bool {
    event
        .online_meeting
        .as_ref()
        .and_then(|meeting| meeting.join_url.as_deref())
        .is_some_and(|url| !url.trim().is_empty())
}

fn calendar_needs_response(event: &m365_core::models::Event) -> bool {
    !event.is_cancelled.unwrap_or(false)
        && !event.is_organizer.unwrap_or(false)
        && event
            .response_status
            .as_ref()
            .and_then(|status| status.response.as_deref())
            .is_some_and(|response| {
                response.eq_ignore_ascii_case("notResponded")
                    || response.eq_ignore_ascii_case("none")
            })
}

fn calendar_time_label(event: &m365_core::models::Event) -> String {
    if event.is_all_day.unwrap_or(false) {
        return "all day    ".to_string();
    }

    let start = event
        .start
        .as_ref()
        .and_then(calendar_local_datetime)
        .map(|value| value.format("%H:%M").to_string())
        .unwrap_or_else(|| "--:--".into());
    let end = event
        .end
        .as_ref()
        .and_then(calendar_local_datetime)
        .map(|value| value.format("%H:%M").to_string())
        .unwrap_or_else(|| "--:--".into());
    format!("{start}-{end}")
}

fn calendar_day_label(event: &m365_core::models::Event) -> String {
    event
        .start
        .as_ref()
        .and_then(calendar_local_datetime)
        .map(|value| value.format("%d.%m.").to_string())
        .unwrap_or_else(|| "--.--.".into())
}

fn calendar_plain_line(event: &m365_core::models::Event, show_day: bool) -> String {
    let day = if show_day {
        calendar_day_label(event)
    } else {
        "      ".into()
    };
    let time = calendar_time_label(event);
    let marker = calendar_response_marker(event).0;
    let meeting = if calendar_has_join_url(event) {
        "M"
    } else {
        " "
    };
    let subject = event.subject.as_deref().unwrap_or("(no subject)");
    format!("{day}  {time:<11}  [{marker}] [{meeting}] {subject}")
}

fn calendar_month_first_ui(offset: i32) -> chrono::NaiveDate {
    let today = chrono::Local::now().date_naive();
    let month_index =
        chrono::Datelike::year(&today) * 12 + chrono::Datelike::month0(&today) as i32 + offset;
    let year = month_index.div_euclid(12);
    let month = month_index.rem_euclid(12) as u32 + 1;
    chrono::NaiveDate::from_ymd_opt(year, month, 1).expect("valid calendar month")
}

fn calendar_month_columns(width: u16) -> usize {
    match width {
        272.. => 4,
        204..=271 => 3,
        136..=203 => 2,
        _ => 1,
    }
}

fn calendar_month_day_widths(inner_width: usize) -> [usize; 7] {
    let usable = inner_width.saturating_sub(6);
    let base = usable / 7;
    let remainder = usable % 7;
    let mut widths = [base; 7];
    for width in widths.iter_mut().take(remainder) {
        *width += 1;
    }
    widths
}

fn calendar_event_date_range(
    event: &m365_core::models::Event,
) -> Option<(
    chrono::NaiveDate,
    chrono::NaiveDate,
    chrono::DateTime<chrono::Local>,
)> {
    let start = event.start.as_ref().and_then(calendar_local_datetime)?;
    let end = event.end.as_ref().and_then(calendar_local_datetime)?;
    let start_date = start.date_naive();
    let mut end_date = end.date_naive();

    if end_date > start_date
        && end.time() == chrono::NaiveTime::from_hms_opt(0, 0, 0).expect("valid midnight")
    {
        end_date -= chrono::Duration::days(1);
    }
    if end_date < start_date {
        end_date = start_date;
    }

    Some((start_date, end_date, start))
}

fn calendar_month_event_style(event: &m365_core::models::Event, selected: bool) -> Style {
    let color = if event.is_cancelled.unwrap_or(false) {
        Color::DarkGray
    } else if event.is_organizer.unwrap_or(false) {
        ACCENT
    } else {
        let response = event
            .response_status
            .as_ref()
            .and_then(|status| status.response.as_deref())
            .unwrap_or("");

        if response.eq_ignore_ascii_case("accepted") {
            Color::Green
        } else if response.eq_ignore_ascii_case("tentativelyAccepted") {
            Color::Yellow
        } else if response.eq_ignore_ascii_case("declined") {
            Color::Red
        } else if response.eq_ignore_ascii_case("notResponded")
            || response.eq_ignore_ascii_case("none")
        {
            Color::Yellow
        } else {
            Color::Blue
        }
    };

    let foreground = if matches!(color, Color::Green | Color::Yellow | Color::Cyan) {
        Color::Black
    } else {
        Color::White
    };

    let mut style = Style::default().fg(foreground).bg(color);
    if selected {
        style = style.add_modifier(Modifier::BOLD | Modifier::UNDERLINED | Modifier::REVERSED);
    } else if calendar_needs_response(event) {
        style = style.add_modifier(Modifier::BOLD);
    }
    style
}

fn calendar_month_separator(widths: &[usize; 7]) -> Line<'static> {
    let mut spans = Vec::new();
    for (day, width) in widths.iter().enumerate() {
        if day > 0 {
            spans.push(Span::styled("┼", Style::default().fg(DIM)));
        }
        spans.push(Span::styled("─".repeat(*width), Style::default().fg(DIM)));
    }
    Line::from(spans)
}

fn calendar_month_center(value: &str, width: usize) -> String {
    let value = truncate(value, width);
    let used = value.chars().count();
    let padding = width.saturating_sub(used);
    let left = padding / 2;
    let right = padding - left;
    format!("{}{}{}", " ".repeat(left), value, " ".repeat(right))
}

fn render_calendar_month_panel(
    f: &mut Frame,
    area: Rect,
    app: &App,
    month_offset: i32,
    active: bool,
) {
    let first = calendar_month_first_ui(month_offset);
    let leading = chrono::Datelike::weekday(&first).num_days_from_monday() as i64;
    let grid_start = first - chrono::Duration::days(leading);
    let today = chrono::Local::now().date_naive();

    let inner_width = area.width.saturating_sub(2) as usize;
    let inner_height = area.height.saturating_sub(2) as usize;
    let widths = calendar_month_day_widths(inner_width);

    if widths.iter().any(|width| *width < 5) || inner_height < 19 {
        f.render_widget(
            Paragraph::new("Window too small for month view.").block(
                Block::default()
                    .borders(Borders::ALL)
                    .title(first.format("%B %Y").to_string()),
            ),
            area,
        );
        return;
    }

    let event_rows = ((inner_height.saturating_sub(13)) / 6).clamp(1, 4);
    let weekdays = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
    let mut lines: Vec<Line<'static>> = Vec::new();

    let mut header = Vec::new();
    for (day, width) in widths.iter().enumerate() {
        if day > 0 {
            header.push(Span::styled("│", Style::default().fg(DIM)));
        }
        header.push(Span::styled(
            calendar_month_center(weekdays[day], *width),
            Style::default()
                .fg(Color::Gray)
                .add_modifier(Modifier::BOLD),
        ));
    }
    lines.push(Line::from(header));
    lines.push(calendar_month_separator(&widths));

    for week in 0..6usize {
        let week_start = grid_start + chrono::Duration::days((week * 7) as i64);
        let week_end = week_start + chrono::Duration::days(6);

        let mut candidates: Vec<(usize, chrono::NaiveDate, chrono::NaiveDate)> = app
            .calendar
            .events
            .iter()
            .enumerate()
            .filter_map(|(index, event)| {
                let (start, end, _) = calendar_event_date_range(event)?;
                (start <= week_end && end >= week_start).then_some((index, start, end))
            })
            .collect();
        candidates.sort_by_key(|(_, start, end)| {
            (
                *start,
                std::cmp::Reverse(end.signed_duration_since(*start).num_days()),
            )
        });

        let mut lane_masks = vec![0u8; event_rows];
        let mut segments: Vec<(usize, usize, usize, usize)> = Vec::new();
        let mut overflow = [0usize; 7];

        for (event_index, event_start, event_end) in candidates {
            let visible_start = if event_start > week_start {
                event_start
            } else {
                week_start
            };
            let visible_end = if event_end < week_end {
                event_end
            } else {
                week_end
            };
            let start_day = visible_start.signed_duration_since(week_start).num_days() as usize;
            let end_day = visible_end.signed_duration_since(week_start).num_days() as usize;

            let mut mask = 0u8;
            for day in start_day..=end_day {
                mask |= 1u8 << day;
            }

            if let Some((lane, occupied)) = lane_masks
                .iter_mut()
                .enumerate()
                .find(|(_, occupied)| (**occupied & mask) == 0)
            {
                *occupied |= mask;
                segments.push((event_index, lane, start_day, end_day));
            } else {
                for count in overflow.iter_mut().take(end_day + 1).skip(start_day) {
                    *count += 1;
                }
            }
        }

        let mut dates = Vec::new();
        for (day, width) in widths.iter().enumerate() {
            if day > 0 {
                dates.push(Span::styled("│", Style::default().fg(DIM)));
            }
            let date = week_start + chrono::Duration::days(day as i64);
            let in_month = chrono::Datelike::month(&date) == chrono::Datelike::month(&first);
            let label = if overflow[day] > 0 {
                format!("{} +{}", chrono::Datelike::day(&date), overflow[day])
            } else {
                chrono::Datelike::day(&date).to_string()
            };
            let label = truncate(&label, *width);
            let text = format!("{:<width$}", label, width = *width);

            let style = if date == today {
                Style::default()
                    .fg(Color::Black)
                    .bg(ACCENT)
                    .add_modifier(Modifier::BOLD)
            } else if in_month {
                Style::default()
                    .fg(Color::Gray)
                    .add_modifier(Modifier::BOLD)
            } else {
                Style::default().fg(DIM)
            };
            dates.push(Span::styled(text, style));
        }
        lines.push(Line::from(dates));

        for lane in 0..event_rows {
            let mut row = Vec::new();

            if active {
                let event_y = area
                    .y
                    .saturating_add(4)
                    .saturating_add((week * (event_rows + 2) + lane) as u16);
                for (event_index, segment_lane, start_day, end_day) in &segments {
                    if *segment_lane != lane {
                        continue;
                    }
                    let x_offset = widths.iter().take(*start_day).sum::<usize>() + *start_day;
                    let span_width = widths[*start_day..=*end_day].iter().sum::<usize>()
                        + (*end_day).saturating_sub(*start_day);
                    register_mouse_region(
                        MouseTarget::CalendarEvent(*event_index),
                        Rect {
                            x: area.x.saturating_add(1).saturating_add(x_offset as u16),
                            y: event_y,
                            width: span_width as u16,
                            height: 1,
                        },
                    );
                }
            }

            for (day, width) in widths.iter().enumerate() {
                if day > 0 {
                    let bridge = segments.iter().find(|(_, segment_lane, start, end)| {
                        *segment_lane == lane && day > *start && day <= *end
                    });
                    if let Some((event_index, _, _, _)) = bridge {
                        let event = &app.calendar.events[*event_index];
                        row.push(Span::styled(
                            " ",
                            calendar_month_event_style(
                                event,
                                active && *event_index == app.calendar.selected,
                            ),
                        ));
                    } else {
                        row.push(Span::styled("│", Style::default().fg(DIM)));
                    }
                }

                let segment = segments.iter().find(|(_, segment_lane, start, end)| {
                    *segment_lane == lane && day >= *start && day <= *end
                });

                if let Some((event_index, _, start_day, end_day)) = segment {
                    let event = &app.calendar.events[*event_index];
                    let (event_start, event_end, start_time) =
                        calendar_event_date_range(event).expect("validated event range");
                    let date = week_start + chrono::Duration::days(day as i64);
                    let first_visible_day = day == *start_day;
                    let last_visible_day = day == *end_day;

                    let mut label = if first_visible_day {
                        let mut prefix = String::new();
                        if event_start < week_start {
                            prefix.push_str("◀ ");
                        } else if !event.is_all_day.unwrap_or(false) && event_start == date {
                            prefix.push_str(&start_time.format("%H:%M ").to_string());
                        }
                        if calendar_has_join_url(event) {
                            prefix.push_str("M ");
                        }
                        if active && *event_index == app.calendar.selected {
                            prefix.push_str("▶ ");
                        }
                        prefix + event.subject.as_deref().unwrap_or("(no subject)")
                    } else if active && *event_index == app.calendar.selected {
                        "═".repeat(*width)
                    } else {
                        "━".repeat(*width)
                    };

                    if last_visible_day && event_end > week_end && *width >= 2 {
                        label.push_str(" ▶");
                    }

                    let label = truncate(&label, *width);
                    row.push(Span::styled(
                        format!("{:<width$}", label, width = *width),
                        calendar_month_event_style(
                            event,
                            active && *event_index == app.calendar.selected,
                        ),
                    ));
                } else {
                    row.push(Span::raw(" ".repeat(*width)));
                }
            }

            lines.push(Line::from(row));
        }

        if week < 5 {
            lines.push(calendar_month_separator(&widths));
        }
    }

    let title = if active {
        format!("{} · active", first.format("%B %Y"))
    } else {
        first.format("%B %Y").to_string()
    };

    f.render_widget(
        Paragraph::new(lines)
            .block(Block::default().borders(Borders::ALL).title(title))
            .wrap(Wrap { trim: false }),
        area,
    );
}

fn render_calendar_month(f: &mut Frame, area: Rect, app: &App) {
    let columns = calendar_month_columns(area.width);
    let gap = 1u16;
    let total_gap = gap * columns.saturating_sub(1) as u16;
    let usable = area.width.saturating_sub(total_gap);
    let base_width = usable / columns as u16;
    let remainder = usable % columns as u16;

    let mut x = area.x;
    for column in 0..columns {
        let width = base_width + if column < remainder as usize { 1 } else { 0 };
        let panel = Rect {
            x,
            y: area.y,
            width,
            height: area.height,
        };
        render_calendar_month_panel(
            f,
            panel,
            app,
            app.calendar.month_offset + column as i32,
            column == 0,
        );
        x = x.saturating_add(width).saturating_add(gap);
    }
}

fn render_calendar(f: &mut Frame, area: Rect, app: &App) {
    register_mouse_region(MouseTarget::Calendar, area);

    if app.calendar.view == CalendarView::Month {
        render_calendar_month(f, area, app);
        return;
    }

    let mut previous_day = String::new();
    let items: Vec<ListItem> = app
        .calendar
        .events
        .iter()
        .map(|event| {
            let day = calendar_day_label(event);
            let show_day = day != previous_day;
            previous_day = day;
            let (marker, marker_color) = calendar_response_marker(event);
            let day = if show_day {
                calendar_day_label(event)
            } else {
                "      ".into()
            };
            let meeting = if calendar_has_join_url(event) {
                "M"
            } else {
                " "
            };
            ListItem::new(Line::from(vec![
                Span::styled(
                    format!("{day}  "),
                    Style::default()
                        .fg(Color::Gray)
                        .add_modifier(Modifier::BOLD),
                ),
                Span::raw(format!("{:<11}  ", calendar_time_label(event))),
                Span::styled(
                    format!("[{marker}] "),
                    Style::default()
                        .fg(marker_color)
                        .add_modifier(Modifier::BOLD),
                ),
                Span::styled(
                    format!("[{meeting}] "),
                    if meeting == "M" {
                        Style::default().fg(ACCENT).add_modifier(Modifier::BOLD)
                    } else {
                        Style::default().fg(DIM)
                    },
                ),
                Span::styled(
                    event
                        .subject
                        .as_deref()
                        .unwrap_or("(no subject)")
                        .to_string(),
                    if calendar_needs_response(event) {
                        Style::default()
                            .fg(Color::Yellow)
                            .add_modifier(Modifier::BOLD)
                    } else {
                        Style::default()
                    },
                ),
            ]))
        })
        .collect();

    let items = if items.is_empty() {
        vec![ListItem::new(
            "No events in the next 7 days (or still loading).",
        )]
    } else {
        items
    };

    let mut state = ListState::default();
    if !app.calendar.events.is_empty() {
        state.select(Some(
            app.calendar
                .selected
                .min(app.calendar.events.len().saturating_sub(1)),
        ));
    }

    f.render_stateful_widget(
        List::new(items)
            .block(
                Block::default()
                    .borders(Borders::ALL)
                    .title(format!("Calendar — next {} days", app.calendar.days)),
            )
            .highlight_style(
                Style::default()
                    .fg(Color::Black)
                    .bg(ACCENT)
                    .add_modifier(Modifier::BOLD),
            ),
        area,
        &mut state,
    );
    let calendar_inner = Block::default().borders(Borders::ALL).inner(area);
    register_list_rows(
        MouseList::CalendarAgenda,
        calendar_inner,
        state.offset(),
        app.calendar.events.len(),
    );
}

// ---------------------------------------------------------------------------
// Teams
// ---------------------------------------------------------------------------

fn presence_is_out_of_office(presence: &m365_core::models::Presence) -> bool {
    presence
        .out_of_office_settings
        .as_ref()
        .and_then(|settings| settings.is_out_of_office)
        .unwrap_or(false)
        || presence
            .activity
            .as_deref()
            .is_some_and(|value| value.eq_ignore_ascii_case("outOfOffice"))
        || presence
            .availability
            .as_deref()
            .is_some_and(|value| value.eq_ignore_ascii_case("outOfOffice"))
}

fn compact_presence_message(raw: &str) -> String {
    let raw = raw.trim();
    if raw.is_empty() {
        return String::new();
    }

    let looks_like_html = raw.contains("<p")
        || raw.contains("<br")
        || raw.contains("</")
        || raw.contains("<div")
        || raw.contains("<span");

    let text = if looks_like_html {
        let rendered = crate::content::render_body(Some("html"), raw);
        crate::content::plain(&rendered.text)
    } else {
        raw.to_string()
    };

    text.split_whitespace().collect::<Vec<_>>().join(" ")
}

fn presence_out_of_office_message(presence: &m365_core::models::Presence) -> Option<String> {
    if !presence_is_out_of_office(presence) {
        return None;
    }

    Some(
        presence
            .out_of_office_settings
            .as_ref()
            .and_then(|settings| settings.message.as_deref())
            .map(compact_presence_message)
            .unwrap_or_default(),
    )
}

fn teams_ooo_chat_id<'a>(
    open_chat_id: Option<&'a str>,
    preview_chat_id: Option<&'a str>,
) -> Option<&'a str> {
    open_chat_id.or(preview_chat_id)
}

fn visible_chat_out_of_office(app: &App) -> Option<String> {
    let chat_id = teams_ooo_chat_id(
        app.teams.open_chat_id.as_deref(),
        app.teams.preview_chat_id.as_deref(),
    )?;
    let chat = app.teams.chats.iter().find(|chat| chat.id == chat_id)?;
    if !chat
        .chat_type
        .as_deref()
        .is_some_and(|kind| kind.eq_ignore_ascii_case("oneOnOne"))
    {
        return None;
    }

    let me_id = app.me.as_ref().map(|me| me.id.as_str());
    let user_id = app
        .teams
        .contact_user_ids
        .get(chat_id)
        .map(String::as_str)
        .or_else(|| chat.peer_user_id(me_id))?;
    let presence = app.teams.contact_presences.get(user_id)?;
    presence_out_of_office_message(presence)
}

fn contact_presence_marker(
    presence: Option<&m365_core::models::Presence>,
) -> (&'static str, Color) {
    let out_of_office = presence.is_some_and(presence_is_out_of_office);
    let availability = presence
        .and_then(|p| p.availability.as_deref())
        .unwrap_or("")
        .to_ascii_lowercase();
    let activity = presence
        .and_then(|p| p.activity.as_deref())
        .unwrap_or("")
        .to_ascii_lowercase();

    if out_of_office {
        ("◒", Color::LightMagenta)
    } else if activity == "presenting" || availability == "donotdisturb" {
        ("×", Color::Red)
    } else if activity == "inacall" || activity == "inameeting" || availability.starts_with("busy")
    {
        ("●", Color::Red)
    } else if availability == "away" || availability == "berightback" {
        ("◐", Color::Yellow)
    } else if availability.starts_with("available") {
        ("●", Color::LightGreen)
    } else {
        ("○", Color::DarkGray)
    }
}

fn render_teams(f: &mut Frame, area: Rect, app: &App) {
    let cols = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([Constraint::Length(32), Constraint::Min(20)])
        .split(area);

    register_mouse_region(MouseTarget::TeamsList, cols[0]);

    let me_id = app.me.as_ref().map(|m| m.id.as_str());
    // Show the same OOO banner while browsing cached chat previews as after
    // opening the conversation. Presence is already refreshed for the chat list,
    // so this stays local and does not add a Graph request on j/k navigation.
    let out_of_office = visible_chat_out_of_office(app);

    // Left list: chats or channels
    //
    // Chat rows render their selection explicitly instead of relying on the
    // generic List highlight style. The generic style sets one foreground for
    // the whole selected row, which would overwrite the contact-presence
    // colour. Explicit row styling keeps the same selection background while
    // allowing the presence glyph to retain its status colour.
    match app.teams.mode {
        TeamsMode::Chats => {
            let focused = app.teams.focus == TeamsFocus::List;
            let selected_bg = if focused { ACCENT } else { Color::Gray };
            let inner_width = cols[0].width.saturating_sub(3) as usize;

            let mut chat_rows: Vec<Option<&m365_core::models::Chat>> = app
                .teams
                .chats
                .iter()
                .filter(|chat| !app.teams_chat_is_archived(chat))
                .map(Some)
                .collect();
            chat_rows.push(None);
            if app.teams.archive_expanded {
                chat_rows.extend(
                    app.teams
                        .chats
                        .iter()
                        .filter(|chat| app.teams_chat_is_archived(chat))
                        .map(Some),
                );
            }

            let items: Vec<ListItem> = chat_rows
                .into_iter()
                .enumerate()
                .map(|(index, row)| {
                    let selected = index == app.teams.chat_sel;
                    let selection_style = if selected {
                        Style::default()
                            .fg(Color::Black)
                            .bg(selected_bg)
                            .add_modifier(Modifier::BOLD)
                    } else {
                        Style::default()
                    };

                    let Some(c) = row else {
                        let marker = if selected { "▏" } else { " " };
                        let arrow = if app.teams.archive_expanded {
                            "▾"
                        } else {
                            "▸"
                        };
                        let label = format!("{arrow} Archive [{}]", app.teams_archive_count());
                        let label = truncate(&label, inner_width);
                        let padding = inner_width.saturating_sub(label.chars().count());
                        let style = if selected {
                            selection_style
                        } else {
                            Style::default().fg(DIM).add_modifier(Modifier::BOLD)
                        };

                        return ListItem::new(Line::from(vec![
                            Span::styled(marker, selection_style),
                            Span::styled(label, style),
                            Span::styled(" ".repeat(padding), selection_style),
                        ]));
                    };

                    let marker = if app.teams_chat_is_stay_archived(&c.id) {
                        "S"
                    } else if selected {
                        "▏"
                    } else {
                        " "
                    };
                    let tier_style = if selected {
                        selection_style
                    } else {
                        match app.teams_chat_poll_tier(&c.id) {
                            ChatPollTier::Hot => Style::default()
                                .fg(Color::LightCyan)
                                .add_modifier(Modifier::BOLD),
                            ChatPollTier::Warm => Style::default().fg(ACCENT),
                            ChatPollTier::Cool => {
                                Style::default().fg(ACCENT).add_modifier(Modifier::DIM)
                            }
                            ChatPollTier::Normal => Style::default(),
                        }
                    };
                    let label = app
                        .teams
                        .contact_names
                        .get(&c.id)
                        .cloned()
                        .unwrap_or_else(|| c.label(me_id));
                    let one_on_one = c
                        .chat_type
                        .as_deref()
                        .is_some_and(|kind| kind.eq_ignore_ascii_case("oneOnOne"));
                    let user_id = app
                        .teams
                        .contact_user_ids
                        .get(&c.id)
                        .map(String::as_str)
                        .or_else(|| c.peer_user_id(me_id));

                    let unread = if one_on_one {
                        app.teams
                            .chat_unread_counts
                            .get(&c.id)
                            .copied()
                            .unwrap_or(0)
                    } else {
                        0
                    };
                    let unread_suffix = match unread {
                        0 => String::new(),
                        1..=99 => format!("[{unread}]"),
                        _ => "[+]".to_string(),
                    };
                    let external = app.teams.external_chats.contains(&c.id);
                    let suffix = match (external, unread_suffix.is_empty()) {
                        (true, true) => "↗".to_string(),
                        (true, false) => format!("↗ {unread_suffix}"),
                        (false, _) => unread_suffix,
                    };
                    let suffix_width = suffix.chars().count();

                    if !app.session.config.presence_read || !one_on_one {
                        let label_width = inner_width.saturating_sub(suffix_width);
                        let label = truncate(&label, label_width);
                        let padding =
                            inner_width.saturating_sub(label.chars().count() + suffix_width);
                        return ListItem::new(Line::from(vec![
                            Span::styled(marker, selection_style),
                            Span::styled(label, tier_style),
                            Span::styled(" ".repeat(padding), selection_style),
                            Span::styled(suffix, selection_style),
                        ]));
                    }

                    let presence = user_id.and_then(|id| app.teams.contact_presences.get(id));
                    let (symbol, color) = match presence {
                        Some(presence) => contact_presence_marker(Some(presence)),
                        None => ("×", Color::DarkGray),
                    };
                    let prefix_width = 2usize;
                    let label_width = inner_width.saturating_sub(prefix_width + suffix_width);
                    let label = truncate(&label, label_width);
                    let padding = inner_width
                        .saturating_sub(prefix_width + label.chars().count() + suffix_width);
                    let presence_style = if selected {
                        let selected_color = match color {
                            Color::Red => Color::LightRed,
                            Color::Yellow => Color::LightYellow,
                            Color::DarkGray => Color::White,
                            other => other,
                        };
                        Style::default()
                            .fg(selected_color)
                            .bg(Color::Black)
                            .add_modifier(Modifier::BOLD)
                    } else {
                        Style::default().fg(color)
                    };

                    ListItem::new(Line::from(vec![
                        Span::styled(marker, selection_style),
                        Span::styled(symbol, presence_style),
                        Span::styled(" ", selection_style),
                        Span::styled(label, tier_style),
                        Span::styled(" ".repeat(padding), selection_style),
                        Span::styled(suffix, selection_style),
                    ]))
                })
                .collect();

            let chat_row_count = items.len();
            let mut state = ListState::default();
            state.select(Some(app.teams.chat_sel));
            f.render_stateful_widget(
                List::new(items).block(panel_block("Chats (c→channels)", focused)),
                cols[0],
                &mut state,
            );
            let chat_inner = panel_block("Chats (c→channels)", focused).inner(cols[0]);
            register_list_rows(
                MouseList::TeamsChats,
                chat_inner,
                state.offset(),
                chat_row_count,
            );
        }
        TeamsMode::Channels => {
            let (title, items, sel): (&str, Vec<ListItem>, usize) = if app.teams.channels.is_empty()
            {
                let items = app
                    .teams
                    .teams
                    .iter()
                    .map(|t| ListItem::new(truncate(t.display_name.as_deref().unwrap_or(""), 30)))
                    .collect();
                ("Teams (Enter→channels)", items, app.teams.team_sel)
            } else {
                let items = app
                    .teams
                    .channels
                    .iter()
                    .map(|c| ListItem::new(truncate(c.display_name.as_deref().unwrap_or(""), 30)))
                    .collect();
                ("Channels (c→chats)", items, app.teams.channel_sel)
            };

            let item_count = items.len();
            let mut state = ListState::default();
            state.select(Some(sel));
            f.render_stateful_widget(
                selectable_list(items, title, app.teams.focus == TeamsFocus::List),
                cols[0],
                &mut state,
            );
            let browse_inner =
                panel_block(title, app.teams.focus == TeamsFocus::List).inner(cols[0]);
            register_list_rows(
                MouseList::TeamsBrowse,
                browse_inner,
                state.offset(),
                item_count,
            );
        }
    }

    // Right: messages + composer. The composer grows with its content (handy for
    // multi-line pastes) up to a cap; Min(5) leaves room for the border, the
    // pinned date header, and a couple of message rows on small terminals.
    let composer_width = cols[1].width.saturating_sub(2).max(1) as usize;
    let composer_rows = app.teams.composer.wrap(composer_width).len().clamp(1, 6) as u16;
    // One extra row while a reply/edit is being composed, for its context banner.
    let context_row =
        u16::from(app.teams.replying_to.is_some() || app.teams.editing_message.is_some());
    let oof_row = u16::from(out_of_office.is_some());
    let right = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Min(5),
            Constraint::Length(oof_row),
            Constraint::Length(composer_rows + context_row + 2),
        ])
        .split(cols[1]);
    register_mouse_region(MouseTarget::TeamsMessages, right[0]);

    let focused = app.teams.focus == TeamsFocus::Messages;
    let message_selection_visible =
        matches!(app.teams.focus, TeamsFocus::Messages | TeamsFocus::Composer);
    let previewing = app.teams.focus == TeamsFocus::List && app.teams.preview_chat_id.is_some();
    let base_title = if previewing {
        "Conversation preview · cached".to_string()
    } else if app.teams.unseen > 0 {
        format!("Conversation — ▼ {} new (g to jump)", app.teams.unseen)
    } else if focused {
        "Conversation (j/k select · t react · e edit · z copy-mode)".to_string()
    } else {
        "Conversation".to_string()
    };
    let topic = app
        .teams
        .open_chat_id
        .as_deref()
        .and_then(|chat_id| app.teams.chats.iter().find(|chat| chat.id == chat_id))
        .and_then(|chat| chat.topic.as_deref())
        .map(str::trim)
        .filter(|topic| !topic.is_empty());
    let title = match topic {
        Some(topic) => format!("{base_title} · topic: {}", truncate(topic, 48)),
        None => base_title,
    };

    // Build the final conversation rectangle first. Inline image sizing must use
    // the exact width available inside the border, not the whole terminal.
    let block = panel_block(&title, focused);
    let inner = block.inner(right[0]);
    f.render_widget(block, right[0]);
    let pane = Layout::default()
        .direction(Direction::Vertical)
        .constraints([Constraint::Length(1), Constraint::Min(0)])
        .split(inner);

    let inner_w = pane[1].width.max(1) as usize;
    let teams_image_count = app.teams.selected_images.len().min(4);
    let teams_image_height = if teams_image_count == 0 || pane[1].height == 0 {
        0
    } else {
        // Use the real source aspect ratio and terminal cell metrics even in a
        // short pane. Reserve at least one text row and let the image shrink to
        // whatever height is actually available.
        let available_height = pane[1].height;
        let max_image_height = (available_height.saturating_mul(3) / 5)
            .max(1)
            .min(available_height.saturating_sub(1).max(1));
        let image_col_width = (pane[1].width / teams_image_count as u16).max(1);
        let available = Rect::new(0, 0, image_col_width, max_image_height);

        app.teams
            .selected_images
            .iter()
            .take(teams_image_count)
            .filter_map(|image| {
                image
                    .state
                    .try_borrow()
                    .ok()
                    .map(|state| state.size_for(Resize::Fit(None), available).height)
            })
            .max()
            .unwrap_or(0)
            .min(max_image_height)
    };

    // The dedicated pinned row above the conversation already carries the
    // first visible day. Keep later inline separators for day boundaries.
    let (mut lines, msg_starts) = conversation_lines(app, message_selection_visible, false);
    if lines.is_empty() {
        let empty = if previewing && app.teams.messages.is_empty() {
            "No cached conversation for the selected chat."
        } else if !app.teams.messages.is_empty() {
            "No visible messages with the current Teams system-event filter."
        } else {
            "Select a conversation and press Enter."
        };
        lines.push(Line::styled(empty, Style::default().fg(DIM)));
    }

    // Wrap first, then reserve terminal rows immediately after the selected
    // message. This makes the Kitty image part of the scrolling conversation
    // instead of a detached gallery stuck to the bottom of the panel.
    let (mut rows, row_of_line) = crate::wrap::wrap_all(&lines, inner_w);
    let mut msg_rows: Vec<usize> = msg_starts
        .iter()
        .map(|&line| row_of_line.get(line).copied().unwrap_or(rows.len()))
        .collect();

    let inline_image_row = if teams_image_height > 0 && !msg_rows.is_empty() {
        let insert_at = msg_rows
            .get(app.teams.msg_sel + 1)
            .copied()
            .unwrap_or(rows.len());

        for _ in 0..teams_image_height {
            rows.insert(insert_at, Line::raw(""));
        }

        for row in msg_rows.iter_mut().skip(app.teams.msg_sel + 1) {
            *row += teams_image_height as usize;
        }

        Some(insert_at)
    } else {
        None
    };

    let pane_h = pane[1].height.max(1) as usize;
    let sel_end = inline_image_row
        .map(|row| row + teams_image_height as usize)
        .or_else(|| msg_rows.get(app.teams.msg_sel + 1).copied())
        .unwrap_or(rows.len());
    let scroll = sel_end
        .saturating_sub(pane_h)
        .min(rows.len().saturating_sub(pane_h)) as u16;

    // Always clear the pinned date row first. When the last live message for a
    // day disappears, sticky_day_label() intentionally returns None.
    f.render_widget(Clear, pane[0]);
    if let Some(label) = sticky_day_label(app, &msg_rows, scroll) {
        f.render_widget(Paragraph::new(day_separator(&label)), pane[0]);
    }

    register_inline_link_regions(&rows, pane[1], scroll, |row_index, link_index| {
        let message_index = msg_rows
            .iter()
            .enumerate()
            .rev()
            .find(|(_, start)| **start <= row_index)
            .map(|(index, _)| index)?;
        app.teams
            .messages_links
            .get(message_index)
            .is_some_and(|links| link_index < links.len())
            .then_some(MouseTarget::TeamsInlineLink(message_index, link_index))
    });

    // Text first; the graphics protocol image is drawn over its reserved blank
    // rows afterwards.
    f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), pane[1]);

    if let Some(image_row) = inline_image_row {
        let image_height = teams_image_height as usize;
        let viewport_top = scroll as usize;
        let viewport_bottom = viewport_top + pane[1].height as usize;

        // Selection scrolling should keep the whole image visible. If the
        // terminal is resized mid-frame and it no longer fits, wait for the next
        // frame rather than rescaling a clipped fragment.
        if image_row >= viewport_top
            && image_row + image_height <= viewport_bottom
            && teams_image_height > 0
        {
            let image_area = Rect {
                x: pane[1].x,
                y: pane[1].y + (image_row - viewport_top) as u16,
                width: pane[1].width,
                height: teams_image_height,
            };
            f.render_widget(Clear, image_area);

            let constraints =
                vec![Constraint::Ratio(1, teams_image_count as u32); teams_image_count];
            let image_cols = Layout::default()
                .direction(Direction::Horizontal)
                .constraints(constraints)
                .split(image_area);

            for (teams_image, area) in app
                .teams
                .selected_images
                .iter()
                .take(teams_image_count)
                .zip(image_cols.iter().copied())
            {
                if let Ok(mut state) = teams_image.state.try_borrow_mut() {
                    let bounds = Rect::new(0, 0, area.width, area.height);
                    let fitted = state.size_for(Resize::Fit(None), bounds);
                    if fitted.width == 0 || fitted.height == 0 {
                        continue;
                    }

                    // Small images are easier to follow when they start where
                    // the message text starts instead of floating in the middle
                    // of a wide conversation pane. Larger images stay centered.
                    let small_image =
                        fitted.width.saturating_mul(5) <= area.width.saturating_mul(3);
                    let fitted_x = if small_image {
                        // Selected message gutter: "▶ " + HH:MM + trailing space.
                        // Apply it for a single inline image so the image aligns
                        // with the message body rather than the pane border.
                        let text_indent = if teams_image_count == 1 {
                            (TIME_WIDTH as u16 + 3).min(area.width.saturating_sub(fitted.width))
                        } else {
                            0
                        };
                        area.x + text_indent
                    } else {
                        area.x + area.width.saturating_sub(fitted.width) / 2
                    };
                    let fitted_area = Rect::new(
                        fitted_x,
                        area.y + area.height.saturating_sub(fitted.height) / 2,
                        fitted.width.min(area.width),
                        fitted.height.min(area.height),
                    );
                    f.render_stateful_widget(
                        StatefulImage::new().resize(Resize::Fit(None)),
                        fitted_area,
                        &mut *state,
                    );

                    if let Some(Err(error)) = state.last_encoding_result() {
                        tracing::warn!("Teams inline image encoding failed: {error}");
                    }
                }
            }
        }
    }

    let composing = app.teams.focus == TeamsFocus::Composer;
    let title = if app.teams.editing_message.is_some() {
        "Edit message (Enter save · Esc cancel)"
    } else if composing {
        "Message (Enter send · Shift/Alt+Enter newline)"
    } else {
        "Message"
    };
    if let Some(message) = out_of_office.as_deref() {
        let value = if message.is_empty() {
            "Out of office".to_string()
        } else {
            format!("OOO: {message}")
        };
        let value = truncate(&value, right[1].width.max(1) as usize);
        f.render_widget(
            Paragraph::new(Span::styled(
                value,
                Style::default()
                    .fg(Color::LightMagenta)
                    .add_modifier(Modifier::BOLD),
            )),
            right[1],
        );
    }

    let composer_block = panel_block(title, composing);
    let mut composer_inner = composer_block.inner(right[2]);
    register_mouse_region(MouseTarget::TeamsComposer, right[2]);
    f.render_widget(composer_block, right[2]);

    // Show reply/edit context above the composer.
    if let Some(idx) = app.teams.replying_to {
        let banner = Rect {
            height: 1,
            ..composer_inner
        };
        composer_inner = Rect {
            y: composer_inner.y + 1,
            height: composer_inner.height.saturating_sub(1),
            ..composer_inner
        };
        let who = app
            .teams
            .messages
            .get(idx)
            .map(|m| m.author())
            .unwrap_or_default();
        let excerpt = app
            .teams
            .messages_rendered
            .get(idx)
            .map(|t| truncate(&crate::content::plain(t).replace('\n', " "), 60))
            .unwrap_or_default();
        f.render_widget(
            Paragraph::new(Line::from(vec![
                Span::styled("┃ replying to ", Style::default().fg(ACCENT)),
                Span::styled(who, Style::default().fg(Color::LightGreen)),
                Span::styled(format!(": {excerpt}"), Style::default().fg(DIM)),
            ])),
            banner,
        );
    } else if let Some((_, message_id)) = app.teams.editing_message.as_ref() {
        let banner = Rect {
            height: 1,
            ..composer_inner
        };
        composer_inner = Rect {
            y: composer_inner.y + 1,
            height: composer_inner.height.saturating_sub(1),
            ..composer_inner
        };
        let excerpt = app
            .teams
            .messages
            .iter()
            .position(|message| &message.id == message_id)
            .and_then(|idx| app.teams.messages_rendered.get(idx))
            .map(|text| truncate(&crate::content::plain(text).replace('\n', " "), 68))
            .unwrap_or_else(|| "(original message not in loaded page)".to_string());
        f.render_widget(
            Paragraph::new(Line::from(vec![
                Span::styled("┃ editing ", Style::default().fg(ACCENT)),
                Span::styled(excerpt, Style::default().fg(DIM)),
            ])),
            banner,
        );
    }

    app.text_width_hint
        .set(composer_inner.width.max(1) as usize);
    if app.teams.composer.is_empty() && !composing {
        f.render_widget(
            Paragraph::new(Span::styled(
                "press i or double-click to type · Enter to send",
                Style::default().fg(DIM),
            )),
            composer_inner,
        );
    } else if let Some((x, y)) = render_text_area(f, composer_inner, &app.teams.composer, composing)
    {
        f.set_cursor_position((x, y));
    }
}

// ---------------------------------------------------------------------------
// Overlays
// ---------------------------------------------------------------------------

const TEAMS_COMMANDS_TEXT: &str = " /topic <text>       set chat topic/title (group chats only)
 /rename <name>      rename chat (group chats only; asks for confirmation)
 /edit <text>        replace selected own message text
 /pin                pin selected message (replaces current pin; asks confirmation)
 /unpin              unpin selected message
 /pins               show current pinned message; Enter jump · u unpin
 /unread             mark current chat unread
 /delete             delete selected own message (asks confirmation)
 /ooo                show Out of Office
 /ooo set            set/edit scheduled Out of Office
 /ooo clear          disable Out of Office (asks confirmation)
 /help               show this command list
 /help all           show full application/key help

 Formatting: **bold**  *italic*  ~~strike~~  `code`
             > quote   - list item   [text](https://url)

 Commands that act on a message use the currently selected ▶ message.";
const HELP_TEXT: &str = "\
 M365 TUI — keys\n\
 \n\
 Global:  F1 Outlook · F2 Teams · F3 Calendar · F4 ntfy snooze · F5 force poll · F6 diagnostics · F7 contact diagnostics · Ctrl+P palette · p presence · ? help · q quit\n\
  Presence: p menu · 1-6 state · m set/edit status message · c clear message · a automatic\n\
 \n\
 NTFY:    F4 menu · j/k choose · Enter apply · c/0 resume now · Esc cancel\n\
          Snooze: 1h · 2h · 4h · 8h · 12h · 24h · Resume now\n\
 \n\
 Links:   o list links in the message · 1-9 open in browser\n\
 Attach:  A list attachments · 1-9 save to your Downloads folder\n\
          when writing: Tab to Attach, type a path, Enter to attach\n\
 \n\
 Copying: y yank focused message · Y yank whole view\n\
          z copy mode (full-width, borderless — drag-select cleanly)\n\
 \n\
 Moving:  h/← out a pane · l/→ into it (opens what's selected)\n\
          j/k or ↑/↓ move · arrows work everywhere hjkl does\n\
 \n\
 Outlook: Enter open · u read/unread · c compose · r reply · a reply-all\n\
          f forward · / search · g calendar · C categories · Ctrl+1-9 color filter\n\
          Ctrl+0 clear filter · in the reading pane j/k scroll\n\
 \n\
 Teams:   c chats/channels · x archive/restore · X toggle Stay archived\n\
          g profile on chat · g newest in messages · t react · e edit\n\
          a/i type message · r reply to selected · Enter send/save\n\
          /topic <text> (group only) · /rename <name> (group only)\n\
          /edit <text> · /pin · /unpin · /pins · /unread · /delete\n\
          /ooo · /ooo set · /ooo clear\n\
          /help commands only · /help all full help\n\
          Markdown: **bold** · *italic* · ~~strike~~ · `code` · > quote · - list · [text](url)\n\
 \n\
 Calendar agenda: j/k select · Enter/g detail · o open meeting · n today\n\
           a accept · d decline · t tentative · r refresh · w range · v month\n\
 Calendar month:  j/k event · Enter/g detail · o open meeting · n today\n\
           ←/→ previous/next month · a/d/t RSVP · v agenda\n\
 \n\
 Compose: Tab/Shift+Tab field · Ctrl+S send · Esc cancel\n\
          ←→↑↓ move · Ctrl+←→ by word · Home/End line · Ctrl+Home/End all\n\
          Backspace/Delete · Ctrl+W word · Ctrl+U to line start · Ctrl+K to end\n\
          Enter newline in body · paste works (bracketed paste)\n\
 \n\
 Help:    j/k or ↑/↓ scroll · PgUp/PgDn · Home/End · Esc close.";

pub(crate) fn overlay_copy_text(app: &App, overlay: &Overlay) -> Option<String> {
    match overlay {
        Overlay::Notice(message) => Some(message.clone()),
        Overlay::TeamsCommands => Some(TEAMS_COMMANDS_TEXT.to_string()),
        Overlay::Help => Some(HELP_TEXT.to_string()),
        Overlay::Diagnostics => Some(diagnostics::text(app)),
        Overlay::ContactDiagnostics => Some(diagnostics::contact_text(app)),
        Overlay::ContactProfile => Some(crate::app::lines_to_plain(&contact_profile_lines(app))),
        Overlay::CalendarEvent => app
            .calendar
            .events
            .get(app.calendar.selected)
            .map(|event| crate::app::lines_to_plain(&calendar_event_detail(event))),
        Overlay::OutOfOffice(view) => Some(view.text()),
        _ => None,
    }
}

fn calendar_event_detail(event: &m365_core::models::Event) -> Vec<Line<'static>> {
    let subject = event
        .subject
        .as_deref()
        .unwrap_or("(no subject)")
        .to_string();
    let date = event
        .start
        .as_ref()
        .and_then(calendar_local_datetime)
        .map(|value| value.format("%A %d.%m.%Y").to_string())
        .unwrap_or_else(|| "unknown".into());
    let time = if event.is_all_day.unwrap_or(false) {
        "all day".to_string()
    } else {
        calendar_time_label(event)
    };

    let organizer = event
        .organizer
        .as_ref()
        .and_then(|recipient| recipient.email_address.as_ref())
        .map(|address| {
            address
                .name
                .clone()
                .or_else(|| address.address.clone())
                .unwrap_or_else(|| "unknown".into())
        })
        .unwrap_or_else(|| "unknown".into());

    let location = event
        .location
        .as_ref()
        .and_then(|location| location.display_name.clone())
        .filter(|value| !value.trim().is_empty())
        .unwrap_or_else(|| "-".into());

    let (_, response_color) = calendar_response_marker(event);
    let response = calendar_response_label(event);
    let online = event
        .online_meeting
        .as_ref()
        .and_then(|meeting| meeting.join_url.clone())
        .filter(|value| !value.trim().is_empty())
        .unwrap_or_else(|| {
            if event.is_online_meeting.unwrap_or(false) {
                "online meeting".into()
            } else {
                "-".into()
            }
        });

    let preview = event
        .body_preview
        .as_deref()
        .unwrap_or("")
        .trim()
        .to_string();

    let mut lines = vec![
        Line::from(Span::styled(
            subject,
            Style::default().add_modifier(Modifier::BOLD),
        )),
        Line::from(""),
        Line::from(vec![
            Span::styled("Date:      ", Style::default().fg(Color::Gray)),
            Span::raw(date),
        ]),
        Line::from(vec![
            Span::styled("Time:      ", Style::default().fg(Color::Gray)),
            Span::raw(time),
        ]),
        Line::from(vec![
            Span::styled("Status:    ", Style::default().fg(Color::Gray)),
            Span::styled(
                response.to_string(),
                Style::default()
                    .fg(response_color)
                    .add_modifier(Modifier::BOLD),
            ),
        ]),
        Line::from(vec![
            Span::styled("Organizer: ", Style::default().fg(Color::Gray)),
            Span::raw(organizer),
        ]),
        Line::from(vec![
            Span::styled("Location:  ", Style::default().fg(Color::Gray)),
            Span::raw(location),
        ]),
        Line::from(vec![
            Span::styled("Meeting:   ", Style::default().fg(Color::Gray)),
            Span::raw(online),
        ]),
    ];

    if !preview.is_empty() {
        lines.push(Line::from(""));
        lines.push(Line::from(Span::styled(
            "Preview",
            Style::default()
                .fg(Color::Gray)
                .add_modifier(Modifier::BOLD),
        )));
        lines.push(Line::from(preview));
    }

    lines
}

fn contact_profile_field(
    lines: &mut Vec<Line<'static>>,
    label: &'static str,
    value: Option<String>,
) {
    let Some(value) = value
        .map(|value| value.trim().to_string())
        .filter(|value| !value.is_empty())
    else {
        return;
    };

    lines.push(Line::from(vec![
        Span::styled(format!("{label:<12}"), Style::default().fg(Color::Gray)),
        Span::raw(value),
    ]));
}

fn contact_profile_lines(app: &App) -> Vec<Line<'static>> {
    let Some(profile) = app.contact_profile.as_ref() else {
        return vec![Line::raw("No contact selected.")];
    };

    let presence = profile
        .user_id
        .as_deref()
        .and_then(|id| app.teams.contact_presences.get(id));
    let (symbol, color) = contact_presence_marker(presence);

    let mut lines = vec![
        Line::from(vec![
            Span::styled(
                format!("{symbol} "),
                Style::default().fg(color).add_modifier(Modifier::BOLD),
            ),
            Span::styled(
                profile.display_name.clone(),
                Style::default().add_modifier(Modifier::BOLD),
            ),
        ]),
        Line::raw(""),
    ];

    if let Some(presence) = presence {
        let status = match (
            presence.availability.as_deref(),
            presence.activity.as_deref(),
        ) {
            (Some(availability), Some(activity))
                if !availability.eq_ignore_ascii_case(activity) =>
            {
                Some(format!("{availability} · {activity}"))
            }
            (Some(availability), _) => Some(availability.to_string()),
            (_, Some(activity)) => Some(activity.to_string()),
            _ => None,
        };
        contact_profile_field(&mut lines, "Status:", status);
        if let Some(message) = presence_out_of_office_message(presence) {
            contact_profile_field(
                &mut lines,
                "Out of office:",
                Some(if message.is_empty() {
                    "active".to_string()
                } else {
                    message
                }),
            );
        }
    }

    if let Some(person) = profile.person.as_ref() {
        contact_profile_field(&mut lines, "Position:", person.job_title.clone());
        contact_profile_field(&mut lines, "Department:", person.department.clone());
        contact_profile_field(&mut lines, "Company:", person.company_name.clone());
        contact_profile_field(&mut lines, "Office:", person.office_location.clone());

        let email = person
            .scored_email_addresses
            .iter()
            .find_map(|address| address.address.clone())
            .or_else(|| person.user_principal_name.clone())
            .or_else(|| profile.fallback_email.clone());
        contact_profile_field(&mut lines, "E-mail:", email);

        let phones = person
            .phones
            .iter()
            .filter_map(|phone| {
                let number = phone.number.as_deref()?.trim();
                if number.is_empty() {
                    return None;
                }
                Some(match phone.phone_type.as_deref() {
                    Some(kind) if !kind.trim().is_empty() => {
                        format!("{number} ({kind})")
                    }
                    _ => number.to_string(),
                })
            })
            .collect::<Vec<_>>();
        for (index, phone) in phones.into_iter().enumerate() {
            contact_profile_field(
                &mut lines,
                if index == 0 { "Phone:" } else { "" },
                Some(phone),
            );
        }

        contact_profile_field(&mut lines, "IM:", person.im_address.clone());
    } else {
        contact_profile_field(&mut lines, "E-mail:", profile.fallback_email.clone());
    }

    contact_profile_field(&mut lines, "Account:", Some(profile.account.clone()));

    if profile.loading {
        lines.push(Line::raw(""));
        lines.push(Line::styled("Loading profile…", Style::default().fg(DIM)));
    }

    lines
}

fn render_overlay(f: &mut Frame, app: &App, overlay: &Overlay) {
    match overlay {
        Overlay::Notice(message) => {
            let area = centered(66, 30, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(format!(
                    "{message}\n\nAny key dismisses · auto-closes in 3s"
                ))
                .wrap(Wrap { trim: false })
                .style(Style::default().fg(Color::Yellow))
                .block(popup_block("Calendar notice")),
                area,
            );
        }
        Overlay::TeamsCommands => {
            let area = centered(72, 66, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block = popup_block("Teams commands — wheel/j/k scroll · Esc close");
            let inner = block.inner(area);
            let text = TEAMS_COMMANDS_TEXT;

            let lines: Vec<Line<'static>> = text
                .split('\n')
                .map(|line| Line::raw(line.to_string()))
                .collect();
            let (rows, _) = crate::wrap::wrap_all(&lines, inner.width.max(1) as usize);
            let max = (rows.len() as u16).saturating_sub(inner.height);
            app.help_max_scroll.set(max);
            let scroll = app.help_scroll.min(max);

            f.render_widget(block, area);
            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), inner);
        }
        Overlay::Help => {
            let area = centered(60, 60, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block = popup_block("Help — wheel/j/k scroll · Esc close");
            let inner = block.inner(area);
            let text = HELP_TEXT;

            let lines: Vec<Line<'static>> = text
                .split('\n')
                .map(|line| Line::raw(line.to_string()))
                .collect();
            let (rows, _) = crate::wrap::wrap_all(&lines, inner.width as usize);
            let max = (rows.len() as u16).saturating_sub(inner.height);
            app.help_max_scroll.set(max);
            let scroll = app.help_scroll.min(max);

            f.render_widget(block, area);
            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), inner);
        }
        Overlay::Diagnostics => {
            let area = centered(84, 86, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);

            let block = popup_block(
                "Diagnostics — c copy/export · l log · r refresh · wheel/j/k scroll · Esc close",
            );
            let inner = block.inner(area);
            let text = diagnostics::text(app);

            let lines: Vec<Line<'static>> = text
                .lines()
                .map(|line| {
                    if line.is_empty() {
                        return Line::raw("");
                    }
                    if !line.starts_with(' ') {
                        return Line::from(Span::styled(
                            line.to_string(),
                            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
                        ));
                    }

                    let marker = [
                        ('●', Color::Green),
                        ('○', Color::DarkGray),
                        ('!', Color::Yellow),
                        ('×', Color::Red),
                        ('?', Color::DarkGray),
                    ]
                    .into_iter()
                    .find_map(|(symbol, color)| {
                        line.find(symbol).map(|index| (symbol, color, index))
                    });

                    if let Some((symbol, color, index)) = marker {
                        let end = index + symbol.len_utf8();
                        Line::from(vec![
                            Span::styled(
                                line[..index].to_string(),
                                Style::default().fg(Color::White),
                            ),
                            Span::styled(
                                symbol.to_string(),
                                Style::default().fg(color).add_modifier(Modifier::BOLD),
                            ),
                            Span::styled(
                                line[end..].to_string(),
                                Style::default().fg(Color::White),
                            ),
                        ])
                    } else {
                        Line::from(Span::styled(
                            line.to_string(),
                            Style::default().fg(Color::White),
                        ))
                    }
                })
                .collect();

            let (rows, _) = crate::wrap::wrap_all(&lines, inner.width.max(1) as usize);
            let max = (rows.len() as u16).saturating_sub(inner.height);
            app.diagnostics_max_scroll.set(max);
            let scroll = app.diagnostics_scroll.min(max);

            f.render_widget(block, area);
            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), inner);
        }
        Overlay::ContactDiagnostics => {
            let area = centered(84, 86, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);

            let block = popup_block("Contact diagnostics — wheel/j/k scroll · Esc close");
            let inner = block.inner(area);
            let text = diagnostics::contact_text(app);

            let lines: Vec<Line<'static>> = text
                .lines()
                .map(|line| {
                    if line.is_empty() {
                        return Line::raw("");
                    }
                    if !line.starts_with(' ') {
                        return Line::from(Span::styled(
                            line.to_string(),
                            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
                        ));
                    }

                    let marker = [
                        ('●', Color::Green),
                        ('○', Color::DarkGray),
                        ('!', Color::Yellow),
                        ('×', Color::Red),
                        ('?', Color::DarkGray),
                    ]
                    .into_iter()
                    .find_map(|(symbol, color)| {
                        line.find(symbol).map(|index| (symbol, color, index))
                    });

                    if let Some((symbol, color, index)) = marker {
                        let end = index + symbol.len_utf8();
                        Line::from(vec![
                            Span::styled(
                                line[..index].to_string(),
                                Style::default().fg(Color::White),
                            ),
                            Span::styled(
                                symbol.to_string(),
                                Style::default().fg(color).add_modifier(Modifier::BOLD),
                            ),
                            Span::styled(
                                line[end..].to_string(),
                                Style::default().fg(Color::White),
                            ),
                        ])
                    } else {
                        Line::from(Span::styled(
                            line.to_string(),
                            Style::default().fg(Color::White),
                        ))
                    }
                })
                .collect();

            let (rows, _) = crate::wrap::wrap_all(&lines, inner.width.max(1) as usize);
            let max = (rows.len() as u16).saturating_sub(inner.height);
            app.contact_diagnostics_max_scroll.set(max);
            let scroll = app.contact_diagnostics_scroll.min(max);

            f.render_widget(block, area);
            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), inner);
        }
        Overlay::ContactProfile => {
            let area = centered(76, 72, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);

            let block = popup_block("Contact profile — j/k scroll · Esc close");
            let inner = block.inner(area);
            f.render_widget(block, area);

            let profile = app.contact_profile.as_ref();

            // Keep the contact text at a stable x-position regardless of whether
            // an avatar exists or has finished loading. Reserve at most 25% of
            // the profile width for the image, capped at the previous 18 cells.
            let avatar_width = (inner.width / 4).min(18);
            let columns = Layout::default()
                .direction(Direction::Horizontal)
                .constraints([Constraint::Length(avatar_width), Constraint::Min(1)])
                .split(inner);
            let avatar_area = columns[0];
            let text_area = columns[1];

            let lines = contact_profile_lines(app);
            let (rows, _) = crate::wrap::wrap_all(&lines, text_area.width.max(1) as usize);
            let max = (rows.len() as u16).saturating_sub(text_area.height);
            app.contact_profile_max_scroll.set(max);
            let scroll = app.contact_profile_scroll.min(max);

            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), text_area);

            if let Some(profile) = profile {
                if let Some(avatar) = profile.avatar.as_ref() {
                    if avatar_area.width > 0 && avatar_area.height > 0 {
                        if let Ok(mut state) = avatar.state.try_borrow_mut() {
                            let bounds =
                                Rect::new(0, 0, avatar_area.width, avatar_area.height.clamp(1, 12));
                            let fitted = state.size_for(Resize::Fit(None), bounds);
                            if fitted.width > 0 && fitted.height > 0 {
                                let image_area = Rect::new(
                                    avatar_area.x
                                        + avatar_area.width.saturating_sub(fitted.width) / 2,
                                    avatar_area.y
                                        + avatar_area.height.saturating_sub(fitted.height) / 2,
                                    fitted.width.min(avatar_area.width),
                                    fitted.height.min(avatar_area.height),
                                );
                                f.render_stateful_widget(
                                    StatefulImage::new().resize(Resize::Fit(None)),
                                    image_area,
                                    &mut *state,
                                );
                            }
                        }
                    }
                }
            }
        }
        Overlay::Calendar => {
            let area = centered(70, 70, f.area());
            f.render_widget(Clear, area);
            let mut previous_day = String::new();
            let items: Vec<ListItem> = app
                .calendar
                .events
                .iter()
                .map(|event| {
                    let day = calendar_day_label(event);
                    let show_day = day != previous_day;
                    previous_day = day;
                    ListItem::new(calendar_plain_line(event, show_day))
                })
                .collect();
            let list = if items.is_empty() {
                List::new(vec![ListItem::new(
                    "No events in the next 7 days (or still loading).",
                )])
            } else {
                List::new(items)
            };
            f.render_widget(
                list.block(popup_block(&format!(
                    "Calendar — next {} days (Esc to close)",
                    app.calendar.days
                ))),
                area,
            );
        }
        Overlay::CalendarEvent => {
            let area = centered(76, 76, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);

            if let Some(event) = app.calendar.events.get(app.calendar.selected) {
                f.render_widget(
                    Paragraph::new(calendar_event_detail(event))
                        .block(popup_block("Calendar event — Esc to close"))
                        .wrap(Wrap { trim: false }),
                    area,
                );
            } else {
                f.render_widget(
                    Paragraph::new("No calendar event selected.")
                        .block(popup_block("Calendar event — Esc to close")),
                    area,
                );
            }
        }
        Overlay::Search { query } => {
            let area = centered(60, 20, f.area());
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(format!(
                    "Search mail:\n\n> {query}▏\n\nEnter to search · Esc to cancel"
                ))
                .block(popup_block("Search")),
                area,
            );
        }
        Overlay::Palette { query, sel } => {
            let area = centered(50, 60, f.area());
            f.render_widget(Clear, area);
            let matches = filter_commands(query);
            let block = popup_block("Command palette");
            let inner = block.inner(area);
            f.render_widget(block, area);
            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([Constraint::Length(2), Constraint::Min(0)])
                .split(inner);
            f.render_widget(Paragraph::new(format!("> {query}▏")), rows[0]);
            let items: Vec<ListItem> = matches
                .iter()
                .map(|(_, label)| ListItem::new(*label))
                .collect();
            let mut st = ListState::default();
            st.select(Some(*sel));
            f.render_stateful_widget(
                List::new(items).highlight_style(
                    Style::default()
                        .fg(Color::Black)
                        .bg(ACCENT)
                        .add_modifier(Modifier::BOLD),
                ),
                rows[1],
                &mut st,
            );
        }
        Overlay::Compose(c) => render_compose(f, c, app),
        Overlay::React { row, col } => {
            // Tele-style picker: 4 lines × 7 fixed four-column cells. Keeping
            // each row as one Line avoids per-cell wrapping and wcwidth drift.
            let frame = f.area();
            let width = 33u16.min(frame.width.max(1));
            let height = 8u16.min(frame.height.max(1));
            let area = Rect {
                x: frame.x + frame.width.saturating_sub(width) / 2,
                y: frame.y + frame.height.saturating_sub(height) / 2,
                width,
                height,
            };

            f.render_widget(Clear, area);
            let block = popup_block("React");
            let inner = block.inner(area);
            f.render_widget(block, area);

            let mut lines = Vec::with_capacity(4);
            for (row_index, chunk) in crate::app::REACTIONS
                .chunks(crate::app::REACTION_COLS)
                .enumerate()
            {
                let mut spans = Vec::with_capacity(chunk.len());
                for (col_index, emoji) in chunk.iter().enumerate() {
                    let style = if row_index == *row && col_index == *col {
                        Style::default()
                            .fg(Color::Black)
                            .bg(ACCENT)
                            .add_modifier(Modifier::BOLD)
                    } else {
                        Style::default()
                    };
                    spans.push(Span::styled(format!(" {emoji} "), style));
                }
                lines.push(Line::from(spans));
            }

            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([
                    Constraint::Length(4),
                    Constraint::Min(0),
                    Constraint::Length(1),
                ])
                .split(inner);

            f.render_widget(Paragraph::new(lines), rows[0]);
            f.render_widget(
                Paragraph::new(Span::styled(
                    "hjkl/arrows · Enter react · Esc close",
                    Style::default().fg(DIM),
                )),
                rows[2],
            );
        }
        Overlay::PinnedMessages { messages, sel, .. } => {
            let area = centered(76, 60, f.area());
            f.render_widget(Clear, area);
            let title = if messages.len() <= 1 {
                "Pinned message — Enter jump · u unpin · Esc close"
            } else {
                "Pinned messages — j/k move · Enter jump · u unpin · Esc close"
            };
            let block = popup_block(title);
            let inner = block.inner(area);
            f.render_widget(block, area);

            if messages.is_empty() {
                f.render_widget(Paragraph::new("No pinned messages."), inner);
            } else {
                let items: Vec<ListItem> = messages
                    .iter()
                    .map(|message| {
                        let author = message.author();
                        let preview = message.text_preview(100);
                        ListItem::new(Line::from(vec![
                            Span::styled(
                                format!("{author}: "),
                                Style::default()
                                    .fg(Color::LightGreen)
                                    .add_modifier(Modifier::BOLD),
                            ),
                            Span::raw(preview),
                        ]))
                    })
                    .collect();
                let mut state = ListState::default();
                state.select(Some((*sel).min(messages.len().saturating_sub(1))));
                f.render_stateful_widget(
                    List::new(items)
                        .highlight_style(
                            Style::default()
                                .fg(Color::Black)
                                .bg(ACCENT)
                                .add_modifier(Modifier::BOLD),
                        )
                        .highlight_symbol("▏"),
                    inner,
                    &mut state,
                );
            }
        }
        Overlay::ConfirmAutomationPeer {
            peer_id,
            dotenv_path,
        } => {
            let area = centered(90, 80, f.area());
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(format!(
                    "Add this one-to-one peer to M365_TEAMS_AUTOMATION_PEERS?\n\nPeer ID: {peer_id}\nConfig:  {dotenv_path}\n\nWorkflows \"Post as User\" messages in this chat will be treated as incoming automation messages.\n\nPress y to add. Any other key cancels."
                ))
                .wrap(Wrap { trim: false })
                .block(popup_block("Add automation peer?")),
                area,
            );
        }
        Overlay::ConfirmRename { name, .. } => {
            let area = centered(66, 32, f.area());
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(format!(
                    "Rename this group chat to:\n\n{name}\n\nMicrosoft Graph stores the chat title in the topic property.\n\nPress y to rename. Any other key cancels."
                ))
                .wrap(Wrap { trim: false })
                .block(popup_block("Rename group chat?")),
                area,
            );
        }
        Overlay::ConfirmReplacePin { .. } => {
            let area = centered(62, 28, f.area());
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(
                    "Teams chat supports only one pinned message at a time.\n\nPinning this message will replace the current pinned message, if there is one.\n\nPress y to continue. Any other key cancels.",
                )
                .wrap(Wrap { trim: false })
                .block(popup_block("Replace pinned message?")),
                area,
            );
        }
        Overlay::ConfirmDelete { .. } => {
            let area = centered(58, 24, f.area());
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(
                    "Soft-delete the selected Teams message?\n\nPress y to delete. Any other key cancels.",
                )
                .wrap(Wrap { trim: false })
                .block(popup_block("Delete message")),
                area,
            );
        }
        Overlay::OutlookCategories { message_id, sel } => {
            let area = centered(76, 72, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block = popup_block(
                "Outlook categories — Space/Enter assign · e color · r refresh · Esc close",
            );
            let inner = block.inner(area);
            f.render_widget(block, area);

            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([
                    Constraint::Length(2),
                    Constraint::Min(1),
                    Constraint::Length(1),
                ])
                .split(inner);
            let message = app
                .outlook
                .messages
                .iter()
                .find(|message| message.id == *message_id)
                .or_else(|| {
                    app.outlook
                        .reading
                        .as_ref()
                        .filter(|message| message.id == *message_id)
                });
            let subject = message
                .and_then(|message| message.subject.as_deref())
                .unwrap_or("(no subject)");
            f.render_widget(
                Paragraph::new(format!(
                    "Message: {}\nServer category names are authoritative; m365-tui changes assignments/colors only.",
                    truncate(subject, rows[0].width.saturating_sub(9) as usize)
                )),
                rows[0],
            );

            let items: Vec<ListItem> = app
                .outlook
                .master_categories
                .iter()
                .map(|category| {
                    let checked = message.is_some_and(|message| {
                        message
                            .categories
                            .iter()
                            .any(|name| name == &category.display_name)
                    });
                    let slot = outlook_color_slot_for_preset(&category.color);
                    let key = slot
                        .map(|slot| (slot + 1).to_string())
                        .unwrap_or_else(|| "-".to_string());
                    let swatch = match slot {
                        Some(slot) => {
                            Span::styled(" ", Style::default().bg(outlook_slot_color(slot)))
                        }
                        None => Span::styled("·", Style::default().fg(DIM)),
                    };
                    ListItem::new(Line::from(vec![
                        Span::raw(format!("[{}] {key} ", if checked { "x" } else { " " })),
                        swatch,
                        Span::raw(" "),
                        Span::raw(category.display_name.clone()),
                    ]))
                })
                .collect();
            if items.is_empty() {
                f.render_widget(
                    Paragraph::new("No Outlook master categories are defined."),
                    rows[1],
                );
            } else {
                let mut state = ListState::default();
                state.select(Some((*sel).min(items.len().saturating_sub(1))));
                f.render_stateful_widget(
                    List::new(items)
                        .highlight_style(
                            Style::default()
                                .fg(Color::Black)
                                .bg(ACCENT)
                                .add_modifier(Modifier::BOLD),
                        )
                        .highlight_symbol("▏"),
                    rows[1],
                    &mut state,
                );
                register_list_rows(
                    MouseList::OutlookCategories,
                    rows[1],
                    state.offset(),
                    app.outlook.master_categories.len(),
                );
            }
            let pending = if app.outlook.category_write_pending {
                "write pending"
            } else {
                "click select · double-click assign/remove"
            };
            f.render_widget(
                Paragraph::new(Span::styled(pending, Style::default().fg(DIM))),
                rows[2],
            );
        }
        Overlay::OutlookCategoryColor {
            category_sel, sel, ..
        } => {
            let area = centered(54, 58, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let category_name = app
                .outlook
                .master_categories
                .get(*category_sel)
                .map(|category| category.display_name.as_str())
                .unwrap_or("category");
            let title = format!("Color — {category_name}");
            let block = popup_block(&title);
            let inner = block.inner(area);
            f.render_widget(block, area);

            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([Constraint::Min(1), Constraint::Length(1)])
                .split(inner);
            let items: Vec<ListItem> = OUTLOOK_COLOR_SLOTS
                .iter()
                .enumerate()
                .map(|(index, slot)| {
                    ListItem::new(Line::from(vec![
                        Span::styled(
                            format!("{} ", index + 1),
                            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
                        ),
                        Span::styled("  ", Style::default().bg(outlook_slot_color(index))),
                        Span::raw(format!("  {}", slot.label)),
                    ]))
                })
                .collect();
            let mut state = ListState::default();
            state.select(Some(
                (*sel).min(OUTLOOK_COLOR_SLOTS.len().saturating_sub(1)),
            ));
            f.render_stateful_widget(
                List::new(items)
                    .highlight_style(
                        Style::default()
                            .fg(Color::Black)
                            .bg(ACCENT)
                            .add_modifier(Modifier::BOLD),
                    )
                    .highlight_symbol("▏"),
                rows[0],
                &mut state,
            );
            register_list_rows(
                MouseList::OutlookColors,
                rows[0],
                state.offset(),
                OUTLOOK_COLOR_SLOTS.len(),
            );
            f.render_widget(
                Paragraph::new(Span::styled(
                    "1-9/Enter set · b back · click select · double-click set",
                    Style::default().fg(DIM),
                )),
                rows[1],
            );
        }
        Overlay::Attachments => {
            let area = centered(70, 50, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block = popup_block("Attachments — double-click or 1-9 to save · Esc close");
            let inner = block.inner(area);
            f.render_widget(block, area);
            let items: Vec<ListItem> = app
                .outlook
                .reading_attachments
                .iter()
                .take(9)
                .enumerate()
                .map(|(i, a)| {
                    ListItem::new(Line::from(vec![
                        Span::styled(
                            format!("{} ", i + 1),
                            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
                        ),
                        Span::raw(a.display_name()),
                        Span::styled(
                            format!(
                                "  {}  {}",
                                a.human_size(),
                                a.content_type.clone().unwrap_or_default()
                            ),
                            Style::default().fg(DIM),
                        ),
                    ]))
                })
                .collect();
            let item_count = items.len();
            let list_area = Rect {
                height: inner.height.saturating_sub(1),
                ..inner
            };
            let selected = app.attachment_sel.filter(|index| *index < item_count);
            let mut state = ListState::default().with_selected(selected);
            f.render_stateful_widget(
                List::new(items)
                    .highlight_style(
                        Style::default()
                            .fg(Color::Black)
                            .bg(ACCENT)
                            .add_modifier(Modifier::BOLD),
                    )
                    .highlight_symbol("▏"),
                list_area,
                &mut state,
            );
            register_list_rows(MouseList::Attachments, list_area, 0, item_count);
            let download_dir = crate::files::download_dir()
                .map(|path| path.display().to_string())
                .unwrap_or_else(|error| format!("INVALID: {error:#}"));
            let hint = format!("click row · double-click download · target: {download_dir}");
            let hint_area = Rect {
                y: inner.y + inner.height.saturating_sub(1),
                height: 1,
                ..inner
            };
            f.render_widget(
                Paragraph::new(Span::styled(hint, Style::default().fg(DIM))),
                hint_area,
            );
        }
        Overlay::Links => {
            let links = app.focused_links();
            let area = centered(80, 60, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block =
                popup_block("Links — double-click or 1-9 to open · y copy first · Esc close");
            let inner = block.inner(area);
            f.render_widget(block, area);
            let width = inner.width.saturating_sub(4).max(10) as usize;
            let items: Vec<ListItem> = links
                .iter()
                .take(9)
                .enumerate()
                .map(|(i, url)| {
                    // Wrap long URLs across lines so the whole target is visible.
                    let mut lines = vec![Line::from(vec![
                        Span::styled(
                            format!("{} ", i + 1),
                            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
                        ),
                        Span::styled(host_of(url), Style::default().fg(Color::LightGreen)),
                    ])];
                    for chunk in chunks_of(url, width) {
                        lines.push(Line::styled(format!("  {chunk}"), Style::default().fg(DIM)));
                    }
                    ListItem::new(lines)
                })
                .collect();
            f.render_widget(List::new(items), inner);

            let mut item_y = inner.y;
            let max_y = inner.y.saturating_add(inner.height);
            for (index, url) in links.iter().take(9).enumerate() {
                let height = (1 + chunks_of(url, width).len()) as u16;
                if item_y >= max_y {
                    break;
                }
                let visible_height = height.min(max_y.saturating_sub(item_y));
                register_mouse_region(
                    MouseTarget::LinkOption(index),
                    Rect::new(inner.x, item_y, inner.width, visible_height),
                );
                item_y = item_y.saturating_add(height);
            }
        }
        Overlay::NtfySnooze { sel } => {
            let area = centered(42, 50, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block = popup_block("ntfy snooze — F4");
            let inner = block.inner(area);
            f.render_widget(block, area);

            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([
                    Constraint::Length(1),
                    Constraint::Min((NTFY_SNOOZE_HOURS.len() + 1) as u16),
                    Constraint::Length(1),
                ])
                .split(inner);

            let current = app
                .ntfy_snooze_remaining()
                .map(|remaining| format!("Current: {}", format_snooze_remaining(remaining)))
                .unwrap_or_else(|| "Current: no snooze".to_string());
            f.render_widget(
                Paragraph::new(Span::styled(current, Style::default().fg(Color::Gray))),
                rows[0],
            );

            let mut items: Vec<ListItem> = NTFY_SNOOZE_HOURS
                .iter()
                .map(|hours| {
                    ListItem::new(format!(
                        "{hours} hour{}",
                        if *hours == 1 { "" } else { "s" }
                    ))
                })
                .collect();
            items.push(ListItem::new("Resume now"));
            let item_count = items.len();
            let mut state = ListState::default();
            state.select(Some((*sel).min(NTFY_SNOOZE_HOURS.len())));
            f.render_stateful_widget(
                List::new(items)
                    .highlight_style(
                        Style::default()
                            .fg(Color::Black)
                            .bg(ACCENT)
                            .add_modifier(Modifier::BOLD),
                    )
                    .highlight_symbol("▏"),
                rows[1],
                &mut state,
            );
            register_list_rows(MouseList::NtfyOptions, rows[1], state.offset(), item_count);
            f.render_widget(
                Paragraph::new(Span::styled(
                    "wheel/j/k choose · double-click/Enter set · c/0 resume · Esc cancel",
                    Style::default().fg(DIM),
                )),
                rows[2],
            );
        }
        Overlay::OutOfOffice(view) => {
            let area = centered(82, 74, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);

            let block = popup_block("Out of office · wheel/j/k scroll");
            let inner = block.inner(area);
            let lines: Vec<Line<'static>> = view
                .text()
                .split('\n')
                .map(|line| Line::raw(line.to_string()))
                .collect();
            let (rows, _) = crate::wrap::wrap_all(&lines, inner.width.max(1) as usize);
            let row_count = rows.len().min(u16::MAX as usize) as u16;
            let max = row_count.saturating_sub(inner.height);
            app.out_of_office_max_scroll.set(max);
            let scroll = app.out_of_office_scroll.min(max);

            f.render_widget(block, area);
            f.render_widget(Paragraph::new(rows).scroll((scroll, 0)), inner);
        }
        Overlay::ConfirmOutOfOfficeClear => {
            let area = centered(62, 26, f.area());
            f.render_widget(Clear, area);
            f.render_widget(
                Paragraph::new(
                    "Disable automatic Out of Office replies?\n\nPress y to clear. Any other key cancels.",
                )
                .wrap(Wrap { trim: false })
                .block(popup_block("Clear Out of Office?")),
                area,
            );
        }
        Overlay::OutOfOfficeEdit(editor) => {
            const FORM_HEIGHT: u16 = 17;

            let area = centered(96, 94, f.area());
            f.render_widget(Clear, area);
            let block = popup_block("Set Out of Office · PgUp/PgDn scroll");
            let inner = block.inner(area);
            f.render_widget(block, area);

            if inner.width == 0 || inner.height == 0 {
                return;
            }

            let viewport_h = inner.height;
            let max_scroll = FORM_HEIGHT.saturating_sub(viewport_h);
            let mut scroll = editor.scroll.min(max_scroll);
            let focus_y = editor.focus_row();

            if focus_y < scroll {
                scroll = focus_y;
            } else if focus_y >= scroll.saturating_add(viewport_h) {
                scroll = focus_y
                    .saturating_add(1)
                    .saturating_sub(viewport_h)
                    .min(max_scroll);
            }

            let line_rect = |virtual_y: u16| -> Option<Rect> {
                if virtual_y < scroll || virtual_y >= scroll.saturating_add(viewport_h) {
                    None
                } else {
                    Some(Rect::new(
                        inner.x,
                        inner.y + virtual_y - scroll,
                        inner.width,
                        1,
                    ))
                }
            };

            let render_segment = |f: &mut Frame,
                                  area: Rect,
                                  input: &crate::editor::TextInput,
                                  focused: bool,
                                  digits: usize| {
                let text = input.text();
                let shown = format!(" {:width$} ", text, width = digits);
                let style = if focused {
                    Style::default()
                        .fg(Color::Black)
                        .bg(ACCENT)
                        .add_modifier(Modifier::BOLD)
                } else {
                    Style::default().bg(Color::DarkGray)
                };
                f.render_widget(Paragraph::new(shown).style(style), area);

                if focused {
                    let col = area
                        .x
                        .saturating_add(1)
                        .saturating_add(input.cursor().min(digits) as u16)
                        .min(area.x + area.width.saturating_sub(1));
                    f.set_cursor_position((col, area.y));
                }
            };

            if let Some(row) = line_rect(0) {
                f.render_widget(
                    Paragraph::new(format!("Time zone: {} · DST-aware", editor.local_zone))
                        .style(Style::default().fg(DIM)),
                    row,
                );
            }

            if let Some(row) = line_rect(1) {
                let zone_note = editor
                    .mailbox_zone
                    .as_deref()
                    .filter(|zone| *zone != editor.local_zone)
                    .map(|zone| format!("Mailbox zone: {zone}"))
                    .unwrap_or_default();
                f.render_widget(
                    Paragraph::new(zone_note).style(Style::default().fg(DIM)),
                    row,
                );
            }

            let render_date = |f: &mut Frame,
                               row: Rect,
                               label: &str,
                               year: &crate::editor::TextInput,
                               month: &crate::editor::TextInput,
                               day: &crate::editor::TextInput,
                               field: usize,
                               year_field: usize,
                               month_field: usize,
                               day_field: usize| {
                let cols = Layout::default()
                    .direction(Direction::Horizontal)
                    .constraints([
                        Constraint::Length(12),
                        Constraint::Length(6),
                        Constraint::Length(1),
                        Constraint::Length(4),
                        Constraint::Length(1),
                        Constraint::Length(4),
                        Constraint::Min(0),
                    ])
                    .split(row);
                f.render_widget(Paragraph::new(label), cols[0]);
                render_segment(f, cols[1], year, field == year_field, 4);
                f.render_widget(Paragraph::new("-"), cols[2]);
                render_segment(f, cols[3], month, field == month_field, 2);
                f.render_widget(Paragraph::new("-"), cols[4]);
                render_segment(f, cols[5], day, field == day_field, 2);
            };

            let render_time = |f: &mut Frame,
                               row: Rect,
                               label: &str,
                               hour: &crate::editor::TextInput,
                               minute: &crate::editor::TextInput,
                               detail: String,
                               field: usize,
                               hour_field: usize,
                               minute_field: usize| {
                let cols = Layout::default()
                    .direction(Direction::Horizontal)
                    .constraints([
                        Constraint::Length(12),
                        Constraint::Length(4),
                        Constraint::Length(1),
                        Constraint::Length(4),
                        Constraint::Length(2),
                        Constraint::Min(0),
                    ])
                    .split(row);
                f.render_widget(Paragraph::new(label), cols[0]);
                render_segment(f, cols[1], hour, field == hour_field, 2);
                f.render_widget(Paragraph::new(":"), cols[2]);
                render_segment(f, cols[3], minute, field == minute_field, 2);
                f.render_widget(Paragraph::new("  "), cols[4]);
                f.render_widget(
                    Paragraph::new(detail).style(Style::default().fg(DIM)),
                    cols[5],
                );
            };

            if let Some(row) = line_rect(2) {
                render_date(
                    f,
                    row,
                    "Start date:",
                    &editor.start_year,
                    &editor.start_month,
                    &editor.start_day,
                    editor.field,
                    crate::out_of_office::START_YEAR,
                    crate::out_of_office::START_MONTH,
                    crate::out_of_office::START_DAY,
                );
            }

            if let Some(row) = line_rect(3) {
                render_time(
                    f,
                    row,
                    "Start time:",
                    &editor.start_hour,
                    &editor.start_minute,
                    editor.start_detail(),
                    editor.field,
                    crate::out_of_office::START_HOUR,
                    crate::out_of_office::START_MINUTE,
                );
            }

            if let Some(row) = line_rect(4) {
                render_date(
                    f,
                    row,
                    "End date:",
                    &editor.end_year,
                    &editor.end_month,
                    &editor.end_day,
                    editor.field,
                    crate::out_of_office::END_YEAR,
                    crate::out_of_office::END_MONTH,
                    crate::out_of_office::END_DAY,
                );
            }

            if let Some(row) = line_rect(5) {
                render_time(
                    f,
                    row,
                    "End time:",
                    &editor.end_hour,
                    &editor.end_minute,
                    editor.end_detail(),
                    editor.field,
                    crate::out_of_office::END_HOUR,
                    crate::out_of_office::END_MINUTE,
                );
            }

            if let Some(row) = line_rect(6) {
                let audience_style = if editor.is_audience_field() {
                    Style::default()
                        .fg(Color::Black)
                        .bg(ACCENT)
                        .add_modifier(Modifier::BOLD)
                } else {
                    Style::default().bg(Color::DarkGray)
                };
                f.render_widget(
                    Paragraph::new(format!(" Audience: {} ", editor.audience.label()))
                        .style(audience_style),
                    row,
                );
            }

            if let Some(row) = line_rect(7) {
                let validation = editor
                    .validation_error
                    .as_deref()
                    .map(|error| format!("Validation: {error}"))
                    .unwrap_or_default();
                f.render_widget(
                    Paragraph::new(validation).style(Style::default().fg(Color::Red)),
                    row,
                );
            }

            if let Some(row) = line_rect(8) {
                let mut schedule_note = String::new();
                if editor.dst_transition() {
                    schedule_note.push_str("DST transition occurs inside this interval. ");
                }
                if let Some(stored_zone) = editor.stored_zone.as_deref() {
                    if stored_zone != "UTC" && stored_zone != editor.local_zone {
                        schedule_note.push_str(&format!(
                            "Existing schedule used {stored_zone}; saving uses the configured local zone."
                        ));
                    }
                }
                f.render_widget(
                    Paragraph::new(schedule_note).style(Style::default().fg(Color::Yellow)),
                    row,
                );
            }

            if let Some(row) = line_rect(9) {
                let label_style = if editor.is_message_field() {
                    Style::default().fg(ACCENT).add_modifier(Modifier::BOLD)
                } else {
                    Style::default().fg(DIM)
                };
                f.render_widget(
                    Paragraph::new(format!(
                        "Message{}:",
                        if app.session.config.teams_markdown {
                            " · Markdown enabled"
                        } else {
                            " · plain text"
                        }
                    ))
                    .style(label_style),
                    row,
                );
            }

            let message_start = 10u16;
            let message_end = 15u16;
            let visible_start = message_start.max(scroll);
            let visible_end = message_end.min(scroll.saturating_add(viewport_h));
            if visible_start < visible_end {
                let message_area = Rect::new(
                    inner.x,
                    inner.y + visible_start - scroll,
                    inner.width,
                    visible_end - visible_start,
                );

                let message_bg = if editor.is_message_field() {
                    Style::default().bg(Color::DarkGray)
                } else {
                    Style::default()
                };
                f.render_widget(Block::default().style(message_bg), message_area);

                if let Some((x, y)) =
                    render_text_area(f, message_area, &editor.message, editor.is_message_field())
                {
                    f.set_cursor_position((x, y));
                }
            }

            if let Some(row) = line_rect(15) {
                let scroll_note = if max_scroll > 0 {
                    format!("Scroll: {scroll}/{max_scroll} · PgUp/PgDn")
                } else {
                    "Tab validates/next · Shift+Tab previous · ←/→ changes Audience".to_string()
                };
                f.render_widget(
                    Paragraph::new(scroll_note).style(Style::default().fg(DIM)),
                    row,
                );
            }

            if let Some(row) = line_rect(16) {
                f.render_widget(
                    Paragraph::new(
                        "Enter save · Shift+Enter newline · Ctrl+J fallback · Esc cancel",
                    )
                    .style(Style::default().fg(DIM)),
                    row,
                );
            }
        }
        Overlay::Presence => {
            let area = centered(64, 82, f.area());
            register_overlay_region(area);
            f.render_widget(Clear, area);
            let block = popup_block("Set presence");
            let inner = block.inner(area);
            f.render_widget(block, area);

            let current = app
                .my_presence
                .as_ref()
                .and_then(|p| p.availability.as_deref())
                .unwrap_or("unknown");
            let status_message = app
                .my_presence
                .as_ref()
                .and_then(m365_core::models::Presence::status_message_text)
                .map(|message| truncate(message, 48))
                .unwrap_or_else(|| "(none)".to_string());

            let picker_count = crate::app::PRESENCE_PICKER_LEN;
            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([
                    Constraint::Length(3),
                    Constraint::Length(picker_count as u16),
                    Constraint::Min(1),
                ])
                .split(inner);

            f.render_widget(
                Paragraph::new(format!(
                    "Current: {current}
Status message: {status_message}
"
                )),
                rows[0],
            );

            let mut items: Vec<ListItem> = crate::app::PRESENCE_OPTIONS
                .iter()
                .enumerate()
                .map(|(i, opt)| {
                    let label = if i == 0
                        && app.session.config.presence_primary
                        && app.presence_calendar_override.is_none()
                    {
                        "Available (automatic)"
                    } else {
                        opt.label
                    };
                    ListItem::new(format!("{}  {label}", i + 1))
                })
                .collect();
            let override_label = match app.presence_calendar_override.as_ref() {
                Some(state) => {
                    let until = state.until.with_timezone(&chrono::Local).format("%H:%M");
                    format!(
                        "[x] Override until {until} · {}",
                        truncate(&state.subject, 28)
                    )
                }
                None => "[ ] Override (until current event ends)".to_string(),
            };
            items.push(ListItem::new(override_label));

            let mut state = ListState::default();
            state.select(Some(app.presence_sel.min(picker_count.saturating_sub(1))));
            f.render_stateful_widget(
                List::new(items)
                    .highlight_style(
                        Style::default()
                            .fg(Color::Black)
                            .bg(ACCENT)
                            .add_modifier(Modifier::BOLD),
                    )
                    .highlight_symbol("▏"),
                rows[1],
                &mut state,
            );
            register_list_rows(
                MouseList::PresenceOptions,
                rows[1],
                state.offset(),
                picker_count,
            );

            let mut actions = String::from(
                "
o  Toggle calendar override
m  Set/edit status message
c  Clear status message
a  Automatic (clear manual presence)
Esc cancel",
            );
            if !app.session.config.can_write_presence() {
                actions.push_str(
                    "

read-only: set M365_PRESENCE_WRITE=1 and grant
Presence.ReadWrite to enable changing status",
                );
            }
            f.render_widget(Paragraph::new(actions).wrap(Wrap { trim: false }), rows[2]);
        }
        Overlay::PresenceMessage(input) => {
            let area = centered(72, 28, f.area());
            f.render_widget(Clear, area);
            let block = popup_block("Set Teams status message");
            let inner = block.inner(area);
            f.render_widget(block, area);

            let rows = Layout::default()
                .direction(Direction::Vertical)
                .constraints([
                    Constraint::Length(2),
                    Constraint::Length(1),
                    Constraint::Min(1),
                ])
                .split(inner);

            f.render_widget(
                Paragraph::new("Text shown as your Teams presence status message.\nNo expiry is set; use c in the presence menu to clear it."),
                rows[0],
            );

            if let Some((x, y)) = render_line_field(f, rows[1], "> ", input, true) {
                f.set_cursor_position((x, y));
            }

            f.render_widget(
                Paragraph::new(Span::styled(
                    "Enter set · ←/→ move · Ctrl+←/→ word · Ctrl+W/U/K delete · Esc cancel",
                    Style::default().fg(DIM),
                )),
                rows[2],
            );
        }
    }
}

/// Render a wrapped, vertically-scrolling text area. Returns the on-screen
/// cursor position when focused. Shared by the compose body and the Teams
/// composer so both wrap and scroll identically.
fn render_text_area(
    f: &mut Frame,
    area: Rect,
    input: &crate::editor::TextInput,
    focused: bool,
) -> Option<(u16, u16)> {
    let width = area.width.max(1) as usize;
    let height = area.height.max(1) as usize;
    let wrapped = input.wrap(width);
    let (crow, ccol) = input.cursor_position(width);
    // Keep the cursor row on screen.
    let scroll = crow.saturating_sub(height.saturating_sub(1));
    let visible: Vec<Line> = wrapped
        .iter()
        .skip(scroll)
        .take(height)
        .map(|r| Line::raw(r.text.clone()))
        .collect();
    f.render_widget(Paragraph::new(visible), area);
    focused.then(|| {
        (
            area.x + ccol.min(width.saturating_sub(1)) as u16,
            area.y + (crow - scroll) as u16,
        )
    })
}

/// Render one single-line field, scrolling horizontally to keep the cursor in
/// view. Returns the on-screen cursor column when this field is focused.
fn render_line_field(
    f: &mut Frame,
    area: Rect,
    label: &str,
    input: &crate::editor::TextInput,
    focused: bool,
) -> Option<(u16, u16)> {
    let style = if focused {
        Style::default().fg(ACCENT).add_modifier(Modifier::BOLD)
    } else {
        Style::default()
    };
    let label_w = label.chars().count() as u16;
    let avail = area.width.saturating_sub(label_w).max(1) as usize;
    let text = input.text();
    let chars: Vec<char> = text.chars().collect();
    // Scroll so the cursor stays visible in a long recipient list.
    let offset = input.cursor().saturating_sub(avail.saturating_sub(1));
    let shown: String = chars.iter().skip(offset).take(avail).collect();

    f.render_widget(Paragraph::new(format!("{label}{shown}")).style(style), area);

    focused.then(|| {
        let col = area.x + label_w + (input.cursor() - offset) as u16;
        (col.min(area.x + area.width.saturating_sub(1)), area.y)
    })
}

fn render_compose(f: &mut Frame, c: &Compose, app: &App) {
    let area = centered(70, 70, f.area());
    f.render_widget(Clear, area);
    let block = popup_block(c.kind.title());
    let inner = block.inner(area);
    f.render_widget(block, area);

    let fields = c.kind.fields();
    let show_to = fields.contains(&0);
    let show_subject = fields.contains(&1);

    // header rows (To/Subject) + "Body:" label + body + attach + staged + hint
    let staged = c.attachments.len() as u16;
    let mut constraints = Vec::new();
    if show_to {
        constraints.push(Constraint::Length(1));
    }
    if show_subject {
        constraints.push(Constraint::Length(1));
    }
    constraints.push(Constraint::Length(1)); // Body: label
    constraints.push(Constraint::Min(0)); // body
    constraints.push(Constraint::Length(1)); // Attach: input
    constraints.push(Constraint::Length(staged.min(4))); // staged files
    constraints.push(Constraint::Length(1)); // hint
    let rows = Layout::default()
        .direction(Direction::Vertical)
        .constraints(constraints)
        .split(inner);

    let mut cursor: Option<(u16, u16)> = None;
    let mut i = 0;
    if show_to {
        cursor = render_line_field(f, rows[i], "To:      ", &c.to, c.field == 0).or(cursor);
        i += 1;
    }
    if show_subject {
        cursor = render_line_field(f, rows[i], "Subject: ", &c.subject, c.field == 1).or(cursor);
        i += 1;
    }

    let body_style = if c.field == 2 {
        Style::default().fg(ACCENT).add_modifier(Modifier::BOLD)
    } else {
        Style::default()
    };
    f.render_widget(Paragraph::new("Body:").style(body_style), rows[i]);
    i += 1;

    let body_area = rows[i];
    // Tell the key handler what width Up/Down should move by.
    app.text_width_hint.set(body_area.width.max(1) as usize);
    cursor = render_text_area(f, body_area, &c.body, c.field == 2).or(cursor);
    i += 1;

    // Attach: type a path, Enter stages it.
    cursor = render_line_field(f, rows[i], "Attach:  ", &c.attach, c.field == 3).or(cursor);
    i += 1;

    // Staged files (most recent last), capped to the rows we reserved.
    let staged_area = rows[i];
    if staged_area.height > 0 {
        let shown = staged_area.height as usize;
        let skip = c.attachments.len().saturating_sub(shown);
        let lines: Vec<Line> = c
            .attachments
            .iter()
            .skip(skip)
            .map(|(path, size)| {
                Line::from(vec![
                    Span::styled("  📎 ", Style::default().fg(Color::LightBlue)),
                    Span::raw(
                        path.file_name()
                            .map(|n| n.to_string_lossy().to_string())
                            .unwrap_or_default(),
                    ),
                    Span::styled(format!("  {}", human_size(*size)), Style::default().fg(DIM)),
                ])
            })
            .collect();
        f.render_widget(Paragraph::new(lines), staged_area);
    }
    i += 1;

    let hint = if c.field == 3 {
        "Enter attach file · Ctrl+X remove last · Tab field · Ctrl+S send · Esc cancel"
    } else {
        "Tab field · ←→ move · Ctrl+←→ word · Ctrl+W/U/K delete · Ctrl+S send · Esc cancel"
    };
    f.render_widget(
        Paragraph::new(Span::styled(hint, Style::default().fg(DIM))),
        rows[i],
    );

    if let Some((x, y)) = cursor {
        f.set_cursor_position((x, y));
    }
}

// ---------------------------------------------------------------------------
// helpers
// ---------------------------------------------------------------------------

fn human_size(bytes: u64) -> String {
    if bytes >= 1024 * 1024 {
        format!("{:.1} MB", bytes as f64 / (1024.0 * 1024.0))
    } else if bytes >= 1024 {
        format!("{:.0} KB", bytes as f64 / 1024.0)
    } else {
        format!("{bytes} B")
    }
}

/// The host part of a URL, for a readable link label.
fn host_of(url: &str) -> String {
    url.split("://")
        .nth(1)
        .and_then(|rest| rest.split('/').next())
        .unwrap_or(url)
        .to_string()
}

/// Split a long string into fixed-width chunks so it can be shown in full.
fn chunks_of(s: &str, width: usize) -> Vec<String> {
    let chars: Vec<char> = s.chars().collect();
    chars
        .chunks(width.max(1))
        .map(|c| c.iter().collect())
        .collect()
}

/// Parse a Graph UTC timestamp into the local timezone.
fn local_time(ts: Option<&str>) -> Option<chrono::DateTime<chrono::Local>> {
    chrono::DateTime::parse_from_rfc3339(ts?)
        .ok()
        .map(|t| t.with_timezone(&chrono::Local))
}

/// `Today` / `Yesterday` / `Mon 21 Jul` (with the year for other years).
fn day_label(day: chrono::NaiveDate) -> String {
    use chrono::Datelike;
    let today = chrono::Local::now().date_naive();
    if day == today {
        "Today".to_string()
    } else if Some(day) == today.pred_opt() {
        "Yesterday".to_string()
    } else if day.year() == today.year() {
        day.format("%a %-d %b").to_string()
    } else {
        day.format("%a %-d %b %Y").to_string()
    }
}

/// Whether a Teams message is allowed to establish a Today/Yesterday/date
/// context. Deleted messages can still render their tombstone row, but a day
/// containing no live messages must not leave an orphan separator.
fn message_has_day_context(message: &m365_core::models::ChatMessage) -> bool {
    message.deleted_date_time.is_none()
}

/// Day label for the message currently at the top of the visible area — the
/// content of the pinned header. Hidden messages still have entries in `starts`
/// so message indices remain aligned with `app.teams.messages`; they must not be
/// allowed to keep a stale day marker on screen.
fn sticky_day_label(app: &App, starts: &[usize], scroll: u16) -> Option<String> {
    let idx = topmost_visible_message_index(starts, scroll, |idx| {
        app.teams.messages.get(idx).is_some_and(|message| {
            message_has_day_context(message) && app.teams_message_visible(message)
        })
    })?;
    let when = local_time(app.teams.messages.get(idx)?.created_date_time.as_deref())?;
    Some(day_label(when.date_naive()))
}

/// Index of the rendered message occupying the top of the visible area.
///
/// `conversation_lines()` keeps one `starts` entry per raw message so selection
/// indices stay aligned. Filtered messages can therefore share a start offset
/// with a visible neighbour; `visible` prevents such an entry from becoming the
/// source of the sticky day header.
fn topmost_visible_message_index(
    starts: &[usize],
    scroll: u16,
    mut visible: impl FnMut(usize) -> bool,
) -> Option<usize> {
    starts
        .iter()
        .enumerate()
        .rev()
        .find_map(|(idx, &start)| (start <= scroll as usize && visible(idx)).then_some(idx))
}

fn day_separator(label: &str) -> Line<'static> {
    Line::from(vec![
        Span::styled("── ", Style::default().fg(DIM)),
        Span::styled(
            label.to_string(),
            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
        ),
        Span::styled(" ".to_string() + &"─".repeat(40), Style::default().fg(DIM)),
    ])
}

fn compact_presence_label(availability: Option<&str>) -> &'static str {
    match availability.unwrap_or("") {
        "Available" | "AvailableIdle" => "Avail",
        "Busy" | "BusyIdle" => "Busy ",
        "DoNotDisturb" => "DND  ",
        "Away" => "Away ",
        "BeRightBack" => "BRB  ",
        "Offline" => "Off  ",
        _ => "…    ",
    }
}

/// Tab-bar presence uses a fixed compact 7-column slot: dot, space, 5-char label.
fn presence_indicator(app: &App) -> (&'static str, &'static str) {
    let avail = app
        .my_presence
        .as_ref()
        .and_then(|p| p.availability.as_deref());
    ("●", compact_presence_label(avail))
}

fn presence_style(app: &App) -> Style {
    let color = match app
        .my_presence
        .as_ref()
        .and_then(|p| p.availability.as_deref())
        .unwrap_or("")
    {
        "Available" | "AvailableIdle" => Color::Green,
        "Busy" | "BusyIdle" | "DoNotDisturb" => Color::Red,
        "Away" | "BeRightBack" => Color::Yellow,
        _ => DIM,
    };
    Style::default().fg(color)
}

fn selectable_list<'a>(items: Vec<ListItem<'a>>, title: &'a str, focused: bool) -> List<'a> {
    List::new(items)
        .block(panel_block(title, focused))
        .highlight_style(
            Style::default()
                .fg(Color::Black)
                .bg(if focused { ACCENT } else { Color::Gray })
                .add_modifier(Modifier::BOLD),
        )
        .highlight_symbol("▏")
}

fn panel_block(title: &str, focused: bool) -> Block<'_> {
    let color = if focused { ACCENT } else { DIM };
    Block::default()
        .borders(Borders::ALL)
        .border_style(Style::default().fg(color))
        .title(Span::styled(
            format!(" {title} "),
            Style::default().fg(color).add_modifier(Modifier::BOLD),
        ))
}

fn popup_block(title: &str) -> Block<'_> {
    Block::default()
        .borders(Borders::ALL)
        .border_style(Style::default().fg(ACCENT))
        .title(Span::styled(
            format!(" {title} "),
            Style::default().fg(ACCENT).add_modifier(Modifier::BOLD),
        ))
}

fn kv<'a>(k: &'a str, v: &str) -> Line<'a> {
    Line::from(vec![
        Span::styled(format!("{k}: "), Style::default().fg(DIM)),
        Span::raw(v.to_string()),
    ])
}

fn truncate(s: &str, max: usize) -> String {
    if s.chars().count() <= max {
        s.to_string()
    } else {
        let mut out: String = s.chars().take(max.saturating_sub(1)).collect();
        out.push('…');
        out
    }
}

fn centered(pct_x: u16, pct_y: u16, area: Rect) -> Rect {
    let v = Layout::default()
        .direction(Direction::Vertical)
        .constraints([
            Constraint::Percentage((100 - pct_y) / 2),
            Constraint::Percentage(pct_y),
            Constraint::Percentage((100 - pct_y) / 2),
        ])
        .split(area);
    Layout::default()
        .direction(Direction::Horizontal)
        .constraints([
            Constraint::Percentage((100 - pct_x) / 2),
            Constraint::Percentage(pct_x),
            Constraint::Percentage((100 - pct_x) / 2),
        ])
        .split(v[1])[1]
}

#[cfg(test)]
mod tests {

    #[test]
    fn mouse_regions_follow_rendered_rectangles() {
        use super::{
            mouse_target_at, overlay_contains, register_list_rows, register_mouse_region,
            register_overlay_region, register_tab_regions, reset_mouse_regions, MouseList,
            MouseTarget,
        };
        use crate::app::Screen;
        use ratatui::layout::Rect;

        reset_mouse_regions();
        register_tab_regions(Rect::new(5, 3, 80, 1));
        register_mouse_region(MouseTarget::OutlookFolders, Rect::new(2, 5, 16, 12));
        register_mouse_region(MouseTarget::OutlookMessages, Rect::new(20, 5, 30, 12));
        register_mouse_region(MouseTarget::TeamsList, Rect::new(2, 20, 16, 10));
        register_mouse_region(MouseTarget::TeamsComposer, Rect::new(20, 20, 40, 4));
        register_mouse_region(MouseTarget::PresenceIndicator, Rect::new(60, 3, 8, 1));
        register_mouse_region(MouseTarget::PollIndicator, Rect::new(69, 3, 12, 1));
        register_mouse_region(MouseTarget::NtfyIndicator, Rect::new(82, 3, 7, 1));
        register_list_rows(MouseList::PresenceOptions, Rect::new(30, 30, 20, 6), 0, 6);
        register_list_rows(MouseList::NtfyOptions, Rect::new(55, 30, 20, 7), 0, 7);
        register_overlay_region(Rect::new(30, 10, 20, 8));

        assert_eq!(overlay_contains(35, 12), Some(true));
        assert_eq!(overlay_contains(10, 12), Some(false));
        assert!(matches!(
            mouse_target_at(5, 3),
            Some(MouseTarget::Screen(Screen::Outlook))
        ));
        assert!(matches!(
            mouse_target_at(23, 3),
            Some(MouseTarget::Screen(Screen::Teams))
        ));
        assert!(matches!(
            mouse_target_at(39, 3),
            Some(MouseTarget::Screen(Screen::Calendar))
        ));
        assert!(matches!(
            mouse_target_at(10, 8),
            Some(MouseTarget::OutlookFolders)
        ));
        assert!(matches!(
            mouse_target_at(25, 8),
            Some(MouseTarget::OutlookMessages)
        ));
        assert!(matches!(
            mouse_target_at(10, 22),
            Some(MouseTarget::TeamsList)
        ));
        assert!(matches!(
            mouse_target_at(25, 22),
            Some(MouseTarget::TeamsComposer)
        ));
        assert!(matches!(
            mouse_target_at(61, 3),
            Some(MouseTarget::PresenceIndicator)
        ));
        assert!(matches!(
            mouse_target_at(70, 3),
            Some(MouseTarget::PollIndicator)
        ));
        assert!(matches!(
            mouse_target_at(83, 3),
            Some(MouseTarget::NtfyIndicator)
        ));
        assert!(matches!(
            mouse_target_at(30, 30),
            Some(MouseTarget::PresenceOption(0))
        ));
        assert!(matches!(
            mouse_target_at(30, 35),
            Some(MouseTarget::PresenceOption(5))
        ));
        assert!(matches!(
            mouse_target_at(55, 36),
            Some(MouseTarget::NtfyOption(6))
        ));
        assert!(mouse_target_at(0, 0).is_none());
    }

    use super::{contact_presence_marker, day_label, local_time, presence_out_of_office_message};
    use ratatui::style::Color;

    #[test]
    fn list_rows_map_visible_mouse_rows_to_model_indices() {
        use super::ListRows;
        use ratatui::layout::Rect;

        let rows = ListRows {
            area: Rect::new(20, 5, 30, 3),
            offset: 7,
            len: 20,
        };

        assert_eq!(rows.index_at(20, 5), Some(7));
        assert_eq!(rows.index_at(35, 6), Some(8));
        assert_eq!(rows.index_at(49, 7), Some(9));
        assert_eq!(rows.index_at(50, 7), None);
        assert_eq!(rows.index_at(20, 8), None);

        let clipped = ListRows {
            area: Rect::new(2, 10, 20, 5),
            offset: 18,
            len: 20,
        };
        assert_eq!(clipped.index_at(2, 10), Some(18));
        assert_eq!(clipped.index_at(2, 11), Some(19));
        assert_eq!(clipped.index_at(2, 12), None);
    }

    #[test]
    fn teams_ooo_banner_follows_preview_selection() {
        use super::teams_ooo_chat_id;

        assert_eq!(teams_ooo_chat_id(None, Some("preview")), Some("preview"));
        assert_eq!(
            teams_ooo_chat_id(Some("open"), Some("preview")),
            Some("open")
        );
        assert_eq!(teams_ooo_chat_id(Some("open"), None), Some("open"));
        assert_eq!(teams_ooo_chat_id(None, None), None);
    }

    #[test]
    fn contact_presence_marker_matches_teams_status_colors() {
        use m365_core::models::Presence;

        fn presence(availability: &str, activity: &str) -> Presence {
            Presence {
                id: None,
                availability: Some(availability.to_string()),
                activity: Some(activity.to_string()),
                out_of_office_settings: None,
                status_message: None,
            }
        }

        assert_eq!(
            contact_presence_marker(Some(&presence("Available", "Available"))),
            ("●", Color::LightGreen)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("Busy", "Busy"))),
            ("●", Color::Red)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("Busy", "InAMeeting"))),
            ("●", Color::Red)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("Busy", "InACall"))),
            ("●", Color::Red)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("DoNotDisturb", "DoNotDisturb"))),
            ("×", Color::Red)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("Away", "Away"))),
            ("◐", Color::Yellow)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("BeRightBack", "BeRightBack"))),
            ("◐", Color::Yellow)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("Offline", "Offline"))),
            ("○", Color::DarkGray)
        );
        assert_eq!(
            contact_presence_marker(Some(&presence("OutOfOffice", "OutOfOffice"))),
            ("◒", Color::LightMagenta)
        );
    }

    #[test]
    fn contact_presence_marker_keeps_ooo_when_contact_is_offline() {
        let presence: m365_core::models::Presence = serde_json::from_value(serde_json::json!({
            "availability": "Offline",
            "activity": "Offline",
            "outOfOfficeSettings": {
                "isOutOfOffice": true,
                "message": "Back tomorrow"
            }
        }))
        .unwrap();

        assert_eq!(
            contact_presence_marker(Some(&presence)),
            ("◒", Color::LightMagenta)
        );
    }

    #[test]
    fn out_of_office_message_comes_from_presence_settings() {
        let active: m365_core::models::Presence = serde_json::from_value(serde_json::json!({
            "availability": "Available",
            "activity": "OutOfOffice",
            "outOfOfficeSettings": {
                "isOutOfOffice": true,
                "message": "<p>Back on Monday</p>"
            }
        }))
        .unwrap();
        let inactive: m365_core::models::Presence = serde_json::from_value(serde_json::json!({
            "availability": "Available",
            "activity": "Available",
            "outOfOfficeSettings": {
                "isOutOfOffice": false,
                "message": "This must stay hidden"
            }
        }))
        .unwrap();

        assert_eq!(
            presence_out_of_office_message(&active).as_deref(),
            Some("Back on Monday")
        );
        assert_eq!(presence_out_of_office_message(&inactive), None);
    }

    #[test]
    fn labels_relative_days() {
        let today = chrono::Local::now().date_naive();
        assert_eq!(day_label(today), "Today");
        assert_eq!(day_label(today.pred_opt().unwrap()), "Yesterday");
        // An older date renders as a weekday/day/month, not "Today".
        let old = chrono::NaiveDate::from_ymd_opt(2024, 3, 5).unwrap();
        let label = day_label(old);
        assert!(label.contains("Mar"), "unexpected label: {label}");
        assert!(label.contains("2024"), "past years show the year: {label}");
        assert!(!label.contains('-'), "no literal padding modifier: {label}");
    }

    #[test]
    fn deleted_message_does_not_anchor_day_marker() {
        let live: m365_core::models::ChatMessage = serde_json::from_value(serde_json::json!({
            "id": "live",
            "createdDateTime": "2026-09-29T10:00:00Z",
            "body": { "contentType": "text", "content": "hello" }
        }))
        .unwrap();
        let deleted: m365_core::models::ChatMessage = serde_json::from_value(serde_json::json!({
            "id": "deleted",
            "createdDateTime": "2026-09-29T10:00:00Z",
            "deletedDateTime": "2026-09-30T07:00:00Z",
            "body": { "contentType": "text", "content": "" }
        }))
        .unwrap();

        assert!(super::message_has_day_context(&live));
        assert!(!super::message_has_day_context(&deleted));
    }

    #[test]
    fn sticky_header_tracks_topmost_visible_message() {
        use super::topmost_visible_message_index;

        // Three rendered messages beginning at rows 0, 5 and 12.
        let starts = [0usize, 5, 12];
        assert_eq!(topmost_visible_message_index(&starts, 0, |_| true), Some(0));
        assert_eq!(topmost_visible_message_index(&starts, 4, |_| true), Some(0));
        assert_eq!(topmost_visible_message_index(&starts, 5, |_| true), Some(1));
        assert_eq!(
            topmost_visible_message_index(&starts, 11, |_| true),
            Some(1)
        );
        assert_eq!(
            topmost_visible_message_index(&starts, 12, |_| true),
            Some(2)
        );
        assert_eq!(
            topmost_visible_message_index(&starts, 99, |_| true),
            Some(2)
        );

        // A filtered slot may share the same row with the next rendered
        // message. It must never supply the pinned date.
        let starts = [0usize, 0, 7];
        let visible = [false, true, true];
        assert_eq!(
            topmost_visible_message_index(&starts, 0, |idx| visible[idx]),
            Some(1)
        );

        // If no message represented by the row map is visible, there is no
        // sticky day marker at all.
        let hidden = [false, false, false];
        assert_eq!(
            topmost_visible_message_index(&starts, 99, |idx| hidden[idx]),
            None
        );
        assert_eq!(topmost_visible_message_index(&[], 7, |_| true), None);
    }

    #[test]
    fn groups_consecutive_messages_from_one_sender() {
        use super::continues_run;
        let at = |h, m| {
            Some(
                chrono::NaiveDate::from_ymd_opt(2026, 8, 3)
                    .unwrap()
                    .and_hms_opt(h, m, 0)
                    .unwrap()
                    .and_local_timezone(chrono::Local)
                    .unwrap(),
            )
        };

        // Same person, a minute apart: one header covers both.
        assert!(continues_run("Jaime", at(16, 30), "Jaime", at(16, 29)));
        // Different people never group.
        assert!(!continues_run("Jaime", at(16, 30), "António", at(16, 29)));
        // A long pause earns a fresh header even for the same person.
        assert!(!continues_run("Jaime", at(16, 30), "Jaime", at(15, 00)));
        // Gap is symmetric — the list runs newest-first.
        assert!(!continues_run("Jaime", at(15, 00), "Jaime", at(16, 30)));
        // Missing timestamps fall back to the author check alone.
        assert!(continues_run("Jaime", None, "Jaime", at(16, 30)));
    }

    #[test]
    fn body_lines_align_under_the_timestamp_gutter() {
        use super::TIME_WIDTH;
        // Every message opens with `marker + HH:MM + space`; wrapped body lines
        // are indented by exactly that, so text stays in one column whether or
        // not the message is grouped.
        for marker in ["▶ ", "  ", ""] {
            let lead = marker.chars().count() + TIME_WIDTH + 1;
            let gutter = " ".repeat(lead);
            assert_eq!(gutter.chars().count(), lead, "marker {marker:?}");
        }
    }

    #[test]
    fn parses_graph_timestamps_to_local() {
        assert!(local_time(Some("2026-07-27T14:30:00Z")).is_some());
        assert!(local_time(Some("2026-07-27T14:30:00.123Z")).is_some());
        assert!(local_time(Some("not a date")).is_none());
        assert!(local_time(None).is_none());
    }
}

#[cfg(test)]
mod ntfy_status_tests {
    use super::{compact_presence_label, format_snooze_remaining, poll_indicator};

    #[test]
    fn poll_indicator_keeps_normal_bar_then_reports_late_and_stale() {
        assert_eq!(
            poll_indicator(std::time::Duration::from_secs(18)).0,
            "[█████████░]"
        );
        assert_eq!(
            poll_indicator(std::time::Duration::from_secs(22)).0,
            "[███+2s████]"
        );
        assert_eq!(
            poll_indicator(std::time::Duration::from_secs(120)).0,
            "[██STALE███]"
        );
    }

    #[test]
    fn snooze_status_is_compact() {
        assert_eq!(
            format_snooze_remaining(std::time::Duration::from_secs(47 * 60)),
            "N:47m"
        );
        assert_eq!(
            format_snooze_remaining(std::time::Duration::from_secs(97 * 60)),
            "N:1h37"
        );
    }

    #[test]
    fn presence_labels_have_fixed_compact_width() {
        for (availability, expected) in [
            (Some("Available"), "Avail"),
            (Some("Busy"), "Busy "),
            (Some("DoNotDisturb"), "DND  "),
            (Some("Away"), "Away "),
            (Some("BeRightBack"), "BRB  "),
            (Some("Offline"), "Off  "),
            (None, "…    "),
        ] {
            let label = compact_presence_label(availability);
            assert_eq!(label, expected);
            assert_eq!(label.chars().count(), 5);
        }
    }
}

#[cfg(test)]
mod calendar_meeting_indicator_tests {
    use super::{calendar_has_join_url, calendar_plain_line, calendar_response_marker};
    use m365_core::models::Event;
    use serde_json::json;

    #[test]
    fn rsvp_and_join_indicators_are_independent() {
        for (response, marker) in [
            ("accepted", "A"),
            ("tentativelyAccepted", "T"),
            ("declined", "D"),
            ("notResponded", "?"),
            ("organizer", "O"),
        ] {
            for online in [false, true] {
                for (url, has_join) in [
                    (None, false),
                    (Some(""), false),
                    (Some("   "), false),
                    (Some("https://example.com/meeting"), true),
                ] {
                    let event: Event = serde_json::from_value(json!({
                        "id": "test",
                        "subject": "Example",
                        "responseStatus": {"response": response},
                        "isOnlineMeeting": online,
                        "onlineMeeting": {"joinUrl": url}
                    }))
                    .unwrap();
                    assert_eq!(calendar_response_marker(&event).0, marker);
                    assert_eq!(calendar_has_join_url(&event), has_join);
                    let join = if has_join { "M" } else { " " };
                    let line = calendar_plain_line(&event, true);
                    assert!(line.ends_with(&format!("[{marker}] [{join}] Example")));
                    assert_eq!(line.chars().count(), 36);
                }
            }
        }
    }

    #[test]
    fn organizer_and_cancelled_flags_do_not_hide_join_links() {
        for (organizer, cancelled, marker) in
            [(true, false, "O"), (false, true, "!"), (true, true, "!")]
        {
            let event: Event = serde_json::from_value(json!({
                "id": "test",
                "isOrganizer": organizer,
                "isCancelled": cancelled,
                "onlineMeeting": {"joinUrl": "https://example.com/meeting"}
            }))
            .unwrap();
            assert_eq!(calendar_response_marker(&event).0, marker);
            assert!(calendar_has_join_url(&event));
        }
    }
}
