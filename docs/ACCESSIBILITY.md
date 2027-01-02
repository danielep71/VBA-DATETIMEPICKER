# ♿ Accessibility and display scaling

What the Date / Time Picker supports with the keyboard, in Windows High
Contrast, at different display scales and with a screen reader, and what has
been checked. It describes `v1.4.0`
([#29](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/29)).

This is not a claim of conformance with WCAG or any other standard.

---

## Supported matrix

| Area | Supported | Checked by |
|---|---|---|
| Keyboard only | Every command of the picker, except moving its window | Regression suites `FormKeys` and `UISmoke`; real key presses by hand |
| Visible focus | The highlighted day, month or year; the focus Windows draws in the settings | By hand |
| States without color | Today, selected, outside-month, disabled and weekend days | By hand |
| Windows High Contrast | The picker stays readable and keeps its own colors. It does not take the colors of the theme | `UISmoke` checks that no color depends on Windows and that every text can be told from its own background; the result by hand |
| Display scale | 100%, 125%, 150% and 200% | By hand |
| Monitors with different scales | Opening the picker on each monitor | By hand |
| Screen readers | Not supported. See [Screen readers](#screen-readers) | Not tested |

The checks by hand are recorded in [Manual record](#manual-record).

---

## Keyboard

`Ctrl + Shift + D` opens the picker. The keys work while its window has the
focus.

### Calendar

| Key | Action |
|---|---|
| `←` / `→` | Previous / next day |
| `↑` / `↓` | Previous / next week |
| `PageUp` / `PageDown` | Previous / next month |
| `Ctrl + PageUp` / `Ctrl + PageDown` | Previous / next year |
| `Home` / `End` | First / last day of the month |
| `Enter` or `Space` | Write the highlighted date |
| `T` / `N` | Write today / write now |
| `M` / `Y` / `S` | Open the month view / year view / settings |
| `Esc` | Close the picker |

### Month and year view

| Key | Action |
|---|---|
| Arrows | Previous / next item, or one row |
| `PageUp` / `PageDown` | Year view: previous / next twelve years |
| `Enter` or `Space` | Choose the highlighted month or year |
| `Esc` | Back to the calendar |

### Settings

| Key | Action |
|---|---|
| `Tab` / `Shift + Tab` | Next / previous setting |
| `↑` / `↓` | The same, from a check box. In the first-day list they change the value |
| `Space` | Turn the check box on or off |
| `Ctrl + PageUp` / `Ctrl + PageDown` | Previous / next tab |
| `Enter` | Save, like the save icon |
| `Esc` | Close the settings without saving |

Letters do nothing while you hold `Ctrl` or `Alt`.

**Not possible from the keyboard:** moving the picker window. It opens next to
the mouse pointer, inside the monitor the pointer is on. Turn **Use WinAPI
styling** off to get the normal title bar, whose window menu (`Alt + Space`)
can move it.

### Focus order

The calendar, the month view and the year view have one highlighted item, which
the arrows move. The header arrows, **Today**, **Time** and the icons never take
the focus: each has a key.

In the settings the focus starts on the first control of the tab, goes from top
to bottom and returns to the first:

| Tab | Order |
|---|---|
| Display | First day of the week, Use local names, Live clock, Compact layout, Highlight weekends |
| Behavior | Allow outside-month selection, Close after selection |
| Integration | Right-click menu, In-grid icon, Open on double-click, Use WinAPI styling |

---

## Colors

### States do not depend on color alone

| State | How it looks |
|---|---|
| Highlighted day, month or year | Filled cell with light text on dark; every other cell is dark text on light |
| Today | A border around the cell. When today is also the highlighted day the fill hides the border; the footer always shows today's date |
| Disabled day | Engraved text, drawn by Windows |
| Weekend | Bold, when **Highlight weekends** is on |
| Outside the month | Gray text, before the first and after the last day of the month |

### Contrast

Calculated with the WCAG 2 formula from the colors in the source:

| Text or sign | Ratio |
|---|---:|
| Day | 21.0 : 1 |
| Highlighted day, month or year | 6.9 : 1 |
| Header text | 6.9 : 1 |
| Header text under the pointer | 4.8 : 1 |
| Day outside the month | 5.1 : 1 |
| Border of today against the calendar | 6.9 : 1 |
| Save and close icons of the settings | 3.9 : 1 |

Disabled days are not in the list: Windows chooses their colors.

### Windows High Contrast

The picker keeps its own colors in a High Contrast theme: dark text on white, and
white text on blue. Text and background are both fixed, so neither can
disappear. Before `v1.4.0` parts of the picker could not be read in a dark theme:

- the day numbers followed Windows and turned white on a white background;
- in such a theme Excel fills every transparent label with its background color.
  That color was white, so the arrows, the year, the weekday names and the
  selected day were white on white. Each label now has the color of what it
  covers.

Windows still draws the square of a check box, the arrow of the first-day list
and the disabled days. Colors that follow the theme are planned with the color
palette ([#94](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/94)) and
the themes ([#95](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/95)).

---

## Display scaling

The form is laid out in points and Excel scales it. The position next to the
pointer is calculated in pixels from the size of the open window and kept inside
the work area of the monitor. With monitors of different scales, Windows can
change the size of the window after it has moved; the manual record says what was
seen.

---

## Screen readers

Do not rely on the picker with a screen reader. Excel UserForms (MSForms) set
these limits, which the picker cannot remove:

- a control has no property for an accessible name, role, state or description;
- the days, months, years, header arrows and footer buttons are labels. A label
  never takes the focus, so nothing announces the day you move to with the
  arrows;
- icons are characters of a symbol font and have no readable text. Their tooltip
  appears only under the mouse pointer.

The settings are native check boxes and a native list that take the focus, but
they have not been tried with a screen reader.

**Without the picker:** type the date in the cell, or use `Ctrl + ;` for today's
date, which Excel provides. With the Ribbon group installed, **Insert Today** and
**Insert Now** write without opening the picker.

---

## Manual record

Fill this record again for each release candidate, in the package under test. A
row without a result has not been checked.

| Check | Expected | Result |
|---|---|---|
| Keyboard only: open, choose a month, a year and a day, change a setting, save, close | No step needs the mouse | Not recorded |
| Keys after a click on a check box, then `Esc` and the arrows | The keys still work | Not recorded |
| 100%, 125%, 150%, 200% | No text is cut, all 42 days and the footer are visible, a click selects the day under the pointer | Not recorded |
| Two monitors with different scales | The picker opens next to the pointer and stays inside the monitor | Not recorded |
| High Contrast, dark theme | Every text, the highlighted day, today and the check marks can be read | Not recorded |
| High Contrast, light theme | The same | Not recorded |

Record with it: the commit or the package, the Excel version, build and bitness,
the Windows version, and the monitors.
