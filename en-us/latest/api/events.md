# Event handlers

Event handlers are functions that run automatically when an event occurs, e.g., when the Python runtime starts or when cells change. They’re currently supported by xlwings Studio, see [Event handlers](https://studio.xlwings.org/event-handlers) for the events it supports, their options, and how handlers run.

### on(event, \*\*options)

Runs the decorated function automatically when an event occurs.

The handler takes exactly one parameter annotated with [`Book`](book.md#xlwings.Book) or [`BookAsync`](book_async.md#xlwings.BookAsync) and optionally one parameter annotated with [`Event`](#xlwings.Event); both are injected. Handlers may be sync or async. Apply `@xw.on` several times to subscribe one function to several events. Stack it with [`script`](udf_decorators.md#xlwings.script) (in either order) to also make the handler runnable manually.

* **Parameters:**
  **event** (*str*) – The normalized event name, e.g. `"runtime.startup"` or `xw.events.RUNTIME_STARTUP`.
* **Keyword Arguments:**
  **options** – Event options, e.g. filters. The runtime validates them and reports unknown options or options that don’t apply to the event.
* **Returns:**
  A decorator that returns the function unchanged, with the trigger attached.
* **Return type:**
  callable

### Examples

```python
import xlwings as xw

@xw.on("runtime.startup")
def initialize(book: xw.Book):
    book.sheets[0]["A1"].value = "Ready"
```

### *class* Event(\*, name, sheet=None, address=None, source=None, count=1, stale=False, change_type=None, before=None, after=None, table=None, chart=None, shape=None, raw=<factory>)

Describes the event that triggered a handler.

The runtime injects it into a parameter annotated with `xw.Event`. When a handler is also a script (`@xw.script`) and runs manually, there is no event and the parameter receives `None`, so annotate it as `event: xw.Event | None`.

Events compare by all their attributes, including `raw`. They aren’t hashable.

Its attributes are:

- `name`: The normalized event name, e.g. `"runtime.startup"`.
- `sheet`: Name of the sheet the event refers to, if any.
- `address`: Address the event refers to, if any. For coalesced events, the comma-separated union of their addresses, e.g. `"B2,B5:B6"`.
- `source`: `"local"` or `"remote"` (coauthor), if the event reports it.
- `count`: Number of raw events coalesced into this one.
- `stale`: `True` if the event waited long before the handler ran.
- `change_type`: The kind of change, e.g. `"range_edited"` or `"row_inserted"` for `sheet.changed`, or `"reply_added"` for `comment.changed`, if the event reports it.
- `before`: The value before the change, if the event reports it, e.g. the old cell value for `sheet.changed` on a single cell, or the old name for `sheet.name_changed`.
- `after`: The value after the change, if the event reports it.
- `table`: Name of the table the event refers to, for table events.
- `chart`: Name of the chart the event refers to, for chart events.
- `shape`: Name of the shape the event refers to, for shape events.
- `raw`: The event arguments as reported by the runtime, for fields that aren’t normalized.

## Event names

Constants for the event names accepted by [`xlwings.on()`](#xlwings.on), which you can use instead of the strings, e.g., `xw.events.SHEET_CHANGED` for `"sheet.changed"`. The event names are normalized, namespaced strings that are the stable xlwings API; the runtime (e.g. xlwings Studio) maps them to the underlying Office.js events.

### RUNTIME_STARTUP *= 'runtime.startup'*

Runs once per Python runtime activation, after the workbook code has imported.

### BOOK_ACTIVATED *= 'book.activated'*

Runs when the workbook is activated, e.g. when switching back to its window.

### BOOK_SELECTION_CHANGED *= 'book.selection_changed'*

Runs when the selection changes on any sheet.

### SHEET_ACTIVATED *= 'sheet.activated'*

Runs when a sheet is activated.

### SHEET_DEACTIVATED *= 'sheet.deactivated'*

Runs when a sheet is deactivated.

### SHEET_ADDED *= 'sheet.added'*

Runs when a sheet is added.

### SHEET_DELETED *= 'sheet.deleted'*

Runs when a sheet is deleted.

### SHEET_CHANGED *= 'sheet.changed'*

Runs when cells on a worksheet change, e.g. when a value is entered or a row is deleted.

### SHEET_CALCULATED *= 'sheet.calculated'*

Runs when a sheet has been recalculated.

### SHEET_SELECTION_CHANGED *= 'sheet.selection_changed'*

Runs when the selection changes on a sheet.

### SHEET_FORMAT_CHANGED *= 'sheet.format_changed'*

Runs when the format of cells changes, e.g. a fill color.

### SHEET_FORMULA_CHANGED *= 'sheet.formula_changed'*

Runs when a formula changes in a cell that already had a formula.

### SHEET_ROW_SORTED *= 'sheet.row_sorted'*

Runs when rows are sorted.

### SHEET_COLUMN_SORTED *= 'sheet.column_sorted'*

Runs when columns are sorted.

### SHEET_SINGLE_CLICKED *= 'sheet.single_clicked'*

Runs when a cell is clicked with the mouse.

### SHEET_ROW_HIDDEN_CHANGED *= 'sheet.row_hidden_changed'*

Runs when rows are hidden or unhidden.

### SHEET_PROTECTION_CHANGED *= 'sheet.protection_changed'*

Runs when a sheet is protected or unprotected.

### SHEET_NAME_CHANGED *= 'sheet.name_changed'*

Runs when a sheet is renamed.

### SHEET_VISIBILITY_CHANGED *= 'sheet.visibility_changed'*

Runs when a sheet is hidden or unhidden.

### SHEET_MOVED *= 'sheet.moved'*

Runs when a sheet is moved to another position.

### TABLE_ADDED *= 'table.added'*

Runs when a table is added.

### TABLE_DELETED *= 'table.deleted'*

Runs when a table is deleted.

### TABLE_CHANGED *= 'table.changed'*

Runs when cells of a table change.

### TABLE_SELECTION_CHANGED *= 'table.selection_changed'*

Runs when the selection changes within a table.

### CHART_ACTIVATED *= 'chart.activated'*

Runs when a chart is activated, e.g. by clicking it.

### CHART_DEACTIVATED *= 'chart.deactivated'*

Runs when a chart is deactivated.

### CHART_ADDED *= 'chart.added'*

Runs when a chart is added.

### CHART_DELETED *= 'chart.deleted'*

Runs when a chart is deleted.

### COMMENT_ADDED *= 'comment.added'*

Runs when a comment is added.

### COMMENT_CHANGED *= 'comment.changed'*

Runs when a comment is edited, resolved, or reopened, or a reply changes.

### COMMENT_DELETED *= 'comment.deleted'*

Runs when a comment is deleted.

### SHAPE_ACTIVATED *= 'shape.activated'*

Runs when a shape is activated, e.g. by clicking it.

### SHAPE_DEACTIVATED *= 'shape.deactivated'*

Runs when a shape is deactivated.
