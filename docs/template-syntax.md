# Word template syntax for Document Engine

This page lists the template tags that this PoC uses with the Document Engine Office templating API (`POST /api/process_office_template`). Every behavior below was tested on Document Engine 1.21.0 with the `{{` and `}}` delimiters.

The app sends this configuration with each request:

```json
{
  "config": { "delimiter": { "start": "{{", "end": "}}" } },
  "model": { "...": "your data" }
}
```

## Values

| Tag | Result |
| --- | --- |
| `{{borrower.fullName}}` | Inserts the value. Dots go into nested objects. |
| `{{terms.apr}}` with `"apr": 6.62` | Numbers and booleans render as text: `6.62`, `true`. |
| `{{noticeDate}}` with `null` or no key | Renders blank. Document Engine reports no error. |
| `{{note}}` with `"line 1\nline 2"` | A `\n` in the value becomes a line break. |
| `{{%creditUnion.logo}}` | Inserts an image (see below). |

A tag can span text runs with different formatting. When you edit a tag, Word sometimes splits it into several runs. Document Engine still reads it.

### Images

The value of an image tag is an object:

```json
{
  "_type": "image",
  "source": "base64",
  "format": "png",
  "sizing": "fit-width",
  "width": 180,
  "data": "iVBORw0KGgo..."
}
```

Image tags also work in headers and footers.

## Conditions

| Tag | Result |
| --- | --- |
| `{{#hasCosigner}}...{{/hasCosigner}}` | If the value is `true`, an object or a non-empty list, the content shows. |
| `{{^hasCosigner}}...{{/hasCosigner}}` | If the value is `false`, missing or an empty list, the content shows. |
| `{{#cosigner}}{{fullName}}{{/cosigner}}` | Opens an object. Inside the section, fields of `cosigner` need no prefix. |

Texts and numbers count as false, even when they are not empty: `{{#middleName}}` with `"Ann"` hides its content, and `{{^middleName}}` shows it. Only the text `"true"` counts as true. Use `true` and `false` in the data for conditions.

## Loops

A loop repeats its content once for each item of a list. Use lists of objects. Inside a loop, Document Engine looks up a field in the current item first, then in the outer data. So `{{creditUnion.name}}` still works inside a loop.

### Table rows

Put the opening tag in the first cell of a row and the closing tag in the last cell of the same row. The row repeats once per item.

| Date | Term | Amount |
| --- | --- | --- |
| `{{#disbursements}}{{date}}` | `{{term}}` | `{{amount}}{{/disbursements}}` |

The prefix `tr#` (`{{tr#disbursements}}`) does the same.

A condition can also wrap a whole row: `{{#hasCosigner}}` in the first cell and `{{/hasCosigner}}` in the last cell.

### Bullet and numbered lists

Write the whole loop in one list paragraph with the `p#` prefix:

```
• {{p#reasons}}{{text}}{{/reasons}}
```

The paragraph repeats once per item and keeps its bullet or number. The data is `"reasons": [{ "text": "..." }, { "text": "..." }]`. This also works inside a table cell and with dotted names, for example `{{p#creditScore.keyFactors}}`.

### Inside a sentence

```
Programs: {{#programs}}{{name}}, {{/programs}}
```

The text between the tags repeats inside one paragraph. The prefix `r#` does the same.

### Nested loops

A loop can contain another loop. An empty list hides the content.

## Pitfalls

Document Engine accepts all of the templates below and returns a document with no error. The Fields tab in the app finds these problems before you save.

| Template | What happens | Write instead |
| --- | --- | --- |
| `{{ name }}` (spaces inside the braces) | Renders blank. | `{{name}}` |
| `{{items.0.label}}` (list index) | Renders blank. | A loop, or a separate field in the data. |
| `{{.}}` or `{{this}}` in a loop over texts | Renders blank. | A list of objects: `[{ "text": "..." }]` and `{{text}}`. |
| `{{#promo}}` never closed | The condition is ignored: the content always shows, once. | Close it with `{{/promo}}`. |
| `{{#a}}...{{/b}}` (other name) | The condition is ignored: the content always shows, once. | `{{#a}}...{{/a}}` |
| `{{name` (no closing braces) | The text stays as it is in the output. | `{{name}}` |
| Field with no value in the data | Renders blank. | Add the value, or wrap optional text in a condition. |
| `{{#middleName}}` with `"Ann"` or `{{#count}}` with `3` | The content is hidden. | A boolean such as `hasMiddleName: true`. |
| Loop tags alone on their own lines | The empty lines repeat with each item. | A table row loop, or `p#` in one paragraph. |

If an optional value can be empty, put the space inside a condition on a boolean. This prevents a double space:

```
{{borrower.firstName}} {{#borrower.hasMiddleName}}{{borrower.middleName}} {{/borrower.hasMiddleName}}{{borrower.lastName}}
```

## Generating a PDF

`process_office_template` returns a DOCX. To get a PDF, send that DOCX to `POST /api/build`:

```
instructions = {"parts": [{"file": "document"}]}
```

With the sample templates, the two calls take about 0.3 seconds together on a laptop.
