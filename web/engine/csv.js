// Streaming CSV parser that reproduces Python's csv.reader as flock_flag.py
// uses it (file opened with universal newlines, default "excel" dialect):
//
//   - \r\n and lone \r are read as \n, including inside quoted fields
//   - a blank line is a row with no fields ([])
//   - "" inside a quoted field is one quote; a quote in the middle of an
//     unquoted field is a literal character
//   - text after a closing quote is appended to the field ("a"b -> ab)
//   - a file that ends inside a quoted field yields the partial row
//   - a field longer than 131,072 characters is an error, as in Python
//     (usually a sign of an unbalanced quote that swallowed the file)
//
// Feed it text with push(); it calls onRow(fields) for every row.

const START_RECORD = 0;
const START_FIELD = 1;
const IN_FIELD = 2;
const IN_QUOTED = 3;
const QUOTE_IN_QUOTED = 4;

const COMMA = 44;
const QUOTE = 34;
const NL = 10;

export const FIELD_LIMIT = 131072;

export class CsvParser {
  constructor(onRow, { fieldLimit = FIELD_LIMIT } = {}) {
    this.onRow = onRow;
    this.limit = fieldLimit;
    this.state = START_RECORD;
    this.row = [];
    this.field = "";
    this.pendingCR = false;
  }

  push(text) {
    if (this.pendingCR) {
      this.pendingCR = false;
      if (text.charCodeAt(0) === NL) text = text.slice(1);
    }
    if (text.indexOf("\r") !== -1) {
      if (text.charCodeAt(text.length - 1) === 13) this.pendingCR = true;
      text = text.replace(/\r\n?/g, "\n");
    }
    this._parse(text);
  }

  end() {
    if (this.state === START_RECORD) return;
    this._endField();
    this._endRow();
  }

  _tooLong() {
    throw new Error(`field larger than field limit (${this.limit})`);
  }

  _endField() {
    if (this.field.length > this.limit) this._tooLong();
    this.row.push(this.field);
    this.field = "";
  }

  _endRow() {
    const row = this.row;
    this.row = [];
    this.state = START_RECORD;
    this.onRow(row);
  }

  _parse(text) {
    const n = text.length;
    let i = 0;
    let state = this.state;
    while (i < n) {
      if (state === START_RECORD || state === START_FIELD) {
        const c = text.charCodeAt(i);
        if (c === NL) {
          if (state === START_FIELD) this._endField(); // trailing comma -> empty last field
          this._endRow();
          state = START_RECORD;
          i++;
          continue;
        }
        if (c === QUOTE) {
          state = IN_QUOTED;
          i++;
          continue;
        }
        if (c === COMMA) {
          this._endField();
          state = START_FIELD;
          i++;
          continue;
        }
        state = IN_FIELD;
        // fall through to IN_FIELD scanning at the same index
      }

      if (state === IN_FIELD) {
        let j = i;
        while (j < n) {
          const c = text.charCodeAt(j);
          if (c === COMMA || c === NL) break;
          j++;
        }
        this.field += text.slice(i, j);
        if (this.field.length > this.limit) this._tooLong();
        if (j === n) { i = n; break; }
        this._endField();
        if (text.charCodeAt(j) === NL) {
          this._endRow();
          state = START_RECORD;
        } else {
          state = START_FIELD;
        }
        i = j + 1;
        continue;
      }

      if (state === IN_QUOTED) {
        const j = text.indexOf('"', i);
        if (j === -1) {
          this.field += text.slice(i);
          if (this.field.length > this.limit) this._tooLong();
          i = n;
          break;
        }
        this.field += text.slice(i, j);
        state = QUOTE_IN_QUOTED;
        i = j + 1;
        continue;
      }

      // QUOTE_IN_QUOTED: the previous character was a quote inside a quoted field.
      const c = text.charCodeAt(i);
      if (c === QUOTE) {
        this.field += '"';
        state = IN_QUOTED;
        i++;
      } else if (c === COMMA) {
        this._endField();
        state = START_FIELD;
        i++;
      } else if (c === NL) {
        this._endField();
        this._endRow();
        state = START_RECORD;
        i++;
      } else {
        state = IN_FIELD; // non-strict: keep the character as part of the field
      }
    }
    this.state = state;
  }
}
