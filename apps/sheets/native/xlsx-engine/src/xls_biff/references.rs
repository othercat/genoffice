//! Repair BIFF8 PtgRef3d / PtgArea3d using the original formula operands.
//! calamine 0.38 shifts the column by two and reads the locks from the low
//! bits. It also uses an XTI as a sheet index for areas. Keep its expression
//! parser, but replace only reference spellings confirmed by the binary data.
use std::collections::HashMap;

use crate::xlsx_package::mixed_cell_reference;

#[derive(Default)]
pub(crate) struct References {
    local_books: Vec<bool>,
    sheets: Vec<Option<usize>>,
    formulas: HashMap<(usize, u32, u32), Box<[u8]>>,
}

fn word(data: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?))
}

impl References {
    pub(super) fn global(&mut self, id: u16, data: &[u8]) {
        if id == 0x01ae {
            // SupBook: only the self-referencing workbook has cch = 0x0401.
            self.local_books
                .push(data.len() == 4 && word(data, 2) == Some(0x0401));
        } else if let Some(count) = word(data, 0) {
            // ExternSheet: keep every index, including unsupported external
            // books, deleted sheets and multi-sheet spans.
            for xti in data[2..].chunks_exact(6).take(count as usize) {
                let book = word(xti, 0).unwrap() as usize;
                let first = word(xti, 2).unwrap();
                let local = self.local_books.get(book) == Some(&true)
                    && first < 0xfffe
                    && word(xti, 4) == Some(first);
                self.sheets.push(local.then_some(first as usize));
            }
        }
    }

    pub(super) fn formula(&mut self, sheet: usize, row: u16, col: u16, record: &[u8]) {
        let Some(size) = word(record, 20) else { return };
        if let Some(tokens) = record.get(22..22 + size as usize)
            && tokens
                .iter()
                .any(|b| matches!(b, 0x3a | 0x5a | 0x7a | 0x3b | 0x5b | 0x7b))
        {
            self.formulas
                .insert((sheet, row.into(), col.into()), tokens.into());
        }
    }

    pub(crate) fn correct(
        &self,
        sheet: usize,
        cell: (u32, u32),
        names: &[String],
        formula: &str,
    ) -> Option<String> {
        let mut tokens = self.formulas.get(&(sheet, cell.0, cell.1))?.as_ref();
        let mut rest = formula;
        let mut result = String::new();
        // BIFF stores operands in postfix order. Infix reconstruction keeps
        // references in that same left-to-right order, even inside functions.
        while let Some((&op, data)) = tokens.split_first() {
            let size = operand_size(op, data)?;
            tokens = data.get(size..)?;
            if !matches!(op, 0x3a | 0x5a | 0x7a | 0x3b | 0x5b | 0x7b) {
                continue;
            }
            let xti = word(data, 0)? as usize;
            let name = names.get((*self.sheets.get(xti)?)?)?;
            let row = word(data, 2)?;
            let (old, address) = if size == 6 {
                let col = word(data, 4)?;
                // Reproduce the pinned reader's spelling only to verify the match.
                let old =
                    mixed_cell_reference(row.into(), col & 1 != 0, (col << 2).into(), col & 2 != 0);
                (format!("{name}!{old}"), address(row, col)?)
            } else {
                let last = word(data, 4)?;
                let a = word(data, 6)?;
                let b = word(data, 8)?;
                let old_name = names.get(xti).map_or("#REF", String::as_str);
                let absolute =
                    |r: u16, c: u16| mixed_cell_reference(r.into(), true, c.into(), true);
                (
                    format!("{old_name}!{}:{}", absolute(row, a), absolute(last, b)),
                    format!("{}:{}", address(row, a)?, address(last, b)?),
                )
            };
            // A string literal may contain the very same text. An unrecognised
            // or mismatched token invalidates the whole repair, never half of it.
            let at = rest
                .match_indices(&old)
                .find(|(i, _)| rest[..*i].matches('"').count() % 2 == 0)?
                .0;
            result.push_str(&rest[..at]);
            result.push('\'');
            result.push_str(&name.replace('\'', "''"));
            result.push_str("'!");
            result.push_str(&address);
            rest = &rest[at + old.len()..];
        }
        if result.is_empty() {
            return None;
        }
        result.push_str(rest);
        Some(result)
    }
}

fn address(row: u16, flags: u16) -> Option<String> {
    // ColRelU: bits 0..13 are the column. Bits 14/15 mean relative column/row.
    let column = flags & 0x3fff;
    (column < 256).then(|| {
        mixed_cell_reference(
            row.into(),
            flags & 0x8000 == 0,
            column.into(),
            flags & 0x4000 == 0,
        )
    })
}

// Operand lengths for the BIFF8 tokens supported by the pinned XLS reader.
// Never mistake a byte in a constant, label or jump table for a reference.
fn operand_size(op: u8, data: &[u8]) -> Option<usize> {
    let kind = if op >= 0x20 { (op & 0x1f) | 0x20 } else { op };
    Some(match kind {
        0x03..=0x16 => 0,
        0x17 => 2 + *data.first()? as usize * (1 + (data.get(1)? & 1) as usize),
        0x18 => 5,
        0x19 if data.first() == Some(&4) => 5 + 2 * word(data, 1)? as usize,
        0x19 | 0x22 => 3,
        0x1c | 0x1d => 1,
        0x1e | 0x21 => 2,
        0x01 | 0x23 | 0x24 | 0x2a => 4,
        0x39 | 0x3a | 0x3c => 6,
        0x20 => 7,
        0x1f | 0x25 | 0x2b => 8,
        0x3b | 0x3d => 10,
        _ => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn repair(tokens: &[u8], formula: &str) -> Option<String> {
        let mut refs = References::default();
        refs.global(0x01ae, &[1, 0, 1, 4]);
        refs.global(0x01ae, &[1, 0, 4, 0]);
        refs.global(0x0017, &[2, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0]);
        refs.formulas.insert((0, 1, 2), tokens.into());
        refs.correct(0, (1, 2), &["Data".into()], formula)
    }

    #[test]
    fn leaves_reference_shaped_text_and_jump_operands_alone() {
        let mut tokens = vec![0x17, 8, 0];
        tokens.extend(b"Data!E$1");
        tokens.extend([0x19, 2, 0x3a, 0, 0x5a, 0, 0, 0, 0, 1, 0xc0, 8]);
        assert_eq!(
            repair(&tokens, r#""Data!E$1"&Data!E$1"#).as_deref(),
            Some(r#""Data!E$1"&'Data'!B1"#)
        );
    }

    #[test]
    fn skips_external_truncated_and_unconfirmed_references_without_partial_edits() {
        let local = [0x3a, 0, 0, 0, 0, 1, 0xc0];
        assert!(repair(&local, "Data!B1").is_none());
        assert!(repair(&local[..6], "Data!E$1").is_none());
        for second in [[0x3a, 1, 0, 0, 0, 1, 0xc0], [0x3a, 0, 0, 0, 0, 1, 0xc1]] {
            let tokens = [local.as_slice(), &second, &[3]].concat();
            assert!(repair(&tokens, "Data!E$1+Data!E$1").is_none());
        }
    }
}
