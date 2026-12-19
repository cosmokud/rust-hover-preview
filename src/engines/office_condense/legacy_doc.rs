//! Legacy Word 97-2003 `.doc` files, read partially and written as a minimal `.docx`.

use std::path::Path;

pub(crate) fn to_minimal_docx(_source: &Path, _target: &Path) -> bool {
    false
}
