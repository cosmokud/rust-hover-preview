//! Fixed-capacity LRU cache (`BoundedCache`) and deterministic SipHash-2-4 hasher (`StableHasher`).
//!
//! WHY `StableHasher`: keys hashed into persistent on-disk cache names
//! (`src/engines/document_cache.rs::key`, `src/engines/webview_preview/pages.rs::path_identity`)
//! must stay byte-identical across runs, machines and Rust releases; `std`'s `DefaultHasher`
//! output is not guaranteed stable. Changing the keys, algorithm or hashed field order
//! invalidates every existing disk cache.

use std::borrow::Borrow;
use std::collections::HashMap;
use std::hash::{Hash, Hasher};

// ------------------------------------------------------------------ BoundedCache

struct Entry<K, V> {
    key: K,
    value: V,
    prev: Option<usize>,
    next: Option<usize>,
}

/// Fixed-capacity in-memory cache with O(1) true LRU eviction.
///
/// INVARIANT: `index` maps every live key to its slot in `entries`. Each `Some` slot is either live
/// (linked in the `head` (MRU) .. `tail` (LRU) list via `prev`/`next`) or dead and listed once in
/// `free` with both links `None`. Live slots never appear in `free`; `index.len() <= capacity`;
/// `capacity == 0` keeps the cache empty (`insert` stores nothing).
/// CONTRACT: `get`/`get_mut`/`insert` promote to MRU; `peek`/`contains_key`/`iter_mru` leave
/// recency unchanged. `clear` shrinks the arena/index buffers to capacity 0 (asserted by
/// `clear_gives_back_the_buffers_the_cache_grew`).
pub(crate) struct BoundedCache<K, V> {
    capacity: usize,
    index: HashMap<K, usize>,
    entries: Vec<Option<Entry<K, V>>>,
    free: Vec<usize>,
    head: Option<usize>,
    tail: Option<usize>,
}

impl<K: Eq + Hash + Clone, V> BoundedCache<K, V> {
    pub(crate) fn new(capacity: usize) -> Self {
        Self {
            capacity,
            index: HashMap::new(),
            entries: Vec::new(),
            free: Vec::new(),
            head: None,
            tail: None,
        }
    }

    #[allow(dead_code)]
    pub(crate) fn len(&self) -> usize {
        self.index.len()
    }

    #[allow(dead_code)]
    pub(crate) fn is_empty(&self) -> bool {
        self.index.is_empty()
    }

    #[allow(dead_code)]
    pub(crate) fn capacity(&self) -> usize {
        self.capacity
    }

    /// Membership test; does not change recency.
    pub(crate) fn contains_key<Q>(&self, key: &Q) -> bool
    where
        K: Borrow<Q>,
        Q: Hash + Eq + ?Sized,
    {
        self.index.contains_key(key)
    }

    /// Borrow the value for `key` without promoting it; `None` if absent.
    #[allow(dead_code)]
    pub(crate) fn peek<Q>(&self, key: &Q) -> Option<&V>
    where
        K: Borrow<Q>,
        Q: Hash + Eq + ?Sized,
    {
        let idx = *self.index.get(key)?;
        self.entries[idx].as_ref().map(|entry| &entry.value)
    }

    /// Look up `key` and promote it to MRU (`head`); `None` if absent.
    pub(crate) fn get<Q>(&mut self, key: &Q) -> Option<&V>
    where
        K: Borrow<Q>,
        Q: Hash + Eq + ?Sized,
    {
        let idx = *self.index.get(key)?;
        self.move_to_front(idx);
        self.entries[idx].as_ref().map(|entry| &entry.value)
    }

    /// Like `get` but yields `&mut V`; promotes the slot to MRU.
    #[allow(dead_code)]
    pub(crate) fn get_mut<Q>(&mut self, key: &Q) -> Option<&mut V>
    where
        K: Borrow<Q>,
        Q: Hash + Eq + ?Sized,
    {
        let idx = *self.index.get(key)?;
        self.move_to_front(idx);
        self.entries[idx].as_mut().map(|entry| &mut entry.value)
    }

    /// Insert or update `key` as MRU.
    /// CONTRACT: returns the previous value on update; `None` on a new key or when `capacity == 0`
    /// (value dropped without storing). When full, a new key evicts the LRU entry first.
    pub(crate) fn insert(&mut self, key: K, value: V) -> Option<V> {
        if self.capacity == 0 {
            return None;
        }

        if let Some(&idx) = self.index.get(&key) {
            self.move_to_front(idx);
            let slot = self.entries[idx].as_mut().expect("indexed entry exists");
            return Some(std::mem::replace(&mut slot.value, value));
        }

        if self.index.len() >= self.capacity {
            self.evict_lru();
        }

        let idx = if let Some(reused) = self.free.pop() {
            self.entries[reused] = Some(Entry {
                key: key.clone(),
                value,
                prev: None,
                next: self.head,
            });
            reused
        } else {
            let idx = self.entries.len();
            self.entries.push(Some(Entry {
                key: key.clone(),
                value,
                prev: None,
                next: self.head,
            }));
            idx
        };

        if let Some(old_head) = self.head {
            if let Some(entry) = self.entries[old_head].as_mut() {
                entry.prev = Some(idx);
            }
        } else {
            self.tail = Some(idx);
        }
        self.head = Some(idx);
        self.index.insert(key, idx);
        None
    }

    /// Remove `key`, unlink its slot, push the slot onto `free`, and return its value.
    #[allow(dead_code)]
    pub(crate) fn remove<Q>(&mut self, key: &Q) -> Option<V>
    where
        K: Borrow<Q>,
        Q: Hash + Eq + ?Sized,
    {
        let idx = self.index.remove(key)?;
        self.unlink(idx);
        let entry = self.entries[idx].take()?;
        self.free.push(idx);
        Some(entry.value)
    }

    /// Drop every entry and shrink `entries`/`index`/`free` to zero capacity, releasing the grown
    /// buffers (away flush `src/app/away_flush.rs`, budget trim `src/others_cache.rs::flush`).
    #[allow(dead_code)]
    pub(crate) fn clear(&mut self) {
        self.index.clear();
        self.index.shrink_to_fit();
        self.entries.clear();
        self.entries.shrink_to_fit();
        self.free.clear();
        self.free.shrink_to_fit();
        self.head = None;
        self.tail = None;
    }

    /// Iterate `(key, value)` from MRU (`head`) to LRU (`tail`) without changing recency.
    pub(crate) fn iter_mru(&self) -> impl Iterator<Item = (&K, &V)> {
        let mut cursor = self.head;
        std::iter::from_fn(move || {
            let idx = cursor?;
            let entry = self.entries[idx].as_ref()?;
            cursor = entry.next;
            Some((&entry.key, &entry.value))
        })
    }

    /// Unlink and return the LRU (`tail`) entry with its key, pushing its slot onto `free`; `None`
    /// when empty.
    ///
    /// WHY public(crate): byte-bounded keepers loop calling this until held bytes fit and measure
    /// what each entry freed (see `src/others_cache.rs::trim`,
    /// `src/text/text_preview/document.rs::drop_the_oldest_document` /
    /// `drop_the_oldest_listing_text`, `src/readers/archive_listing.rs::drop_the_oldest_listing`,
    /// `src/ui/preview_window/image_cache.rs`). Count-bounded caches instead evict inside `insert`
    /// via `evict_lru`.
    pub(crate) fn pop_lru(&mut self) -> Option<(K, V)> {
        let tail = self.tail?;
        self.unlink(tail);
        let entry = self.entries[tail].take()?;
        self.index.remove(&entry.key);
        self.free.push(tail);
        Some((entry.key, entry.value))
    }

    /// Relink live slot `idx` at `head`; no-op when already `head`.
    fn move_to_front(&mut self, idx: usize) {
        if self.head == Some(idx) {
            return;
        }
        self.unlink(idx);
        let old_head = self.head;
        if let Some(entry) = self.entries[idx].as_mut() {
            entry.prev = None;
            entry.next = old_head;
        }
        if let Some(old_head) = old_head {
            if let Some(entry) = self.entries[old_head].as_mut() {
                entry.prev = Some(idx);
            }
        } else {
            self.tail = Some(idx);
        }
        self.head = Some(idx);
    }

    /// Unlink `idx` from the `head`..`tail` list and clear its links; does not touch `index`,
    /// `entries` or `free` (callers do).
    fn unlink(&mut self, idx: usize) {
        let (prev, next) = match self.entries[idx].as_ref() {
            Some(entry) => (entry.prev, entry.next),
            None => return,
        };
        if let Some(p) = prev {
            if let Some(entry) = self.entries[p].as_mut() {
                entry.next = next;
            }
        } else {
            self.head = next;
        }
        if let Some(n) = next {
            if let Some(entry) = self.entries[n].as_mut() {
                entry.prev = prev;
            }
        } else {
            self.tail = prev;
        }
        if let Some(entry) = self.entries[idx].as_mut() {
            entry.prev = None;
            entry.next = None;
        }
    }

    /// Unlink `tail`, drop its entry and `index` mapping, and push its slot onto `free`.
    fn evict_lru(&mut self) {
        let Some(tail_idx) = self.tail else {
            return;
        };
        self.unlink(tail_idx);
        if let Some(entry) = self.entries[tail_idx].take() {
            self.index.remove(&entry.key);
            self.free.push(tail_idx);
        }
    }
}

// ------------------------------------------------------------------ StableHasher (SipHash-2-4)

// SipHash-2-4 test-vector keys (k = 00..0f); fixed so persistent cache keys never drift across
// runs or Rust releases. Changing them invalidates every existing on-disk cache key.
const SIP_K0: u64 = 0x0706_0504_0302_0100;
const SIP_K1: u64 = 0x0f0e_0d0c_0b0a_0908;

/// Streaming SipHash-2-4 hasher with fixed keys (no per-process seed); 64-bit output is stable
/// across runs, machines and Rust releases, for persistent cache keys.
///
/// CONTRACT: `write` accepts arbitrary chunking and yields the same digest as one write; `finish`
/// works on a copy and leaves streaming state intact (callable again; further `write`s continue).
/// GOTCHA: `stable_hasher_matches_official_siphash_2_4_vectors` pins output to official SipHash-2-4
/// vectors; do not swap in `DefaultHasher`, random keys or a different byte order.
pub(crate) struct StableHasher {
    v0: u64,
    v1: u64,
    v2: u64,
    v3: u64,
    buf: [u8; 8],
    buf_len: usize,
    total_len: usize,
}

impl StableHasher {
    /// Create with the fixed test-vector keys (`SIP_K0`, `SIP_K1`).
    pub(crate) fn new() -> Self {
        Self::with_keys(SIP_K0, SIP_K1)
    }

    /// Create with caller-provided keys (test vectors); same SipHash-2-4 algorithm.
    pub(crate) fn with_keys(k0: u64, k1: u64) -> Self {
        Self {
            v0: 0x736f_6d65_7073_6575 ^ k0,
            v1: 0x646f_7261_6e64_6f6d ^ k1,
            v2: 0x6c79_6765_6e65_7261 ^ k0,
            v3: 0x7465_6462_7974_6573 ^ k1,
            buf: [0u8; 8],
            buf_len: 0,
            total_len: 0,
        }
    }

    /// One `SipRound`; SipHash-2-4 runs two per message block and four in finalization.
    #[inline]
    fn sip_round(&mut self) {
        self.v0 = self.v0.wrapping_add(self.v1);
        self.v1 = self.v1.rotate_left(13);
        self.v1 ^= self.v0;
        self.v0 = self.v0.rotate_left(32);

        self.v2 = self.v2.wrapping_add(self.v3);
        self.v3 = self.v3.rotate_left(16);
        self.v3 ^= self.v2;

        self.v0 = self.v0.wrapping_add(self.v3);
        self.v3 = self.v3.rotate_left(21);
        self.v3 ^= self.v0;

        self.v2 = self.v2.wrapping_add(self.v1);
        self.v1 = self.v1.rotate_left(17);
        self.v1 ^= self.v2;
        self.v2 = self.v2.rotate_left(32);
    }

    /// SipHash block compression: `v3 ^= m`, two `sip_round`s, `v0 ^= m`.
    #[inline]
    fn compress(&mut self, m: u64) {
        self.v3 ^= m;
        self.sip_round();
        self.sip_round();
        self.v0 ^= m;
    }
}

/// Same as `StableHasher::new`.
impl Default for StableHasher {
    fn default() -> Self {
        Self::new()
    }
}

impl Hasher for StableHasher {
    /// SipHash-2-4 finalization on a copy of the state: non-destructive (`Hasher::finish`).
    fn finish(&self) -> u64 {
        let mut s = Self {
            v0: self.v0,
            v1: self.v1,
            v2: self.v2,
            v3: self.v3,
            buf: self.buf,
            buf_len: self.buf_len,
            total_len: self.total_len,
        };
        // Final block: (total_len & 0xff) << 56 | buffered trailing bytes, little-endian.
        let mut last = ((s.total_len & 0xff) as u64) << 56;
        for i in 0..s.buf_len {
            last |= (s.buf[i] as u64) << (i * 8);
        }
        s.compress(last);
        s.v2 ^= 0xff;
        s.sip_round();
        s.sip_round();
        s.sip_round();
        s.sip_round();
        s.v0 ^ s.v1 ^ s.v2 ^ s.v3
    }

    /// Feed bytes; buffers a partial 8-byte block in `buf` (little-endian) and updates `total_len`
    /// mod 2^64.
    fn write(&mut self, mut bytes: &[u8]) {
        self.total_len = self.total_len.wrapping_add(bytes.len());

        if self.buf_len > 0 {
            let need = 8 - self.buf_len;
            if bytes.len() < need {
                self.buf[self.buf_len..self.buf_len + bytes.len()].copy_from_slice(bytes);
                self.buf_len += bytes.len();
                return;
            }
            self.buf[self.buf_len..8].copy_from_slice(&bytes[..need]);
            let m = u64::from_le_bytes(self.buf);
            self.compress(m);
            self.buf_len = 0;
            bytes = &bytes[need..];
        }

        while bytes.len() >= 8 {
            let m = u64::from_le_bytes(bytes[..8].try_into().expect("8 bytes"));
            self.compress(m);
            bytes = &bytes[8..];
        }

        if !bytes.is_empty() {
            self.buf[..bytes.len()].copy_from_slice(bytes);
            self.buf_len = bytes.len();
        }
    }
}

/// Deterministic 64-bit SipHash-2-4 of a `Hash` value using the fixed keys.
/// GOTCHA: depends on std's `Hash` impls for the value's field types, order and widths (for
/// example `usize`); changing those changes every derived key.
#[allow(dead_code)]
pub(crate) fn stable_hash64<T: Hash + ?Sized>(value: &T) -> u64 {
    let mut hasher = StableHasher::new();
    value.hash(&mut hasher);
    hasher.finish()
}

/// Deterministic 64-bit SipHash-2-4 of raw bytes; matches official test vectors.
#[allow(dead_code)]
pub(crate) fn stable_hash_bytes(bytes: &[u8]) -> u64 {
    let mut hasher = StableHasher::new();
    hasher.write(bytes);
    hasher.finish()
}

/// Lowercase zero-padded 16-hex-character digest of `stable_hash64`.
#[allow(dead_code)]
pub(crate) fn stable_hash_hex<T: Hash + ?Sized>(value: &T) -> String {
    format!("{:016x}", stable_hash64(value))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn bounded_cache_evicts_least_recently_used() {
        let mut cache = BoundedCache::new(3);
        cache.insert("a", 1);
        cache.insert("b", 2);
        cache.insert("c", 3);
        assert_eq!(cache.len(), 3);

        // Touch "a" so "b" becomes LRU.
        assert_eq!(cache.get(&"a"), Some(&1));
        cache.insert("d", 4);

        assert_eq!(cache.len(), 3);
        assert_eq!(cache.peek(&"b"), None);
        assert_eq!(cache.peek(&"a"), Some(&1));
        assert_eq!(cache.peek(&"c"), Some(&3));
        assert_eq!(cache.peek(&"d"), Some(&4));
    }

    #[test]
    fn bounded_cache_update_promotes_and_returns_previous() {
        let mut cache = BoundedCache::new(2);
        assert_eq!(cache.insert("a", 1), None);
        assert_eq!(cache.insert("b", 2), None);
        assert_eq!(cache.insert("a", 10), Some(1));

        // "b" is now LRU and should be evicted next.
        cache.insert("c", 3);
        assert_eq!(cache.peek(&"b"), None);
        assert_eq!(cache.peek(&"a"), Some(&10));
        assert_eq!(cache.peek(&"c"), Some(&3));
    }

    #[test]
    fn bounded_cache_remove_and_zero_capacity() {
        let mut cache = BoundedCache::new(2);
        cache.insert("a", 1);
        cache.insert("b", 2);
        assert_eq!(cache.remove(&"a"), Some(1));
        assert_eq!(cache.len(), 1);
        cache.insert("c", 3);
        cache.insert("d", 4);
        assert_eq!(cache.len(), 2);
        assert_eq!(cache.peek(&"b"), None);
        assert_eq!(cache.peek(&"c"), Some(&3));
        assert_eq!(cache.peek(&"d"), Some(&4));

        let mut zero: BoundedCache<&str, i32> = BoundedCache::new(0);
        zero.insert("x", 1);
        assert!(zero.is_empty());
        assert_eq!(zero.get(&"x"), None);
    }

    /// `clear` must release the grown `entries`/`index`/`free` buffers, not just empty them:
    /// away flush and budget trim rely on capacity returning to 0.
    #[test]
    fn clear_gives_back_the_buffers_the_cache_grew() {
        let mut cache = BoundedCache::new(8);
        for i in 0..8 {
            cache.insert(format!("key-{i}"), i);
        }
        assert!(cache.entries.capacity() > 0);
        assert!(cache.index.capacity() > 0);

        cache.clear();

        assert_eq!(cache.len(), 0);
        assert_eq!(cache.entries.capacity(), 0);
        assert_eq!(cache.index.capacity(), 0);
        assert_eq!(cache.free.capacity(), 0);
    }

    #[test]
    fn stable_hasher_matches_official_siphash_2_4_vectors() {
        // Published Aumasson & Bernstein SipHash-2-4 vectors for k = 00..0f, input = 00..(len-1).
        const EXPECTED: [(usize, u64); 6] = [
            (0, 0x726f_db47_dd0e_0e31),
            (1, 0x74f8_39c5_93dc_67fd),
            (7, 0xab02_00f5_8b01_d137),
            (8, 0x93f5_f579_9a93_2462),
            (15, 0xa129_ca61_49be_45e5),
            (16, 0x3f2a_cc7f_57c2_9bdb),
        ];

        for (len, expected) in EXPECTED {
            let input: Vec<u8> = (0..len).map(|i| i as u8).collect();
            assert_eq!(
                stable_hash_bytes(&input),
                expected,
                "SipHash-2-4 vector mismatch at len={len}"
            );

            // Chunked writes must yield the exact same digest as a single write.
            let mut chunked = StableHasher::new();
            for chunk in input.chunks(3) {
                chunked.write(chunk);
            }
            assert_eq!(chunked.finish(), expected, "chunked mismatch at len={len}");
        }
    }

    #[test]
    fn stable_hash_hex_is_deterministic_and_16_hex_chars() {
        let a = stable_hash_hex("c:\\docs\\report.docx");
        let b = stable_hash_hex("c:\\docs\\report.docx");
        let c = stable_hash_hex("c:\\docs\\other.docx");
        assert_eq!(a, b);
        assert_ne!(a, c);
        assert_eq!(a.len(), 16);
        assert!(a.chars().all(|ch| ch.is_ascii_hexdigit()));
    }
}
