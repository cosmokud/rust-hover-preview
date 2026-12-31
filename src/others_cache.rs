//! The caches under `Performance → Memory → Others`, bounded by a shared byte budget rather than
//! entry count.
//!
//! Unlike the frame budgets beside this one (`Image`, `Animated Image`, pinned animation walk,
//! which cost BGRA frames), these are not frame stacks: parsed text documents (text, line index,
//! drawn lines), archive listings (entry names plus table), the registered listing texts beside
//! the documents (`src/text/text_preview/document.rs`), and the single PNG the ImageMagick
//! converter holds between write and draw (`src/engines/imagemagick_render.rs::LAST`). Each
//! `BoundedCache` still has its own count cap as a backstop (e.g. `DOC_CACHE_MAX_ENTRIES`,
//! `LISTING_CACHE_MAX_ENTRIES`), but the user-facing limit is `others_cache_mb` converted to bytes
//! by `crate::config::config::others_cache_limit_bytes`.
//!
//! `trim` holds all of them to that single total, evicting LRU entries round-robin across caches so
//! no one cache exhausts the budget first. `flush` empties everything at once for the away timer
//! (`crate::app::away_flush::flush_the_caches`) and pin detach
//! (`crate::ui::preview_window::pin_detach::detach_the_pinned_window`); `trim` is what bounds them
//! during normal use.

use crate::config::config::others_cache_limit_bytes;

/// Estimated bytes one held entry costs: `text` (owned text or names), `index` (offset/entry
/// table), and `built` (e.g. drawn lines).
///
/// Estimate, not exact: callers pass capacities or lengths. Overcounting evicts one entry earlier;
/// undercounting lets a cache sit above the budget until the next trim.
pub(crate) fn held_bytes(text: usize, index: usize, built: usize) -> usize {
    text + index + built
}

/// Byte cost of a table of `entries` `usize`-sized slots (`entries * size_of::<usize>()`); used
/// for parsed-document line offsets and archive-listing entry tables.
pub(crate) fn table_bytes(entries: usize) -> usize {
    entries * std::mem::size_of::<usize>()
}

/// Hold the three cache groups to `others_cache_limit_bytes()`.
///
/// Called after stores (`src/text/text_preview/document.rs` documents/listing texts,
/// `src/readers/archive_listing.rs` listings, `src/engines/imagemagick_render.rs` developed
/// picture) and from `trim_caches` when the budget changes. Each round drops one entry from each
/// group; a round that frees 0 bytes ends the loop (empty caches, or limit 0 with nothing
/// droppable). Eviction is from the LRU end, so the newest entry stays unless it alone exceeds the
/// budget.
///
/// INVARIANT: no two budget-cache locks are held at once; each `*_bytes_held`/`drop_*` call takes
/// its own lock and releases it before the next call.
pub(crate) fn trim() {
    let limit = others_cache_limit_bytes();

    while the_three_are_holding() > limit {
        let freed = drop_one_from_each();

        if freed == 0 {
            return;
        }
    }
}

/// Bytes held by the four tables (parsed documents, listing texts, archive listings, developed
/// picture), each read under its own lock. The two text-preview tables form one eviction group.
fn the_three_are_holding() -> usize {
    crate::text::text_preview::document_bytes_held()
        + crate::text::text_preview::listing_texts_bytes_held()
        + crate::readers::archive_listing::listing_bytes_held()
        + crate::engines::imagemagick_render::developed_bytes_held()
}

/// Drop one entry from each group and return the total bytes freed.
///
/// Text group: parsed documents and registered listing texts are paired; the larger table drops
/// first, falling back to the other if it returns `None`. Then one archive listing and the
/// developed picture (if any).
fn drop_one_from_each() -> usize {
    let documents = crate::text::text_preview::document_bytes_held();
    let listing_texts = crate::text::text_preview::listing_texts_bytes_held();
    let text = if documents >= listing_texts {
        crate::text::text_preview::drop_the_oldest_document()
            .or_else(crate::text::text_preview::drop_the_oldest_listing_text)
    } else {
        crate::text::text_preview::drop_the_oldest_listing_text()
            .or_else(crate::text::text_preview::drop_the_oldest_document)
    };

    text.unwrap_or(0)
        + crate::readers::archive_listing::drop_the_oldest_listing().unwrap_or(0)
        + crate::engines::imagemagick_render::drop_the_developed_picture().unwrap_or(0)
}

/// Empty every cache: parsed documents (also clears listing texts and this thread's syntax
/// progress through `clear_documents`), archive listings, and the developed picture.
/// GOTCHA: `SYNTAX_PROGRESS` is thread-local (`src/text/text_preview/document.rs::SYNTAX_PROGRESS`),
/// so only the calling thread's map is cleared.
///
/// Called by the away timer (`crate::app::away_flush::flush_the_caches`) and on pin detach
/// (`crate::ui::preview_window::pin_detach::detach_the_pinned_window`). Nothing on screen is
/// taken: documents/listings are shared through `Arc`, and the developed PNG is moved out by
/// `take_developed` before drawing, so the window keeps what it already holds.
pub(crate) fn flush() {
    crate::text::text_preview::clear_documents();
    crate::readers::archive_listing::clear_listings();
    crate::engines::imagemagick_render::clear_developed();
}

#[cfg(test)]
mod tests {

    /// Minimal cache surface for testing round-robin order without the real mutex-backed caches.
    trait OthersCache {
        fn bytes_held(&self) -> usize;
        fn drop_oldest(&mut self) -> Option<usize>;
    }

    /// Test double: `entries` entries of `each` bytes; `drop_oldest` pops one or returns `None`.
    struct Fake {
        entries: usize,
        each: usize,
    }

    impl OthersCache for Fake {
        fn bytes_held(&self) -> usize {
            self.entries * self.each
        }

        fn drop_oldest(&mut self) -> Option<usize> {
            if self.entries == 0 {
                return None;
            }
            self.entries -= 1;
            Some(self.each)
        }
    }

    /// Mirrors `trim`'s round-robin over any three `OthersCache`s. Returns `true` if the total
    /// came to `<= limit`, `false` if a round freed 0 bytes.
    fn trim_the_three(
        one: &mut dyn OthersCache,
        two: &mut dyn OthersCache,
        three: &mut dyn OthersCache,
        limit: usize,
    ) -> bool {
        loop {
            let total = one.bytes_held() + two.bytes_held() + three.bytes_held();

            if total <= limit {
                return true;
            }

            let freed = one.drop_oldest().unwrap_or(0)
                + two.drop_oldest().unwrap_or(0)
                + three.drop_oldest().unwrap_or(0);

            if freed == 0 {
                return false;
            }
        }
    }

    /// Under budget: nothing dropped. Over budget: oldest entries are dropped until the total fits.
    #[test]
    fn a_cache_over_its_budget_gives_the_oldest_entries_back() {
        let mut documents = Fake {
            entries: 10,
            each: 100,
        };
        let mut listings = Fake {
            entries: 0,
            each: 0,
        };
        let mut developed = Fake {
            entries: 0,
            each: 0,
        };

        assert!(
            trim_the_three(&mut documents, &mut listings, &mut developed, 1000),
            "three caches already inside their budget have nothing to give back"
        );
        assert_eq!(documents.entries, 10);

        trim_the_three(&mut documents, &mut listings, &mut developed, 400);
        assert!(
            documents.bytes_held() <= 400,
            "what is left is inside the budget: {} bytes",
            documents.bytes_held()
        );
    }

    /// Round-robin: each over-budget round drops one entry from every cache, not only the largest.
    #[test]
    fn the_three_are_asked_in_turn() {
        let mut documents = Fake {
            entries: 10,
            each: 100,
        };
        let mut listings = Fake {
            entries: 10,
            each: 100,
        };
        let mut developed = Fake {
            entries: 1,
            each: 400,
        };

        // 400 bytes over the 2000-byte budget: one entry leaves each of the three caches.
        trim_the_three(&mut documents, &mut listings, &mut developed, 2000);
        assert!(documents.entries < 10, "the documents gave one back");
        assert!(listings.entries < 10, "and so did the listings");
        assert!(
            developed.entries == 0,
            "and the developed picture, which is one entry"
        );
    }

    /// Limit 0 drops every entry: `others_cache_mb = 0` means hold nothing between hovers.
    #[test]
    fn a_budget_of_nothing_empties_the_caches() {
        let mut documents = Fake {
            entries: 3,
            each: 64,
        };
        let mut listings = Fake {
            entries: 2,
            each: 64,
        };
        let mut developed = Fake {
            entries: 1,
            each: 64,
        };

        trim_the_three(&mut documents, &mut listings, &mut developed, 0);
        assert_eq!(
            documents.entries, 0,
            "nothing is held at a budget of nothing"
        );
        assert_eq!(listings.entries, 0);
        assert_eq!(developed.entries, 0);
    }

    /// `freed == 0` ends the loop: empty caches at limit 0 return immediately; populated caches at
    /// limit 0 drain to empty and return.
    #[test]
    fn a_trim_with_nothing_left_to_free_ends() {
        let mut documents = Fake {
            entries: 0,
            each: 0,
        };
        let mut listings = Fake {
            entries: 0,
            each: 0,
        };
        let mut developed = Fake {
            entries: 0,
            each: 0,
        };

        assert!(
            trim_the_three(&mut documents, &mut listings, &mut developed, 0),
            "three empty caches are already inside a budget of nothing"
        );

        // Populated caches at limit 0 drain fully and end.
        let mut documents = Fake {
            entries: 2,
            each: 32,
        };
        assert!(trim_the_three(
            &mut documents,
            &mut listings,
            &mut developed,
            0
        ));
        assert_eq!(documents.entries, 0);
    }
}
