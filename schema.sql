-- Normalized relational model for a standalone SQLite portfolio analysis.
-- The separate browser catalog uses local storage; this analysis runs in SQLite.
PRAGMA foreign_keys=ON;
CREATE TABLE users (user_id INTEGER PRIMARY KEY, display_name TEXT NOT NULL);
CREATE TABLE authors (author_id INTEGER PRIMARY KEY, name TEXT NOT NULL);
CREATE TABLE series (series_id INTEGER PRIMARY KEY, name TEXT NOT NULL, known_volume_count INTEGER CHECK(known_volume_count>0));
CREATE TABLE genres (genre_id INTEGER PRIMARY KEY, name TEXT NOT NULL UNIQUE);
CREATE TABLE works (work_id INTEGER PRIMARY KEY, title TEXT NOT NULL, series_id INTEGER REFERENCES series, volume_number REAL CHECK(volume_number>=0));
CREATE TABLE work_authors (work_id INTEGER REFERENCES works ON DELETE CASCADE,author_id INTEGER REFERENCES authors,PRIMARY KEY(work_id,author_id));
CREATE TABLE work_genres (work_id INTEGER REFERENCES works ON DELETE CASCADE,genre_id INTEGER REFERENCES genres,PRIMARY KEY(work_id,genre_id));
CREATE TABLE editions (edition_id INTEGER PRIMARY KEY, work_id INTEGER NOT NULL REFERENCES works, isbn13 TEXT UNIQUE, format TEXT, edition_description TEXT, publication_date TEXT, pages INTEGER CHECK(pages>0), cover_url TEXT);
CREATE TABLE collection_items (item_id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES users, edition_id INTEGER NOT NULL REFERENCES editions, shelf TEXT, condition TEXT, is_signed INTEGER NOT NULL DEFAULT 0 CHECK(is_signed IN(0,1)), is_wishlist INTEGER NOT NULL DEFAULT 0 CHECK(is_wishlist IN(0,1)), purchase_date TEXT, price_cents INTEGER CHECK(price_cents>=0), reading_status TEXT NOT NULL DEFAULT 'Unknown' CHECK(reading_status IN('Unknown','Unread','Currently reading','Read')), rating INTEGER CHECK(rating BETWEEN 1 AND 5), notes TEXT, added_date TEXT NOT NULL DEFAULT CURRENT_DATE);
CREATE INDEX collection_user ON collection_items(user_id,is_wishlist);
CREATE INDEX works_title ON works(title);
