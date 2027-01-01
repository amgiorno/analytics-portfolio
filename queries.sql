-- Run against schema.sql in SQLite, binding :user_id.
-- Ownership, reading and recorded spending metrics.
SELECT COUNT(*) AS owned_copies,
       SUM(CASE WHEN reading_status='Read' THEN 1 ELSE 0 END) AS read_copies,
       SUM(CASE WHEN reading_status='Unread' THEN 1 ELSE 0 END) AS unread_copies,
       COALESCE(SUM(price_cents),0)/100.0 AS recorded_spend_usd,
       COUNT(price_cents) AS priced_copies
FROM collection_items WHERE user_id=:user_id AND is_wishlist=0;
-- Genres: a multi-genre work contributes to each applicable genre.
SELECT g.name, COUNT(DISTINCT c.item_id) AS owned_copies
FROM collection_items c JOIN editions e ON e.edition_id=c.edition_id
JOIN work_genres wg ON wg.work_id=e.work_id JOIN genres g ON g.genre_id=wg.genre_id
WHERE c.user_id=:user_id AND c.is_wishlist=0 GROUP BY g.name ORDER BY owned_copies DESC;
-- Series completion: count distinct integer main volumes within known range.
SELECT s.name, s.known_volume_count,
       COUNT(DISTINCT CASE WHEN c.item_id IS NOT NULL AND w.volume_number BETWEEN 1 AND s.known_volume_count
        AND w.volume_number=CAST(w.volume_number AS INTEGER) THEN w.volume_number END) AS owned_volumes
FROM series s JOIN works w ON w.series_id=s.series_id
JOIN editions e ON e.work_id=w.work_id
LEFT JOIN collection_items c ON c.edition_id=e.edition_id AND c.user_id=:user_id AND c.is_wishlist=0
GROUP BY s.series_id;
-- Missing known main volumes by work title; actual series roster is in works.
SELECT s.name AS series,w.volume_number,w.title
FROM works w JOIN series s ON s.series_id=w.series_id
WHERE w.volume_number BETWEEN 1 AND s.known_volume_count
  AND w.volume_number=CAST(w.volume_number AS INTEGER)
  AND NOT EXISTS (
     SELECT 1 FROM editions e JOIN collection_items c ON c.edition_id=e.edition_id
     WHERE e.work_id=w.work_id AND c.user_id=:user_id AND c.is_wishlist=0
  )
ORDER BY s.name,w.volume_number;
-- Detect multiple owned copies of a work across editions.
SELECT w.title, COUNT(*) AS owned_copies
FROM collection_items c JOIN editions e ON e.edition_id=c.edition_id
JOIN works w ON w.work_id=e.work_id
WHERE c.user_id=:user_id AND c.is_wishlist=0 GROUP BY w.work_id HAVING COUNT(*)>1;
