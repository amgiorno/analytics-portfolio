-- Entire dataset is synthetic; not a real user's collection or actual published books.
INSERT INTO users VALUES (1,'Sample collector');
INSERT INTO authors VALUES (1,'Avery Sample'),(2,'Morgan Example'),(3,'Taylor Example');
INSERT INTO series VALUES (1,'The Lantern Chronicles',5),(2,'Distant Skies',3);
INSERT INTO genres VALUES (1,'Fantasy'),(2,'Science fiction'),(3,'Mystery');
INSERT INTO works VALUES
 (1,'Lantern at Dawn',1,1),(2,'Lantern at Dusk',1,2),(3,'Lantern in Winter',1,3),(4,'The Last Lantern',1,4),(5,'Lantern Beyond the Sea',1,5),
 (6,'Beyond the Blue',2,1),(7,'Stars of the North',2,2),(8,'A Far Horizon',2,3),(9,'The Clockmaker Mystery',NULL,NULL),(10,'The Glass Garden',NULL,NULL);
INSERT INTO work_authors SELECT work_id,CASE WHEN work_id<=5 THEN 1 WHEN work_id<=8 THEN 2 ELSE 3 END FROM works;
INSERT INTO work_genres SELECT work_id,CASE WHEN work_id<=5 OR work_id=10 THEN 1 WHEN work_id<=8 THEN 2 ELSE 3 END FROM works;
INSERT INTO editions(edition_id,work_id,format,pages) SELECT work_id,work_id,'Paperback',300 FROM works;
INSERT INTO editions(edition_id,work_id,format,pages) VALUES (11,1,'Hardcover',310);
INSERT INTO collection_items(item_id,user_id,edition_id,is_wishlist,purchase_date,price_cents,reading_status,rating) VALUES
 (1,1,1,0,'2026-10-01',800,'Read',4),
 (2,1,3,0,'2026-11-04',1000,'Unread',NULL),
 (3,1,5,0,'2026-12-01',1200,'Unread',NULL),
 (4,1,6,0,'2026-10-18',900,'Read',5),
 (5,1,7,0,'2026-12-05',NULL,'Currently reading',NULL),
 (6,1,9,0,'2026-12-06',600,'Unread',NULL),
 (7,1,10,0,'2026-12-07',700,'Read',4),
 (8,1,11,0,'2026-12-08',1500,'Read',4),
 (9,1,2,1,NULL,NULL,'Unread',NULL);
