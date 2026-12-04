-- PROMPT
-- Here is the structure of scientificpapers table

-- ('id', 'bigint(20) unsigned', 'NO', 'PRI', NULL, 'auto_increment'),
-- ('participant_id', 'bigint(20) unsigned', 'NO', '', NULL, ''),
-- ('title', 'text', 'NO', '', NULL, ''),
-- ('is_participant_presenting_author', 'tinyint(3) unsigned', 'NO', '', '1', ''),
-- ('primary_topic_id', 'bigint(20) unsigned', 'YES', 'MUL', NULL, ''),
-- ('secondary_topic_id', 'bigint(20) unsigned', 'YES', 'MUL', NULL, ''),
-- ('content', 'longtext', 'YES', '', NULL, ''),
-- ('thank_and_support_text', 'text', 'YES', '', NULL, ''),
-- ('submitted_at', 'datetime', 'YES', '', NULL, ''),
-- ('code', 'varchar(5)', 'YES', '', NULL, ''),
-- ('created_at', 'timestamp', 'YES', '', NULL, ''),
-- ('updated_at', 'timestamp', 'YES', '', NULL, ''),
-- ('is_participant_plenary_speaker', 'tinyint(4)', 'NO', '', '0', ''),
-- ('participant_type_id', 'bigint(20) unsigned', 'YES', 'MUL', NULL, ''),
-- ('organizer_topic_id', 'bigint(20) unsigned', 'YES', '', NULL, ''),
-- ('position', 'varchar(20)', 'YES', '', NULL, ''),
-- ('agrees_to_oral_presentation', 'tinyint(4)', 'NO', '', '0', ''),
-- ('agrees_to_elevator_speech', 'tinyint(4)', 'NO', '', '0', '');

-- I would like to compose the code field based on the primary_topic_id and the submitted_at date.
-- The primary_topic_id is a foreign key to the topics table.
-- The submitted_at date is the date and time the paper was submitted.
-- Only calculate the code for records where submitted_at is not null.
-- Group by primary_topic_id and within each group, order by submitted_at ascending  and set for the records in the group from 1 the 
-- earlier submitted_at date the lower number and the later submitted_at date the higher number.
-- The code is an integer number the number of the paper in the group.

-- first just list the code for each paper.


-- Query to list the code for each paper
SELECT
    id,
    title,
    primary_topic_id,
    submitted_at,
    ROW_NUMBER() OVER (
        PARTITION BY primary_topic_id
        ORDER BY submitted_at ASC
    ) AS code
FROM scientificpapers
WHERE submitted_at IS NOT NULL
ORDER BY primary_topic_id, submitted_at;

-- Update statement to set the code field in the database
UPDATE scientificpapers sp
JOIN (
    SELECT
        id,
        ROW_NUMBER() OVER (
            PARTITION BY primary_topic_id
            ORDER BY submitted_at ASC
        ) AS new_code
    FROM scientificpapers
    WHERE submitted_at IS NOT NULL
) ranked ON sp.id = ranked.id
SET sp.code = ranked.new_code;
