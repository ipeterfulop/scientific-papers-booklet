-- Create read-only user for abstractsubmission2026 database
-- User: scpaper_reader_remote
-- Password: ***** (change this after creation for security)

-- Create the user (accessible from any host)
CREATE USER 'scpaper_reader_remote'@'%' IDENTIFIED BY '*****';

-- Grant SELECT privileges on all tables in the abstractsubmission2026 database
GRANT SELECT ON abstractsubmission2026.* TO 'scpaper_reader_remote'@'%';

-- Apply the changes
FLUSH PRIVILEGES;

-- Verify the user was created (optional - for testing)
-- SELECT User, Host FROM mysql.user WHERE User = 'scpaper_reader_remote';
-- SHOW GRANTS FOR 'scpaper_reader_remote'@'%';
