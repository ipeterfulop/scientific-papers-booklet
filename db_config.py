import os


def get_database_credentials():
    """
    Retrieves database credentials from environment variables with SCPAPER_ prefix.
    
    Returns a tuple of (username, password, host, port, database).
    Falls back to default values if environment variables are not set.
    
    Returns:
        tuple: (username, password, host, port, database)
    """
    username = os.getenv("SCPAPER_USERNAME", "papers_user")
    password = os.getenv("SCPAPER_PASSWORD", "your_password_here")
    host = os.getenv("SCPAPER_HOST", "localhost")
    port_str = os.getenv("SCPAPER_PORT", "3306")
    database = os.getenv("SCPAPER_DATABASE", "scientificpapersmgr")
    
    # Convert port to integer
    port = int(port_str)
    
    return (username, password, host, port, database)

    
    # generate the export statements to set values for these env vars in CLI
    # Example shell export commands for setting database environment variables:
    # export SCPAPER_USERNAME="scpaper_reader_remote"
    # export SCPAPER_PASSWORD="Kj9mQx52pLny7vRz"
    # export SCPAPER_HOST="hiro.info.hu"
    # export SCPAPER_PORT="3306"
    # export SCPAPER_DATABASE="abstractsubmission2026"