__AUTHOR__ = "Mariqa Cumberbatch"
__VERSION__ = "v1.0"

import os
import shutil
import logging
import time
import json
import win32com.client
from datetime import datetime
from io import StringIO


# Logging setup
logger = logging.getLogger()

def setup_logging(log_stream):
    logging.basicConfig(
        stream=log_stream,
        format='%(asctime)s %(message)s', 
        datefmt='%d-%m-%Y %H:%M:%S',
        level=logging.DEBUG
    )

def get_current_year():
    return datetime.today().year

def copy_template_files(src, dst):
    shutil.copytree(src, dst)

def create_shortcut(src, dst):
    try:
        shell = win32com.client.Dispatch("WScript.Shell")
        shortcut = shell.CreateShortCut(dst)
        shortcut.TargetPath = src
        shortcut.save()
        print(f"Shortcut created: {dst}")
        logging.info(f"Shortcut created: {dst}")
    except Exception as e:
        print(f"Error creating shortcut: {e}")
        logging.error(f"Error creating shortcut: {e}")

def create_case_directory(year):
    """Creates the validation folder for the given year if it doesnâ€™t already exist."""
    if not os.path.isdir("path to source folder"):
        msg = f"Invalid file path: {"path to source folder"}"
        print(msg)
        logging.error(msg)
        return None

    parent_dir = os.path.join("path to source folder", str(year))

    if os.path.exists(parent_dir):
        print("WARNING: Year already exists. Please speak to Priyan or Quality Management.")
        print()
        logging.warning(f"Year folder already exists: {parent_dir}")
        return None

    try:
        copy_template_files("path_to_template_folders_to_copy", parent_dir)
        print()
        print(f"Validation directory created: \"{parent_dir}\"")
        logging.info(f"Validation directory created: \"{parent_dir}\"")
        return parent_dir
    except Exception as e:
        print(f"Error creating directory: {e}")
        logging.error(f"Error creating directory for {year}: {e}")
        return None

def main():
    log_stream = StringIO()
    setup_logging(log_stream)

    current_user = os.getlogin().lower()

    logging.info(f"Started {__VERSION__}")
    print(__VERSION__)
    print("Current Time:", time.ctime())
    logging.info("Current Time: %s", time.ctime())
    print()

    # Ask for year input
    while True:
        try:
            year = int(input("Enter Year of Validation: ").strip())
        except ValueError:
            print("Input must be a valid number.\n")
            continue

        current_year = get_current_year()
        if year > current_year:
            print("Incorrect â€” year cannot be beyond the current year.\n")
            continue

        # Create validation folder
        parent_dir = create_case_directory(year)
        if parent_dir is None:
            # Folder already exists or failed to create
            continue

        # Log file creation
        script_path = os.path.join(parent_dir, "Scripting-Logs")
        os.makedirs(script_path, exist_ok=True)

        log_file_path = os.path.join(
            script_path, 
            f"Validation Creator Script {__VERSION__} Log_{datetime.now().strftime('%d-%m-%Y_%H-%M-%S')}.txt"
        )

        with open(log_file_path, 'w') as log_file:
            log_file.write(log_stream.getvalue())

        os.startfile(parent_dir)
        print(f"\n Validation Creator Script {__VERSION__} completed successfully.")
        input("Press ENTER to exit.")
        break

if __name__ == "__main__":
    main()