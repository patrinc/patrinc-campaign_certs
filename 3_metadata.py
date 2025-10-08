import os
import datetime
import win32file
import win32con
import pywintypes

def modify_file_dates_and_author(new_date, author):
    new_timestamp = new_date.timestamp()
    pywin_time = pywintypes.Time(new_timestamp)
    current_directory = os.getcwd()
    print(f"Current directory: {current_directory}")

    for root, dirs, files in os.walk(current_directory):
        for dir_name in dirs:
            dir_path = os.path.join(root, dir_name)
            os.utime(dir_path, (new_timestamp, new_timestamp))
            print(f"Updated directory: {dir_path}")

            # Update creation time for directories
            handle = win32file.CreateFile(
                dir_path, win32con.GENERIC_WRITE, 0, None,
                win32con.OPEN_EXISTING, win32con.FILE_FLAG_BACKUP_SEMANTICS, None
            )
            win32file.SetFileTime(handle, pywin_time, pywin_time, pywin_time)
            handle.close()
        
        for file_name in files:
            file_path = os.path.join(root, file_name)
            os.utime(file_path, (new_timestamp, new_timestamp))
            print(f"Updated file: {file_path}")

            # Update creation time for files
            handle = win32file.CreateFile(
                file_path, win32con.GENERIC_WRITE, 0, None,
                win32con.OPEN_EXISTING, win32con.FILE_ATTRIBUTE_NORMAL, None
            )
            win32file.SetFileTime(handle, pywin_time, pywin_time, pywin_time)
            handle.close()

            # Update author metadata (example for text files)
            if file_path.endswith('.txt'):
                with open(file_path, 'a') as f:
                    f.write(f"\nAuthor: {author}")
                print(f"Author metadata added to: {file_path}")

    print("Modification dates and author metadata updated successfully.")

# Example usage
new_date = datetime.datetime(2025, 3, 12, 16, 0, 0)
author = "Redacted"
modify_file_dates_and_author(new_date, author)