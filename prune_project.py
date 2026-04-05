import os
import shutil

def prune():
    # 1. Folders that are safe to delete (they auto-generate)
    folders_to_remove = [
        '__pycache__', 
        '.pytest_cache', 
        'env', 
        'venv', 
        '.venv', 
        '.git'  # Only remove .git if you aren't using GitHub for deployment
    ]
    
    # 2. Files that are just bloat
    files_to_remove = ['.pyc', '.pyo', '.DS_Store', 'logfile.log']

    count_f = 0
    count_d = 0

    for root, dirs, files in os.walk(".", topdown=False):
        # Remove junk files
        for name in files:
            if any(name.endswith(ext) for ext in files_to_remove):
                os.remove(os.path.join(root, name))
                count_f += 1
        
        # Remove junk folders
        for name in dirs:
            if name in folders_to_remove:
                shutil.rmtree(os.path.join(root, name))
                count_d += 1

    print(f"Done! Removed {count_d} folders and {count_f} files.")
    print("Your project is now ready for PythonAnywhere.")

if __name__ == "__main__":
    prune()