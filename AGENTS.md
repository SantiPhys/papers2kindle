# opencode conventions

## Python environment
Always use the `kindle_pdf` conda environment.
First, activate the environment with `conda activate kindle_pdf`. Then run your Python scripts with `python script.py`. Do NOT install any packages, especially NEVER in the base environment. If you need to install a package in the `kindle_pdf` environment, please request the user permission to do so.

Do NOT install anything in the base environment or use pip/system python directly.

Remember that you are running inside WSL, but I opened you inside the Windows filesystem (mnt/c/Users/santi/My Drive/DRIVE_MASTER_FOLDER/00-PROCESS/PAPERS_TO_READ). Only modify files and work within this folder. Do NOT modify any files outside of this folder.