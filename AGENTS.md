# opencode conventions

## Python environment
Always use the `kindle_pdf` conda environment.
First, activate the environment with `conda activate kindle_pdf`. Then run your Python scripts with `python script.py`. Do NOT install any packages, especially NEVER in the base environment. If you need to install a package in the `kindle_pdf` environment, please request the user permission to do so.

Do NOT install anything in the base environment or use pip/system python directly.

## WSL

Remember that you are running inside WSL, but I opened you inside the Windows filesystem (mnt/c/Users/santi/My Drive/DRIVE_MASTER_FOLDER/00-PROCESS/PAPERS_TO_READ). Only modify files and work within this directory. Do NOT modify any files outside of this directory.

## GitHub repo

This repo is intended to transform pdf files in a way that is easily readable for kindle. You can find the README.md file in the repo that explains the purpose of the repo and how to use it.

Before planning any changes, please read the README.md file to understand the current state of the repo and how to use it.

Then, anytime a new feature is added, or something is modified, please update the README.md file to reflect the changes.