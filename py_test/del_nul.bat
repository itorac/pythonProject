@echo off
REM WARNING: This script forcefully deletes files and directories without confirmation.
REM Usage: del_nul.bat "path_to_delete"
REM It uses \\?\ prefix for Windows long path support.
REM Use with extreme caution!

DEL /F /A /Q \\?\%1
RD /S /Q \\?\%1