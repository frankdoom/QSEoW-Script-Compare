# QSEoW-Script-Compare
Parametric PowerShell script that connects to Qlik Sense Enterprise via Qlik-CLI, exports two apps without data, decompresses Zlib streams from the .qvf files to extract their load scripts as .qvs files, and compares them line-by-line (ignoring blank lines), generating a sorted text diff report with line numbers.

Prerequisites:
* Qlik-CLI version 1.23.1 or newer (tested)
