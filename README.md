# DMVLab
Repo containing scripts to automate data collection efforts for the DMV Lab
Overall, the pipeline is built in modules.
* The numerated files (e.g., `DMV_1_...`, `DMV_4_...`) are main scripts, while the scripts titled in lowercaps (e.g., `agentic.py`) are working scripts that the main scripts call.
* Essentially, the main scripts serve as user interfaces (UI) that human users interact with (they are easier to read and help users navigate the process). The working scripts are those being called and run in the background, making the process happen. 
