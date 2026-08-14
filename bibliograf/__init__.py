"""Bibliography suite — generating a bibliography from an Excel sheet."""

__version__ = "0.51"

# When Excel saves our file it moves dropdown lists and conditional formatting
# into the „extLst” extension, and openpyxl on read prints to the console
# „extension is not supported and will be removed”. That is true, and exactly
# why saving notes re-creates these rules from scratch (sheet.rebuild_rules).
# The message scares the user about something already handled, so we silence it
# — only these two, by content, so as not to lose other openpyxl warnings.
import warnings as _warnings

for _msg in ("Conditional Formatting extension is not supported",
            "Data Validation extension is not supported",
            "Workbook contains no default style"):
    _warnings.filterwarnings("ignore", message=_msg, category=UserWarning,
                             module="openpyxl.*")
