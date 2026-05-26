import sys

from excel_cleanup_report.main import main as cli_main
from excel_cleanup_report.gui import main as gui_main


if __name__ == "__main__":
    if "--gui" in sys.argv:
        sys.argv.remove("--gui")
        gui_main()
    else:
        cli_main()
        