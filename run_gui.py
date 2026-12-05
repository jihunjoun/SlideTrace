"""Start the SlideTrace graphical interface: python run_gui.py"""
import sys

from slidetrace.gui import run

if __name__ == "__main__":
    sys.exit(run(sys.argv[1:]))
