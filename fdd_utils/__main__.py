"""`python -m fdd_utils --help` lists the commands; `python -m fdd_utils demo` needs no key and no model."""
import sys

from .cli import main

sys.exit(main())
