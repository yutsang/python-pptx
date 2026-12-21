#!/usr/bin/env python3
"""FDD Agent 2.0 from the command line. `python fdd_agent.py --help` lists the commands; `python fdd_agent.py demo` needs no key and no model."""
import sys

from fdd_agentic.cli import main

if __name__ == "__main__":
    sys.exit(main())
