#!/usr/bin/env python3
import subprocess
import sys
import os

os.chdir(os.path.dirname(__file__) or '.')

# Run the comparison script directly - user will enter month when prompted
subprocess.run([sys.executable, 'compare_products_interactive.py'])
