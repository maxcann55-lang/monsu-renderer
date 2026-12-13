#!/usr/bin/env python3
"""Run the build + verification pipeline from this script's folder."""
import os
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
os.chdir(ROOT)
sys.exit(os.system(f'"{sys.executable}" build.py --no-generate'))
