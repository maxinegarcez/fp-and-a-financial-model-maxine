# -*- coding: utf-8 -*-
"""
Created on Thu Nov 26 03:33:59 2026

@author: maxin
"""

# ==========================================
# FIA CONSULTING TECH
# FP&A FINANCIAL MODEL
# Environment Validation
# ==========================================

import sys
import pandas as pd
import numpy as np
import openpyxl
import xlsxwriter
import matplotlib.pyplot as plt
import seaborn as sns
import plotly.express as px
import plotly.graph_objects as go
import dash
import dash_bootstrap_components as dbc
import scipy
import sklearn
import statsmodels.api as sm

print("=" * 60)
print("FIA CONSULTING TECH - FP&A PROJECT")
print("=" * 60)

print("Python version:", sys.version)
print("Python environment:", sys.executable)
print("Pandas version:", pd.__version__)
print("NumPy version:", np.__version__)

print("=" * 60)
print("SUCCESS: All libraries imported correctly!")
print("=" * 60)