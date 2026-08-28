#!/usr/bin/env python
"""Check the master file to see if it matches the 33-row structure."""

import os
import sys
sys.path.insert(0, os.getcwd())

import pandas as pd
from database import DB_CONFIG, db_fetchone

try:
    # Get the master file path from the database
    settings = db_fetchone("SELECT master_file_path FROM organization_settings WHERE id = 1")
    
    if settings and settings['master_file_path'] and os.path.exists(settings['master_file_path']):
        master_path = settings['master_file_path']
        print(f"Master file: {master_path}\n")
        
        master_df = pd.read_parquet(master_path)
        print(f"Master file shape: {master_df.shape}")
        print(f"Master file columns: {len(master_df.columns)}")
        
        # Check for employee IDs
        id_cols = [c for c in master_df.columns if 'code' in str(c).lower() or 'id' in str(c).lower() or 'emp' in str(c).lower()]
        if id_cols:
            print(f"\nPotential ID columns: {id_cols}")
            print(f"Sample codes from first column: {master_df[id_cols[0]].head(5).tolist()}")
    else:
        print("Master file not found in settings")
except Exception as e:
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
