# -------------------------------------------------------------------------------
# Name:         Obligation_Report_Script.py
#
# Purpose:      Automate the initial workflow of creating the obligation reports
#
# Author:       Yazeed S. Alrashdi (Planning Deprt. @RVCOG)
#
# Created:      11/11/24
# Updated:      11/19/24, 11:48
#
# Version:      20241111-001
#
# GISPD.com PROPRIETARY AND CONFIDENTIAL
# Unpublished material - all rights reserved under the
# Copyright Laws of the United States.
#
#
# For additional information, please write to gisadmin@rvcog.org.
# -------------------------------------------------------------------------------

 
import pandas as pd
# from matplotlib import pyplot as plt
# import numpy as np
import os


# function that will create the folder template for the obligation report

def oblig_folder_temp(oblig_year, mpo_dirs):
   """This function create an emty folder template to hold the outputs of the obligation 
   report analysis"""
   try:
     # List of subdirectories to create
    annual_listing_folder_temp = [
        fr'{oblig_year}',
        fr'{oblig_year}\Draft',
        fr'{oblig_year}\Final',
        fr'{oblig_year}\FromOthers',
        fr'{oblig_year}\FromOthers\ODOT',
        fr'{oblig_year}\Misc'
    ]
    
    # iterate over each directory
    for mpo_dir in mpo_dirs:
        
        # Create the nested directories
        for fld in annual_listing_folder_temp:
            path = os.path.join(mpo_dir, fld)
            os.makedirs(path, exist_ok=True)
    
    print('New Annual Listing Folder was created successfully.')

   except Exception as e:
      print("The error is: ", e)

def obligation_report_analysis(oblig_year, odot_oblig_report_path, mrmpo_dir, rvmpo_dir, out_oblig_reports_paths):
  """This function cleans, analyzes and parces ODOT Obligation Report for the entier State and produces new excel fileswith the necessary information for both RVMPO & MRMPO Obligation Reports"""
  try:
      print("Running script...")

       #create pandas dataframe
      pd.read_excel(odot_oblig_report_path, index_col='Project Number')
       # create a new df with filtered columns 
      odot_report_df = pd.read_excel(odot_oblig_report_path)[['Project Number', 'Recipient Project Number', 
                                       'Project Title', 'Improvement Type Description','FY Obligations Amount',
                                       'FMIS Transaction Date', 'Urbanized Area Description']
                                     ]
       # Ensure the Date column is in datetime format
      odot_report_df['FMIS Transaction Date']= pd.to_datetime(odot_report_df['FMIS Transaction Date'])
       # Filter for the obligation year of the report and the specified urbanized areas
      mpos_obligation_df = odot_report_df[odot_report_df['Urbanized Area Description'].isin(['Grants Pass, OR', 'Medford, OR'])
                                    & (odot_report_df['FMIS Transaction Date'].dt.year == int(oblig_year))
                                    ]
      
      def check_transaction_date(df, year):
        """This functions checks the transaction date on the odot report"""
        return all(date.year == int(year) for date in df['FMIS Transaction Date'].unique())

      # double check the obligation transaction year
      if check_transaction_date(df=mpos_obligation_df, year=oblig_year):
        # Continue with the function
        print(f"Obligation Year checks out, {oblig_year}.")
        pass
      else:
        # Handle the case where the condition is not met
        print("Obligation Year DOES NOT checks out.")
        pass
      # Create Deoblegated Projects df
      ## Deobligated Projects are projects with negative or zero cost in the 'FY Obligations Amount' 
      deobligated_projects = mpos_obligation_df[mpos_obligation_df['FY Obligations Amount'] <= 0]\
                            .sort_values(by='Urbanized Area Description')
      # Create Oblegated Projects df
      ## Obligated Projects are projects with positive cost to them (Not negative or zero) in 'FY Obligations Amount'. 

      obligated_projects = mpos_obligation_df[mpos_obligation_df['FY Obligations Amount'] > 0].sort_values(by='Urbanized Area Description')
      # obligated_projects

      # Custom aggregation function to concatenate with separator in 'Improvement Type Description' column
      def concat_with_separator(series):
          return ' - '.join(series)

      # obligated_projects_grouped
      obligated_projects_grouped = obligated_projects.groupby('Project Number').agg({'Recipient Project Number':'first',
                                                                                    'Project Title':'first',
                                                                                    'Improvement Type Description':concat_with_separator,
                                                                                    'FY Obligations Amount':'sum',
                                                                                    'Urbanized Area Description':'first'})\
                                                                                .sort_values(by='Urbanized Area Description')

      # Rename Columns
      obligated_projects_grouped = obligated_projects_grouped.rename(columns={'Project Number':'FHWA Project Number',
                                                                            'Recipient Project Number':'ODOT Project Number',
                                                                            'Improvement Type Description':'Project Phase',
                                                                            'FY Obligations Amount':'FFY 2024 Obligated'})

      # create rvmpo & mrmpo df
      mrmpo_obligated_projects = obligated_projects_grouped[obligated_projects_grouped['Urbanized Area Description'] == 'Grants Pass, OR']
      rvmpo_obligated_projects = obligated_projects_grouped[obligated_projects_grouped['Urbanized Area Description'] == 'Medford, OR']

      # export dataframes to excel
      for path in out_oblig_reports_paths:
          # Ensure path ends with .xlsx
          if not path.endswith('.xlsx'):
              path += '.xlsx'
          with pd.ExcelWriter(path) as writer:
              mpos_obligation_df.to_excel(writer, sheet_name=f'{oblig_year} MPOs Obligation Report')
              obligated_projects.to_excel(writer, sheet_name=f'{oblig_year} MPOs Obligated Projects')
              mrmpo_obligated_projects.to_excel(writer, sheet_name=f'{oblig_year} MRMPO Obligated Projects')
              rvmpo_obligated_projects.to_excel(writer, sheet_name=f'{oblig_year} RVMPO Obligated Projects')
              deobligated_projects.to_excel(writer, sheet_name=f'{oblig_year} MPOs Deobligated Projects')
  except Exception as e:
      print("The error is: ", e)

  print("Finished running clip script.")
      
      
#Example on how to run the script 
if __name__ == "__main__":
  obligation_year = '2024' # change this based on the Obligation year.
  fld_template_paths = [r"MRMPO-FLD-PATH", 
                          r"RVMPO-FLD-PATH"]
  odot_oblig_report_path = r"Obligation-table.xlsx" #change this path to the new one.
  mrmpo_dir = r"MRMPO-DIR-PATH"
  rvmpo_dir = r"RVMPO-DIR-PATH" 
  out_oblig_report_path = [fr"MRMPO-FLD-PATH\{obligation_year}\Draft\MPOs Obligation Reports",
                        fr"RVMPO-FLD-PATH\{obligation_year}\Draft\MPOs Obligation Reports"]

  oblig_folder_temp(oblig_year='2024', mpo_dirs=fld_template_paths)
  obligation_report_analysis(oblig_year=obligation_year, odot_oblig_report_path=odot_oblig_report_path, mrmpo_dir=mrmpo_dir,
                              rvmpo_dir=rvmpo_dir, out_oblig_reports_paths=out_oblig_report_path)
