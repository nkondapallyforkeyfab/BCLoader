try:
    import importlib
    # Below block of code checks the presence of the listed libraries. If not present, installs the packages.
    libraries = ['pandas', 'pymysql','logging','sqlalchemy','cryptography','tkinter','openpyxl']

    for library in libraries:
        try:
            importlib.import_module(library)
            print(f"{library} is already installed")
        except ImportError:
            print(f"{library} is not installed. Installing now...")
            import subprocess
            subprocess.check_call(['pip', 'install', library])
            print(f"{library} is now installed.")


    import tkinter as tk
    from tkinter import ttk, filedialog
    import pandas as pd
    from sqlalchemy import create_engine

    def get_file():
        global selected_file
        file_types = [("Excel Files", "*.xlsx"), ("CSV Files", "*.csv")]
        selected_file = filedialog.askopenfilename(filetypes=file_types)
        if selected_file:
            if selected_file.endswith('.xlsx'):
                df = pd.read_excel(selected_file)
            elif selected_file.endswith('.csv'):
                df = pd.read_csv(selected_file)
            
            # Set tree columns and headers
            tree["columns"] = list(df.columns)
            tree["show"] = "headings"
            column_width = 1050 // len(df.columns)
            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=column_width)
            
            # Clear any previous data
            for row in tree.get_children():
                tree.delete(row)
                
            # Load new data into tree (but don't show it yet)
            for index, row in df.iterrows():
                tree.insert("", tk.END, values=tuple(row))

    def clear():
        for row in tree.get_children():
            tree.delete(row)

    def close_window():
        root.destroy()

    def load():
        # Reading broadcast file and performing transformations
        close_window()
        if selected_file.endswith('.csv'):
            # Read CSV file
            data = pd.read_csv(selected_file)
        elif selected_file.endswith('.xlsx') or selected_file.endswith('.xls'):
            # Read Excel file
            data = pd.read_excel(selected_file)
        else:
            # Handle unsupported file types exception and display an error message
            print("Unsupported file format. Please provide a CSV or Excel file.")
        data.columns = data.columns.str.strip()  # trims lead and lag spaces
        data.columns = data.columns.str.replace('#','')   # Removes '#' characters from column names
        data.columns = data.columns.str.replace(' ','_')  # Replace spaces with underscores
        data.columns = data.columns.str.lower() # Makes all headers to lower case letters
        data.columns=data.columns.str.replace('Sequence','Seq') # Replaces Sequence header to Seq
        data = data.dropna(how='all') # Removes empty rows
        data = data.applymap(lambda x: x.strip() if isinstance(x, str) else x) # Removing Leading and Trailing spaces from the entire dataframe

        selected_columns = ['broadcast_date','delivery_date','prime_location','work_order','item','description','planner_family','seq','zero_level_item','qty','raymond_po']  # Field requirement
        selectedData = data[selected_columns] # Selecting the required fields from the broadcast

        #Converting Broadcast dates to min of their line items
        selectedData['broadcast_date'] = pd.to_datetime(selectedData['broadcast_date']).dt.date #Convert to datetime, then extract the date part
        min_dates = selectedData.groupby('raymond_po')['broadcast_date'].min().reset_index() #Get the minimum broadcast_date per raymond_po
        min_dates.rename(columns={'broadcast_date': 'min_broadcast_date'}, inplace=True)
        selectedData = selectedData.merge(min_dates, on='raymond_po', how='left') #Merge and assign the min date back to each row
        selectedData['broadcast_date'] = selectedData['min_broadcast_date']
        selectedData.drop(columns=['min_broadcast_date'], inplace=True)
        
        def classify_part(description):
            if 'screen' in description.lower():  # Check for presence of 'screen'
                return 'mesh part'
            elif any(c.islower() for c in description):  # Check for any lowercase letters
                return 'alteration part'
            else:  # If all uppercase and no 'screen'
                 return 'base part'
        
        # Apply the function to create a new column 'part_type'
        selectedData['part_type'] = selectedData['description'].apply(classify_part)
        # Function to consolidate the data within each work order group

        def consolidate_orders(group):
            def join_items(items, max_items=1):
                items = items.reset_index(drop=True)  # Reset index to ensure we can access by position
                return [items.iloc[i] if i < len(items) else '' for i in range(max_items)]
            
            base_parts = join_items(group.loc[group['part_type'] == 'base part', 'item'])
            alteration_parts = join_items(group.loc[group['part_type'] == 'alteration part', 'item'], max_items=3)
            mesh_parts = join_items(group.loc[group['part_type'] == 'mesh part', 'item'])
            
            consolidated = {
                'base_part': base_parts[0] if base_parts else '',
                'alteration_part_1': alteration_parts[0],
                'alteration_part_2': alteration_parts[1],
                'alteration_part_3': alteration_parts[2],
                'mesh_part': mesh_parts[0] if mesh_parts else ''
            }
            return pd.Series(consolidated)
            
        # Group by 'work_order' and apply the consolidation function
        consolidated_data = selectedData.groupby('work_order').apply(consolidate_orders).reset_index()

        # Merging consolidated data back with the original to get all fields, while avoiding duplication of work orders
        final_df = pd.merge(selectedData.drop(columns=['item', 'description', 'part_type']), consolidated_data, on='work_order', how='left').drop_duplicates('work_order')
        final_df['work_order'] = final_df['work_order'].astype(int).astype(str) # casting the work_order as int for not having the decimals and then to string for combining for uniqid
        
        def assign_color(base_part):
            try:
                if '1068036' in base_part or '1187447' in base_part:
                    if base_part[-3] != 'V': 
                        if base_part[-3] == '0':
                            return 'Raymond Black'
                        else:
                            return 'Toyota Gray'
                    else:
                        return 'Raymond Black'
                elif '1256912' in base_part:
                    if base_part[-3] in ['0', '1']:
                        return 'Raymond Black'
                    elif base_part[-3] in ['2', '3']:
                        return 'Toyota Gray'
            except Exception as e:
                raise Exception(f"Error processing base_part: {base_part}, Error: {e}")
            
        final_df['color'] = final_df['base_part'].apply(assign_color) #Color field is added
        def check_raymond_po_count(final_df):
            try:
                # Grouping by 'raymond_po' and counting the number of lines in each group
                raymond_po_counts = final_df.groupby('raymond_po').size()
                
                # Filtering out 'raymond_po' groups with count > 6
                not_qual_to_six = raymond_po_counts[raymond_po_counts != 6]
                
                # If there are any groups with count > 6, raise an exception with the problematic 'raymond_po'
                if not not_qual_to_six.empty:
                    raise Exception(f"The following PO#s do not have 6 guards in them: {not_qual_to_six.index.tolist()}")
                
                
            except Exception as e:
                print(e)
                raise
        check_raymond_po_count(final_df)
        


        # MySQL database connection details
        db_username = 'nkondapally'
        db_password = 'Limeade8CrispedEnhance!'
        db_host = '10.10.1.98'
        db_port = '3306'
        db_name = 'Production'

        # Create SQLAlchemy engine
        engine = create_engine(f'mysql+pymysql://{db_username}:{db_password}@{db_host}:{db_port}/{db_name}')

        # Append data to MySQL table
        table_name = 'broadcast_data_reach_ohg'  # Target desired table name
        sql_query = 'SELECT work_order FROM broadcast_data_reach_ohg'  
        existing_ids = pd.read_sql(sql_query, engine)['work_order'] # fetches uniqid from the database
        final_df = final_df[~final_df['work_order'].isin(existing_ids)] # Selects only those records from the broadcast sheet that doesn't exist in the database
        # Empty data exception handling
        if final_df.empty:
            raise ValueError("\nEmpty list: final_df is empty or no new data to load. Aborting the program.")
        try:
            final_df.to_sql(table_name, engine, if_exists='append', index=False)
            print("\n*************************")
            print("\nLoad Successful!!!")
            print("\n*************************")
        except Exception as e:
            print("Exception encountered: ", str(e))
        engine.dispose()

    root = tk.Tk()
    root.title("Broadcast Data Loader - Reach Over Head Guards")
    root.geometry("1200x800")
    root.configure(bg='#a28089')

    # Left frame for the buttons
    left_frame = ttk.Frame(root, style="Custom.TFrame")
    left_frame.place(x=0, y=0, width=140, height=800)

    btn_get_file = ttk.Button(left_frame, text="Get file", command=get_file, style="GetFile.TButton")
    btn_get_file.place(x = 30,y = 180)

    btn_clear = ttk.Button(left_frame, text="Clear", command=clear, style="Clear.TButton")
    btn_clear.place(x=30,y=265)

    btn_load = ttk.Button(left_frame, text="Load", command=load, style="Load.TButton")
    btn_load.place(x=30,y=350)

    # Right frame for the treeview
    right_frame = ttk.Frame(root, style="Custom.TFrame")
    right_frame.place(x=150, y=10, width=1050, height=780)

    tree = ttk.Treeview(right_frame, style="Custom.Treeview")
    tree.place(x=0, y=0, width=1040, height=780)

    # Styling
    style = ttk.Style()
    style.configure("Custom.TFrame", background="#a28089")
    style.configure("Custom.Treeview", background="#FFFFFF")
    style.configure("GetFile.TButton", background="#a7aef9")
    style.configure("Clear.TButton", background="#a7aef9")
    style.configure("Load.TButton", background="#ffbd03")

    root.mainloop()

# Prints out exceptions
except Exception as e:
    print("Load failed:\n", str(e))