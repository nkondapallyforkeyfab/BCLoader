try: # Complete code runs in try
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

    import pandas as pd
    from sqlalchemy import create_engine
    import tkinter as tk
    from tkinter import filedialog, ttk

    # Below block of code is used to select the the file and get the file path 
    #file_path = ''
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


    def close_window():
        root.destroy()

    def clear():
        for row in tree.get_children():
            tree.delete(row)

    def load_data():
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
        #data.columns=data.columns.str.replace('Sequence','Seq') # Replaces Sequence header to Seq
        data = data.dropna(how='all') # Removes empty rows
        data = data.applymap(lambda x: x.strip() if isinstance(x, str) else x) # Removing Leading and Trailing spaces from the entire dataframe

        selected_columns = ['supplier','delivery_date','prime_location','work_order','item','planner_family','sequence','zero_level_item','order_qty','rack','fas_build_date','po']  # Field requirement
        selectedData = data[selected_columns] # Selecting the required fields from the broadcast
        #selectedData['work_order'] = selectedData['work_order'].astype(int).astype(str) # casting the work_order as int for not having the decimals and then to string for combining for uniqid
        #selectedData['po'] = selectedData['po'].astype(int).astype(str) # casting the raymond_po as int for not having the decimals and then to string for combining for uniqid
        selectedData['uniqid'] = selectedData['work_order'].astype(str) + '-' + selectedData['item'].astype(str)+'-'+selectedData['po'].astype(str)  # Creating a unique identifier of the record for preventing re loading of the same sheet
        #print(selectedData)

        # MySQL database connection details
        db_username = 'nkondapally'
        db_password = 'Limeade8CrispedEnhance!'
        db_host = '10.10.1.98'
        db_port = '3306'
        db_name = 'Production'

        # Create SQLAlchemy engine
        engine = create_engine(f'mysql+pymysql://{db_username}:{db_password}@{db_host}:{db_port}/{db_name}')

        # Append data to MySQL table
        table_name = 'broadcast_data_mu'  # Target desired table name
        sql_query = 'SELECT uniqid FROM broadcast_data'  
        existing_ids = pd.read_sql(sql_query, engine)['uniqid'] # fetches uniqid from the database
        selectedData = selectedData[~selectedData['uniqid'].isin(existing_ids)] # Selects only those records from the broadcast sheet that doesn't exist in the database
        # Empty data exception handling
        if selectedData.empty:
            raise ValueError("\nEmpty list: selectedData is empty or no new data to load. Aborting the program.")
        try:
            selectedData.to_sql(table_name, engine, if_exists='append', index=False)
            print("\n*************************")
            print("\nLoad Successful!!!")
            print("\n*************************")
        except Exception as e:
            print("Exception encountered: ", str(e))
        engine.dispose()

    root = tk.Tk()
    root.title("Broadcast Data Loader - Raymond Greene & Syracuse")
    root.geometry("1200x800")
    root.configure(bg='#dc2430')

    # Left frame for the buttons
    left_frame = ttk.Frame(root, style="Custom.TFrame")
    left_frame.place(x=0, y=0, width=140, height=800)

    btn_get_file = ttk.Button(left_frame, text="Get file", command=get_file, style="GetFile.TButton")
    btn_get_file.place(x = 30,y = 180)

    btn_clear = ttk.Button(left_frame, text="Clear", command=clear, style="Clear.TButton")
    btn_clear.place(x=30,y=265)

    btn_load = ttk.Button(left_frame, text="Load", command=load_data, style="Load.TButton")
    btn_load.place(x=30,y=350)

    # Right frame for the treeview
    right_frame = ttk.Frame(root, style="Custom.TFrame")
    right_frame.place(x=150, y=10, width=1050, height=780)

    tree = ttk.Treeview(right_frame, style="Custom.Treeview")
    tree.place(x=0, y=0, width=1040, height=780)

    # Styling
    style = ttk.Style()
    style.configure("Custom.TFrame", background="#dc2430")
    style.configure("Custom.Treeview", background="#FFFFFF")
    style.configure("GetFile.TButton", background="#a7aef9")
    style.configure("Clear.TButton", background="#a7aef9")
    style.configure("Load.TButton", background="#ffbd03")

    root.mainloop()

# Prints out exceptions
except Exception as e:
    print("Load failed:\n", str(e))


