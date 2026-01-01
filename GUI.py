import tkinter as tk
from tkinter import ttk
from tkinter import filedialog
import os
import re
from tkinter import scrolledtext
from googletrans import Translator


class FileProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Corpus Parallel Generator")

        # Calculate center position
        window_width = 700
        window_height = 500
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        x = (screen_width // 2) - (window_width // 2)
        y = (screen_height // 2) - (window_height // 2)

        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")

        root.attributes('-zoomed', True)

        # Variables to store selected file paths
        self.primary_file_path = tk.StringVar()
        self.secondary_file_path = tk.StringVar()

        # Frames
        top_frame = tk.Frame(self.root)
        top_frame.pack(pady=10)
        
        #bottom_frame = tk.Frame(self.root)
        #bottom_frame.pack(pady=20)

        # Labels
        #self.primary_label = tk.Label(top_frame, text="Primary File:")
        #self.primary_label.grid(row=0, column=0, padx=10)

        #self.secondary_label = tk.Label(top_frame, text="Secondary File:")
        #self.secondary_label.grid(row=0, column=1, padx=10)

        # Entry widgets to display selected file paths
        self.primary_entry = tk.Entry(top_frame, textvariable=self.primary_file_path, width=30)
        self.primary_entry.grid(row=1, column=0, padx=10)
        self.primary_entry.config(state='readonly')

        self.secondary_entry = tk.Entry(top_frame, textvariable=self.secondary_file_path, width=30)
        self.secondary_entry.grid(row=1, column=1, padx=10)
        self.secondary_entry.config(state='readonly')

        # Buttons to browse for files
        self.primary_button = tk.Button(top_frame, text="Primary Text", command=self.select_primary_file)
        self.primary_button.grid(row=2, column=0, pady=10, padx=10)

        self.secondary_button = tk.Button(top_frame, text="Secondary Text", command=self.select_secondary_file)
        self.secondary_button.grid(row=2, column=1, pady=10, padx=10)


        middle_frame = tk.Frame(self.root)
        middle_frame.pack(pady=10)


        # Buttons for trim and equalize
        self.trim_1_button = tk.Button(middle_frame, text="Trim", command=self.chapter_cut_1)
        self.trim_1_button.grid(row=0, column=0, padx=10)

        self.trim_2_button = tk.Button(middle_frame, text="Trim", command=self.chapter_cut_2)
        self.trim_2_button.grid(row=0, column=2, padx=10)

        self.trim_3_button = tk.Button(middle_frame, text="Trim", command=self.paragraph_cut_1)
        self.trim_3_button.grid(row=1, column=0, padx=10)

        self.trim_4_button = tk.Button(middle_frame, text="Trim", command=self.paragraph_cut_2)
        self.trim_4_button.grid(row=1, column=2, padx=10)

        self.trim_5_button = tk.Button(middle_frame, text="Trim", command=self.line_cut_1)
        self.trim_5_button.grid(row=2, column=0, padx=10)

        self.trim_6_button = tk.Button(middle_frame, text="Trim", command=self.line_cut_2)
        self.trim_6_button.grid(row=2, column=2, padx=10)

        # Labels to display length after trim
        self.trim_1_length_label = tk.Label(middle_frame, text="Chapters : 0")
        self.trim_1_length_label.grid(row=0, column=1, padx=10)

        self.trim_2_length_label = tk.Label(middle_frame, text="Chapters : 0")
        self.trim_2_length_label.grid(row=0, column=3, padx=10)

        self.trim_3_length_label = tk.Label(middle_frame, text="Paragraphs : 0")
        self.trim_3_length_label.grid(row=1, column=1, padx=10)

        self.trim_4_length_label = tk.Label(middle_frame, text="Paragraphs : 0")
        self.trim_4_length_label.grid(row=1, column=3, padx=10)

        self.trim_5_length_label = tk.Label(middle_frame, text="Lines : 0")
        self.trim_5_length_label.grid(row=2, column=1, padx=10)

        self.trim_6_length_label = tk.Label(middle_frame, text="Lines : 0")
        self.trim_6_length_label.grid(row=2, column=3, padx=10)
      
        # not a trim button
        self.trim_7_length_label = tk.Label(middle_frame, text="Line Difference : 0")
        self.trim_7_length_label.grid(row=3, column=0, padx=10)

        # Button frame for generate and swap buttons
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=10)

        # Generate button
        self.generate_button = tk.Button(button_frame, text="Generate", command=self.generate)
        self.generate_button.grid(row=0, column=0, padx=10)

        # Swap button
        self.swap_button = tk.Button(button_frame, text="<-->", command=self.swap_trees)
        self.swap_button.grid(row=1, column=0, padx=10)

        # Create a frame to hold the treeviews and button
        tree_frame = tk.Frame(self.root)
        tree_frame.pack_propagate(False)
        tree_frame.pack(expand=True, fill='both')

        # Create the first Treeview widget
        self.treeview1 = ttk.Treeview(tree_frame)
        self.treeview1.pack(side='left', expand=True, fill='both')

        # Create the second Treeview widget
        self.treeview2 = ttk.Treeview(tree_frame)
        self.treeview2.pack(side='left', expand=True, fill='both')

        # Define the columns for the first Treeview
        self.treeview1['columns'] = ('Value',)
        self.treeview1.column("#0", width=200, minwidth=200, stretch=tk.NO)
        self.treeview1.column("Value", anchor=tk.W, width=100)
        self.treeview1.heading("#0", text="Key", anchor=tk.W)
        self.treeview1.heading("Value", text="Value", anchor=tk.W)

        # Define the columns for the second Treeview
        self.treeview2['columns'] = ('Value',)
        self.treeview2.column("#0", width=150, minwidth=150, stretch=tk.NO)
        self.treeview2.column("Value", anchor=tk.W, width=150)
        self.treeview2.heading("#0", text="Key", anchor=tk.W)
        self.treeview2.heading("Value", text="Value", anchor=tk.W)

        # Example dictionaries

        self.data1 = {}
        self.data2 = {}

        # Populate the Treeview widgets with the initial dictionary data
        self.populate_treeview(self.treeview1, '', self.data1)
        self.populate_treeview(self.treeview2, '', self.data2)

        # Bind right-click event to the Treeviews
        self.treeview1.bind("<Button-3>", self.show_context_menu)
        self.treeview1.bind("<Button-1>", self.unshow_context_menu)  

        self.treeview2.bind("<Button-3>", self.show_context_menu)

        #self.frame.bind("<Button-3>", self.show_context_menu)
        
        self.treeview1.bind("<<TreeviewSelect>>", self.on_treeview_select)

        # Create context menu
        #self.create_context_menu()

        self.dictionary_content = {
            "key1": "value1",
            "key2": "value2",
            "key3": "value3",
            "key4": "value4",
        }
# Create a frame to hold the text editor
        frame = tk.Frame(root)
        frame.pack_propagate(False) #This allowed the 6th frame to show up at last
        frame.pack(fill=tk.BOTH, expand=True, pady=0)

# Divide the frame into two parts vertically
        frame_left = tk.Frame(frame)

        frame_left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        frame_right = tk.Frame(frame)

        frame_right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

# Create text widgets for left and right frames
        self.text_widget_left = scrolledtext.ScrolledText(frame_left, wrap=tk.WORD)
        self.text_widget_left.pack(fill=tk.BOTH, expand=True)

        self.text_widget_right = scrolledtext.ScrolledText(frame_right, wrap=tk.WORD)
        self.text_widget_right.pack(fill=tk.BOTH, expand=True)


        #self.populate_text_editor(self.text_widget_left, self.dictionary_content)
        #self.populate_text_editor(self.text_widget_right, self.dictionary_content) 

        #self.populate_text_editor(self.text_widget_left, self.dictionary_content)
        #self.populate_text_editor(self.text_widget_right, self.dictionary_content) 


        self.text_widget_left.bind("<Button-3>", self.show_context_menu_editor)
        self.text_widget_left.bind("<Button-1>", self.unshow_context_menu_editor)

        self.create_context_menu()

        self.translator = Translator()

        # Create translator frame
        translator_frame = tk.Frame(self.root, padx=0, pady=0)
        translator_frame.pack_propagate(False) 
        translator_frame.pack(fill=tk.BOTH, expand=True)

        # Create left and right sub-frames within the translator frame
        self.left_frame = tk.Frame(translator_frame, padx=10, pady=0)
        self.left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.right_frame = tk.Frame(translator_frame, padx=10, pady=0)
        self.right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Left side widgets
        self.left_text = tk.Text(self.left_frame, width=80, height=5)
        self.left_text.pack(padx=5, pady=5, side=tk.TOP)

        #self.left_lang_label = tk.Label(self.left_frame, text="Select Language:")
        #self.left_lang_label.pack(padx=5, pady=0, anchor=tk.W)

        self.left_lang_var = tk.StringVar()
        self.left_lang_dropdown = ttk.Combobox(self.left_frame, textvariable=self.left_lang_var)
        self.left_lang_dropdown['values'] = ['en', 'fr', 'es', 'de']  # Example languages, you can customize
        self.left_lang_dropdown.pack(padx=5, pady=0)

        self.left_lang_dropdown.set('en')

        self.left_translate_button = tk.Button(self.left_frame, text="Translate",
                                               command=lambda: self.translate_text(self.text_widget_left, self.left_text, self.left_lang_var))
        self.left_translate_button.pack(padx=5, pady=0)
  
        # Right side widgets
        self.right_text = tk.Text(self.right_frame, width=80, height=5)
        self.right_text.pack(padx=5, pady=5, side=tk.TOP)

        #self.right_lang_label = tk.Label(self.right_frame, text="Select Language:")
        #self.right_lang_label.pack(padx=5, pady=(10, 5), anchor=tk.W)

        self.right_lang_var = tk.StringVar()
        self.right_lang_dropdown = ttk.Combobox(self.right_frame, textvariable=self.right_lang_var)
        self.right_lang_dropdown['values'] = ['en', 'fr', 'es', 'de']  # Example languages, you can customize
        self.right_lang_dropdown.pack(padx=5, pady=0)

        self.right_translate_button = tk.Button(self.right_frame, text="Translate",
                                                command=lambda: self.translate_text(self.right_text, self.right_lang_var))
        self.right_translate_button.pack(padx=5, pady=0)

 
        self.treeview1.bind("<<TreeviewSelect>>", self.on_treeview_select)


    def get_selected_item_path(self, item):
        path = []
        while item:
            path.insert(0, self.treeview1.item(item, 'text'))
            
            item = self.treeview1.parent(item)
            print(type(path))
            print(path)
        return path

    def translate_text(self, text_widget, text_out, lang_var):
        text = text_widget.get("1.0", tk.END).strip()
        if text:
            lang = lang_var.get()
            translated = self.translator.translate(text, dest=lang)
            translated_text = translated.text
            text_out.delete("1.0", tk.END)
            text_out.insert(tk.END, translated_text)

    def on_treeview_select(self, event):
        # Call populate_text_editor with a text_widget and a sample dictionary
        self.populate_text_editor(self.text_widget_left, {'sample_key': 'sample_value'})
        selected_item = self.treeview1.selection()
        if selected_item:
            path = self.get_selected_item_path(selected_item[0])
            print("Selected path:", path)

    def populate_text_editor(self, text_widget, dictionary_content):
        text_widget.delete('1.0', tk.END)  # Clear previous content
        display_selection = self.treeview1.selection()
        for item in display_selection:
            selection_value = self.treeview1.item(item, 'values')
            #self.dictionary_content = display_selection        
            text_widget.insert(tk.END, f"{selection_value}\n")
            #print(f"{selection_value}\n")

        #for key, value in dictionary_content.items():
            #pass     
           #text_widget.insert(tk.END, f"{key}: {value}\n")

#self.treeview1.selection()

    def create_context_menu(self):
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="Merge with previous", command=self.merge_previous)
        self.context_menu.add_command(label="Merge with next", command=self.merge_next)
        self.context_menu.add_command(label="Delete", command=self.delete_item)
        #self.context_menu.add_command(label="Translate", command=self.translate_item)
     
        self.context_menu2 = tk.Menu(self.root, tearoff=0)
        self.context_menu2.add_command(label="Split", command=self.split_item)

    def show_context_menu(self, event):
        # Select the item under the cursor
        treeview = event.widget
        item_id = treeview.identify_row(event.y)
        if item_id:
            treeview.selection_set(item_id)
            self.context_menu.post(event.x_root, event.y_root)

    def unshow_context_menu(self, event) :
        self.context_menu.unpost()

    def show_context_menu_editor(self, event):
        # Select the item under the cursor
        #treeview = event.widget
        #item_id = treeview.identify_row(event.y)
        #if item_id:
            #treeview.selection_set(item_id)
            self.context_menu2.post(event.x_root, event.y_root)

    def unshow_context_menu_editor(self, event):
        self.context_menu2.unpost()

    def merge_previous(self):

        selected_text = self.text_widget_left.get(tk.SEL_FIRST, tk.SEL_LAST)
        selected_item = self.treeview1.selection()# or self.treeview2.selection()
        print(selected_item[-1])
        
        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview1# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]

            # Logic to split item
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            #the index of the selection

            # Implement your split logic here
            
            if selected_text in str(item_values):
                
                if selected_text == "," :
                    print("Good")
                
                #to save the address of the item that is split because we'll add +1 from there
                
                #keys = list(self.data1[self.file_name_1].keys())
                #keys = list(item_text)

                keys = self.get_selected_item_path(selected_item[0])
                print("Keys are : " +  str(keys))
                #print(keys)
                length_selection = len(keys)
                print(length_selection)

                #print(length)

                #index = keys.index(item_text)
                #print(index)
                
                
                if length_selection == 2:
                    print("length = 2")
                
                    length = len(self.data1[self.file_name_1])
                    index = keys[1]


                    split_list = self.data1[self.file_name_1][item_text]
                    split_list_2 = self.data1[self.file_name_1][index]
                    merged_item = {index - 1 : split_list+split_list_2}
                    print(merged_item)
                    

                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length")

                        self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i-1]

                    self.data1[self.file_name_1].update(split_dict)
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)


                if length_selection == 3:
                    print("length = 3")
                    allo = int(keys[1])
                    length = len(self.data1[self.file_name_1][allo])
                    print(length)
                    index = int(keys[2])


                    #print(self.data1[self.file_name_1][keys].keys())
                    #length = type(self.data1[self.file_name_1][item_text].keys())
                    print(self.data1[self.file_name_1][allo])
                    #index = keys[2]
                    
                    split_list = self.data1[self.file_name_1][allo][item_text].split(selected_text)
                    split_dict = {str(index) : split_list[0], str(index + 1) :  split_list[1]}
                    

                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)

                        self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                    self.data1[self.file_name_1][allo].update(split_dict)
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)
        
                if length_selection == 4:
                    print("length = 4")
                    allo = int(keys[1])
                    sentences = keys[2]
                    length = len(self.data1[self.file_name_1][allo][sentences])
                    print(length)
                    index = int(keys[2])

                    #print(self.data1[self.file_name_1][keys].keys())
                    #length = type(self.data1[self.file_name_1][item_text].keys())
                    print(self.data1[self.file_name_1][allo][sentences])
                    #index = keys[2]
                    
                    split_list = self.data1[self.file_name_1][allo][sentences][item_text].split(selected_text)
                    split_dict = {str(index) : split_list[0], str(index + 1) :  split_list[1]}
                    
                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)

                        self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                    self.data1[self.file_name_1][allo].update(split_dict)
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)


        def merge_next(self):
            pass

        def merge_items(self):
            selected_item = self.treeview1.selection() or self.treeview2.selection()
            if selected_item:
                # Get the selected Treeview and item
                treeview = self.treeview1 if selected_item[0] in self.treeview1.get_children() else self.treeview2
                item_id = selected_item[0]
                print(item_id)
                print(type(item_id))
                print(self.treeview1.get_children())
                
                # Logic to merge items
                item_text = treeview.item(item_id, 'text')
                item_values = treeview.item(item_id, 'values')
                
                # Implement your merge logic here
                print(f"Merge item: {item_text} with values: {item_values}")

        def split_item(self):
     
            selected_text = self.text_widget_left.get(tk.SEL_FIRST, tk.SEL_LAST)
            selected_item = self.treeview1.selection()# or self.treeview2.selection()
            print(selected_item[-1])
            
            if selected_item:
                # Get the selected Treeview and item
                treeview = self.treeview1# if selected_item[0] in self.treeview1.get_children() else self.treeview2
                item_id = selected_item[0]

                # Logic to split item
                item_text = treeview.item(item_id, 'text')
                item_values = treeview.item(item_id, 'values')
                
                #the index of the selection

                # Implement your split logic here
                
                if selected_text in str(item_values):
                    
                    if selected_text == "," :
                        print("Good")
                    
                    #to save the address of the item that is split because we'll add +1 from there
                    
                    #keys = list(self.data1[self.file_name_1].keys())
                    #keys = list(item_text)

                    keys = self.get_selected_item_path(selected_item[0])
                    print("Keys are : " +  str(keys))
                    #print(keys)
                    length_selection = len(keys)
                    print(length_selection)

                    #print(length)

                    #index = keys.index(item_text)
                    #print(index)
                    
                    
                    if length_selection == 2:
                        print("length = 2")
                    
                        length = len(self.data1[self.file_name_1])
                        index = keys[1]
                        split_list = self.data1[self.file_name_1][item_text].split(selected_text)
                        split_dict = {index : split_list[0], index + 1 :  split_list[1]}
                        

                        for i in range(length+1, index + 1, -1 ):
                            print(i)
                            print("Length")

                            self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i-1]

                        self.data1[self.file_name_1].update(split_dict)
                        self.clear_treeview(self.treeview1)
                        self.populate_treeview(self.treeview1, '', self.data1)


                    if length_selection == 3:
                        print("length = 3")
                        allo = int(keys[1])
                        length = len(self.data1[self.file_name_1][allo])
                        print(length)
                        index = int(keys[2])


                        #print(self.data1[self.file_name_1][keys].keys())
                        #length = type(self.data1[self.file_name_1][item_text].keys())
                        print(self.data1[self.file_name_1][allo])
                        #index = keys[2]
                        
                        split_list = self.data1[self.file_name_1][allo][item_text].split(selected_text)
                        split_dict = {str(index) : split_list[0], str(index + 1) :  split_list[1]}
                        

                        for i in range(length+1, index + 1, -1 ):
                            print(i)
                            print("Length : ", length + 1, "Index : ", index + 1)
                            j = str(i)
                            h = str(i-1)

                            self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                        self.data1[self.file_name_1][allo].update(split_dict)
                        self.clear_treeview(self.treeview1)
                        self.populate_treeview(self.treeview1, '', self.data1)
            
                    if length_selection == 4:
                        print("length = 4")
                        allo = int(keys[1])
                        sentences = keys[2]
                        length = len(self.data1[self.file_name_1][allo][sentences])
                        print(length)
                        index = int(keys[2])


                        #print(self.data1[self.file_name_1][keys].keys())
                        #length = type(self.data1[self.file_name_1][item_text].keys())
                        print(self.data1[self.file_name_1][allo][sentences])
                        #index = keys[2]
                        
                        split_list = self.data1[self.file_name_1][allo][sentences][item_text].split(selected_text)
                        split_dict = {str(index) : split_list[0], str(index + 1) :  split_list[1]}
                        
                        for i in range(length+1, index + 1, -1 ):
                            print(i)
                            print("Length : ", length + 1, "Index : ", index + 1)
                            j = str(i)
                            h = str(i-1)

                            self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                        self.data1[self.file_name_1][allo].update(split_dict)
                        self.clear_treeview(self.treeview1)
                        self.populate_treeview(self.treeview1, '', self.data1)
            

                   

                    
                    
                    #to save the address of the item that is split because we'll add +1 from there
                    
                    keys = list(self.data1[self.file_name_1][chapter].keys())
                    #keys = list(item_text)
                    length = len(keys)
                    print(len(keys))
                    index = keys.index(item_text)

                
                else:
                    print("Not in selected tree selection") 
                    print(selected_text)
                    print(item_values)
                    print(type(item_values))

            #print(f"Split item: {item_text} with values: {item_values}")

    def delete_item(self):

        selected_item = self.treeview1.selection()# or self.treeview2.selection()

        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview1# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            keys = self.get_selected_item_path(selected_item[0])          
            length_selection = len(keys)
         
            
            if length_selection == 2:
            
                length = len(self.data1[self.file_name_1])
                index = int(keys[1])
                print(keys)
                #split_list = self.data1[self.file_name_1][item_text].split(selected_text)
                #split_dict = {index : split_list[0], index + 1 :  split_list[1]}
                
                #del self.data1[self.file_name_1][item_text]
                print(length)
                print(index)
                
                for i in range(index, length):
                    print(i)

                    self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i+1]

                del self.data1[self.file_name_1][length]

                self.data1[self.file_name_1].update()
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)


            if length_selection == 3:
                allo = int(keys[1])
                length = len(self.data1[self.file_name_1][allo])
                index = int(keys[2])

                for i in range(index, length):
                   
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                del self.data1[self.file_name_1][keys[1]][str(length)]

                self.data1[self.file_name_1][allo].update()
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data1[self.file_name_1][allo][sentences])
                index = int(keys[2])
                
                
                for i in range(index, length):

                    j = str(i)
                    h = str(i+1)

                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]
                
                del self.data1[self.file_name_1][keys[1]][keys[2]][str(length)]

                self.data1[self.file_name_1][allo][sentences].update()
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)

        selected_item = self.treeview1.selection()
        if not selected_item:
            return

        item_id = selected_item[0]
        item_text = self.treeview1.item(item_id, 'text')

        # Traverse the dictionary to find the correct item to delete
        def delete_from_dict(data, item_text):
            for key, value in data.items():
                if key == item_text:
                    del data[key]
                    return True
                elif isinstance(value, dict):
                    if delete_from_dict(value, item_text):
                        return True
            return False

        delete_from_dict(self.data1[self.file_name_1], item_text)

        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)

    def populate_treeview(self, treeview, parent, dictionary):
        for key, value in dictionary.items():
            if isinstance(value, dict):
                # Insert the parent node
                node_id = treeview.insert(parent, 'end', text=key)
                # Recursively add child nodes
                self.populate_treeview(treeview, node_id, value)
            else:
                # Insert a leaf node
                treeview.insert(parent, 'end', text=key, values=(value,))

    def clear_treeview(self, treeview):
        treeview.delete(*treeview.get_children())

    def swap_trees(self):
        self.clear_treeview(self.treeview1)
        self.clear_treeview(self.treeview2)
        self.populate_treeview(self.treeview1, '', self.data2)
        self.populate_treeview(self.treeview2, '', self.data1)
        self.data1, self.data2 = self.data2, self.data1

    def select_primary_file(self):
        file_path = filedialog.askopenfilename(title="Select Primary File")
        file_name_with_extension = os.path.basename(file_path)
        self.file_name_1, file_extension = os.path.splitext(file_name_with_extension)
        
       
        if file_path:
            self.primary_file_path.set(file_path)
            

    def select_secondary_file(self):
        file_path = filedialog.askopenfilename(title="Select Secondary File")
        if file_path:
            self.secondary_file_path.set(file_path)

# These functions build the tree dictionary and update it

    def chapter_cut_1(self):
        file_path = self.primary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                content = content.strip()
                chapters = re.split(r'\n\n\n', content)
                tree_format = enumerate(chapters, start=1)
                                
                #tree_format = {str(index): value for index, value in enumerate(chapters, start=1)}

                #self.data1 = dict(tree_format)
                self.data1 = {self.file_name_1 : dict(tree_format)}

                #my_dict = {str(index): value for index, value in enumerate(my_list)}

                #self.data1[self.file_name_1].append(len(self.data1[self.file_name_1].values()))
                #sub_dict = self.data1.get(self.file_name_1,{})
                #len_sub_dict = len(sub_dict)
                #self.data1[self.file_name_1].append(len_sub_dict)

                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)

                #self.populate_text_editor(self.text_widget_left, self.dictionary_content)

                trimmed_length = len(chapters)

                self.trim_1_length_label.config(text=f"Chapters : {trimmed_length}")

    def chapter_cut_2(self):
        file_path = self.secondary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                content = content.strip()
                words = re.split(r'\n\n\n', content)
                trimmed_length = len(words)
                self.trim_2_length_label.config(text=f"Chapters : {trimmed_length}")


    def paragraph_cut_1(self):
        
        for chapter, text in self.data1[self.file_name_1].items():
            self.data1[self.file_name_1][chapter] = self.paragraph_to_dict(text)
            #print(len(self.data1["Book"].item))

        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)

        # Print the updated dictionary

        file_path = self.primary_file_path.get()

        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'\n{2,}', content)
                trimmed_length = len(chapters)
                self.trim_3_length_label.config(text=f"Paragraphs : {trimmed_length}")

    def paragraph_to_dict(self, text):
        # Split the text into sentences using regex
        sentences = re.split(r'\n\n', text)
        # Create a dictionary with each sentence as a key-value pair
        #return {f"Paragraph {i+1}": sentence for i, sentence in enumerate(sentences)}
        return {f"{i+1}": sentence for i, sentence in enumerate(sentences)}


    def paragraph_cut_2(self):
        file_path = self.secondary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'\n{2,}', content)
                trimmed_length = len(chapters)
                #self.trim_4_length_label.config(text=f"Paragraphs : {trimmed_length}")
                self.trim_4_length_label.config(text=f"{trimmed_length}")

    def line_cut_1(self):

        for chapter, paragraphs, in self.data1[self.file_name_1].items():
            for paragraph, text in paragraphs.items():
            
                self.data1[self.file_name_1][chapter][paragraph] = self.sentences_to_dict(text)
                #print(type(self.data1["Book"].item))
        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)
   

        file_path = self.primary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'([.:;])', content)
                trimmed_length = len(chapters)
                self.trim_5_length_label.config(text=f"Lines : {trimmed_length}")

 
    def sentences_to_dict(self, text):
        # Split the text into sentences using regex
        sentences = re.split(r'(?<=[.!?]) +', text)
        # Create a dictionary with each sentence as a key-value pair
        return {f"{i+1}": sentence for i, sentence in enumerate(sentences)}
    
    def line_cut_2(self):
        file_path = self.secondary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'([.:;])', content)
                trimmed_length = len(chapters)
                self.trim_6_length_label.config(text=f"Lines : {trimmed_length}")

# for the display of "Line Difference : " (when both "Trim" button from the 3rd row are pressed)

    def difference_lines(self):
        pass

    def generate(self):
        # Function to handle generate button action
        file_path = filedialog.asksaveasfilename(title="Save Generated File")
        # Add your logic to generate file


if __name__ == "__main__":
    root = tk.Tk()
    app = FileProcessorApp(root)
    root.mainloop()
