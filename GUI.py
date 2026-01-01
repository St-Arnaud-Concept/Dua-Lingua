import tkinter as tk
from tkinter import ttk, font
from tkinter import filedialog
import os
import re
from tkinter import scrolledtext
from googletrans import Translator

from docx import Document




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

        # Example dictionaries
        self.data1 = {}
        self.data2 = {}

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

        self.trim_7_length_label = tk.Label(middle_frame, text="Chapter Selected : 0")
        self.trim_7_length_label.grid(row=3, column=1, padx=10)

        self.trim_8_length_label = tk.Label(middle_frame, text="Chapter Selected : 0")
        self.trim_8_length_label.grid(row=3, column=3, padx=10)


        self.trim_9_length_label = tk.Label(middle_frame, text="Paragraph Selected : 0")
        self.trim_9_length_label.grid(row=4, column=1, padx=10)

        self.trim_10_length_label = tk.Label(middle_frame, text="Paragraph Selected : 0")
        self.trim_10_length_label.grid(row=4, column=3, padx=10)
        
        self.trim_11_length_label = tk.Label(middle_frame, text="Line Selected : 0")
        self.trim_11_length_label.grid(row=5, column=1, padx=10)

        self.trim_12_length_label = tk.Label(middle_frame, text="Line Selected : 0")
        self.trim_12_length_label.grid(row=5, column=3, padx=10)



        

        self.selected_var = tk.IntVar(value=0)



       # Create the main frame for buttons
        editor_frame = tk.Frame(self.root)
        editor_frame.pack(pady=0, padx=0, fill="none", expand=False)

        # Create left and right font selection frames
        left_frame = tk.Frame(editor_frame)
        right_frame = tk.Frame(editor_frame)

        left_frame.pack(side="left", padx=0)
        right_frame.pack(side="right", padx=0)

        # Add font selection widgets to both frames
        self.create_font_selection_widget(left_frame)
        self.create_font_selection_widget(right_frame)




        # Button frame for generate and swap buttons
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=0)

        

# Generate button
        self.generate_button = tk.Button(button_frame, text="Generate", command=self.generate)
        self.generate_button.grid(row=0, column=0, padx=0)




        # Swap button
        #self.swap_button = tk.Button(button_frame, text="<-->", command=self.swap_trees)
        #self.swap_button.grid(row=1, column=0, padx=10)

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

        #self.tree_manager = TreeviewManager(self.treeview1, self.treeview2)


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

        # Populate the Treeview widgets with the initial dictionary data
        self.populate_treeview(self.treeview1, '', self.data1)
        self.populate_treeview(self.treeview2, '', self.data2)

        # Bind right-click event to the Treeviews
        self.treeview1.bind("<Button-3>", self.show_context_menu)
        self.treeview1.bind("<Button-1>", self.unshow_context_menu)  

        self.treeview2.bind("<Button-3>", self.show_context_menu_2)
        self.treeview2.bind("<Button-1>", self.unshow_context_menu_2)  

        #self.frame.bind("<Button-3>", self.show_context_menu)
        
        self.treeview1.bind("<<TreeviewSelect>>", self.on_treeview_select)
        self.treeview2.bind("<<TreeviewSelect>>", self.on_treeview_select_2)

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


        self.text_widget_right.bind("<Button-3>", self.show_context_menu_editor_2)
        self.text_widget_right.bind("<Button-1>", self.unshow_context_menu_editor_2)


        self.create_context_menu()
        self.create_context_menu_2()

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

        self.right_lang_dropdown.set('en')

        self.right_translate_button = tk.Button(self.right_frame, text="Translate",
                                                command=lambda: self.translate_text(self.text_widget_right, self.right_text, self.right_lang_var))
        self.right_translate_button.pack(padx=5, pady=0)

 
        self.treeview1.bind("<<TreeviewSelect>>", self.on_treeview_select)
        self.treeview2.bind("<<TreeviewSelect>>", self.on_treeview_select_2)









    def translate_text(self, text_widget, text_out, lang_var):
        text = text_widget.get("1.0", tk.END).strip()
        if text:
            lang = lang_var.get()
            translated = self.translator.translate(text, dest=lang)
            translated_text = translated.text
            text_out.delete("1.0", tk.END)
            text_out.insert(tk.END, translated_text)

    def translate_word(self):

        selected_text = str(self.text_widget_left.get(tk.SEL_FIRST, tk.SEL_LAST))

        if selected_text:

            text_out = self.left_text
            lang = self.left_lang_var.get()
            translated = self.translator.translate(selected_text, dest=lang)
            translated_text = translated.text
            text_out.delete("1.0", tk.END)
            text_out.insert(tk.END, translated_text)


    def translate_word_2(self):

        selected_text = str(self.text_widget_right.get(tk.SEL_FIRST, tk.SEL_LAST))

        if selected_text:
            text_out = self.right_text
            lang = self.left_lang_var.get()
            translated = self.translator.translate(selected_text, dest=lang)
            translated_text = translated.text
            text_out.delete("1.0", tk.END)
            text_out.insert(tk.END, translated_text)


    def get_selected_item_path(self, item):
        path = []
        while item:
            path.insert(0, self.treeview1.item(item, 'text'))
            
            item = self.treeview1.parent(item)
            print(item)
            print(type(path))
            print(path)
        return path


    def on_treeview_select(self, event):
        # Call populate_text_editor with a text_widget and a sample dictionary
        self.populate_text_editor(self.text_widget_left, {'sample_key': 'sample_value'})
        selected_item = self.treeview1.selection()
        if selected_item:
            path = self.get_selected_item_path(selected_item[0])
            print(f"path is : {path}") 




            #length_chapter = len(self.data1[path[0]])
            #length_paragraph = len(self.data1[path[0]][path[1]])
            #length_line = len(self.data1[path[0]][path[1]][path[2]])

            if len(path) == 1:
                length_chapter = len(self.data1[path[0]])
                self.trim_7_length_label.config(text=f"Chapter Selected : 0 ({length_chapter})")
                self.trim_9_length_label.config(text=f"Paragraph Selected : 0")
                self.trim_11_length_label.config(text=f"Line Selected : 0")


            if len(path) == 2:


                length_chapter = len(self.data1[path[0]])
                #length_paragraph = len(self.data1[path[0]][path[1]])

                self.trim_7_length_label.config(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_9_length_label.config(text=f"Paragraph Selected : 0")
                self.trim_11_length_label.config(text=f"Line Selected : 0")


            
            if len(path) == 3:


                length_chapter = len(self.data1[path[0]])
                length_paragraph = len(self.data1[path[0]][path[1]])
                #length_line = len(self.data1[path[0]][path[1]][path[2]])

                self.trim_7_length_label.config(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_9_length_label.config(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_11_length_label.config(text=f"Line Selected : 0")

            if len(path) == 4:

                length_chapter = len(self.data1[path[0]])
                length_paragraph = len(self.data1[path[0]][path[1]])
                length_line = len(self.data1[path[0]][path[1]][path[2]])


                self.trim_7_length_label.config(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_9_length_label.config(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_11_length_label.config(text=f"Line Selected : {path[3]} ({length_line})")

            #print("Selected path:", path)
            return path

    def get_selected_item_path_2(self, item):
        path = []
        while item:
            path.insert(0, self.treeview2.item(item, 'text'))
            
            item = self.treeview2.parent(item)
            print(item)
            print(type(path))
            print(path)
        return path

    def on_treeview_select_2(self, event):
        # Call populate_text_editor with a text_widget and a sample dictionary
        self.populate_text_editor_2(self.text_widget_right, {'sample_key': 'sample_value'})
        selected_item = self.treeview2.selection()
        if selected_item:
            path = self.get_selected_item_path_2(selected_item[0])



            if len(path) == 1:
                length_chapter = len(self.data2[path[0]])



                self.trim_8_length_label.config(text=f"Chapter Selected : 0 ({length_chapter})")
                self.trim_10_length_label.config(text=f"Paragraph Selected : 0")
                self.trim_12_length_label.config(text=f"Line Selected : 0")

            if len(path) == 2:
                length_chapter = len(self.data2[path[0]])

                self.trim_8_length_label.config(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_10_length_label.config(text=f"Paragraph Selected : 0")
                self.trim_12_length_label.config(text=f"Line Selected : 0")  
            
            if len(path) == 3:
                length_chapter = len(self.data2[path[0]])
                length_paragraph = len(self.data2[path[0]][path[1]])
                self.trim_8_length_label.config(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_10_length_label.config(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_12_length_label.config(text=f"Line Selected : 0")
            if len(path) == 4:
                length_chapter = len(self.data2[path[0]])
                length_paragraph = len(self.data2[path[0]][path[1]])
                length_line = len(self.data2[path[0]][path[1]][path[2]])

                self.trim_8_length_label.config(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_10_length_label.config(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_12_length_label.config(text=f"Line Selected : {path[3]} ({length_line})")

            #print("Selected path:", path)
        return path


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


    def populate_text_editor_2(self, text_widget, dictionary_content):
        text_widget.delete('1.0', tk.END)  # Clear previous content
        display_selection = self.treeview2.selection()
       
        for item in display_selection:
            selection_value = self.treeview2.item(item, 'values')
            #self.dictionary_content = display_selection        
            text_widget.insert(tk.END, f"{selection_value}\n")
            #print(f"{selection_value}\n")

        #for key, value in dictionary_content.items():
            #pass     
           #text_widget.insert(tk.END, f"{key}: {value}\n")

    def create_context_menu(self):
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="Merge with previous", command=self.merge_previous)
        self.context_menu.add_command(label="Merge with next", command=self.merge_next)
        self.context_menu.add_command(label="Delete", command=self.delete_item)
        #self.context_menu.add_command(label="Translate", command=self.translate_item)
     
        self.context_menu2 = tk.Menu(self.root, tearoff=0)
        self.context_menu2.add_command(label="Split", command=self.split_item)
        self.context_menu2.add_command(label="Translate", command=self.translate_word)
        self.context_menu2.add_command(label="Delete", command=self.delete_string)

    def create_context_menu_2(self):
        self.context_menu3 = tk.Menu(self.root, tearoff=0)
        self.context_menu3.add_command(label="Merge with previous", command=self.merge_previous_2)
        self.context_menu3.add_command(label="Merge with next", command=self.merge_next_2)
        self.context_menu3.add_command(label="Delete", command=self.delete_item_2)
        #self.context_menu.add_command(label="Translate", command=self.translate_item)
     
        self.context_menu4 = tk.Menu(self.root, tearoff=0)
        self.context_menu4.add_command(label="Split", command=self.split_item_2)
        self.context_menu4.add_command(label="Translate", command=self.translate_word_2)

    def show_context_menu(self, event):
        # Select the item under the cursor
        treeview = event.widget
        item_id = treeview.identify_row(event.y)
        if item_id:
            treeview.selection_set(item_id)
            self.context_menu.post(event.x_root, event.y_root)

    def show_context_menu_2(self, event):
        # Select the item under the cursor
        treeview = event.widget
        item_id = treeview.identify_row(event.y)
        if item_id:
            treeview.selection_set(item_id)
            self.context_menu3.post(event.x_root, event.y_root)

    def unshow_context_menu(self, event) :
        self.context_menu.unpost()

    def unshow_context_menu_2(self, event) :
        self.context_menu3.unpost()  

    def show_context_menu_editor(self, event):
        # Select the item under the cursor
        #treeview = event.widget
        #item_id = treeview.identify_row(event.y)
        #if item_id:
            #treeview.selection_set(item_id)
            self.context_menu2.post(event.x_root, event.y_root)

    

    def show_context_menu_editor_2(self, event):
        # Select the item under the cursor
        #treeview = event.widget
        #item_id = treeview.identify_row(event.y)
        #if item_id:
            #treeview.selection_set(item_id)
            self.context_menu4.post(event.x_root, event.y_root)

    def unshow_context_menu_editor(self, event):
        self.context_menu2.unpost()

    def unshow_context_menu_editor_2(self, event):
        self.context_menu4.unpost()

    def merge_previous(self):

        selected_item = self.treeview1.selection()# or self.treeview2.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path(selected_item[0])
        print("Keys are : " +  str(keys))
        #print(keys)
        length_selection = len(keys)
        
        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview1# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]

            # Logic to split item
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            #the index of the selection

            # Implement your split logic here
            
            
                
            if length_selection == 2:
                print("length = 2")
            
                length = len(self.data1[self.file_name_1])
                index = keys[1]


                split_list = self.data1[self.file_name_1][index- 1]
                split_list_2 = self.data1[self.file_name_1][index ]
                merged_item = {index - 1 : split_list + " " + split_list_2}

                

                for i in range(index, length):
                    print(i)
                    

                    self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i+1]
                
                del self.data1[self.file_name_1][length]
#                self.treeview1.delete(selected_item)

                length = len(self.data1[self.file_name_1])

                

                self.data1[self.file_name_1].update(merged_item)
                self.trim_1_length_label.config(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)


            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data1[self.file_name_1][allo])
                #trimmed_length = len(self.data1[self.file_name_1][allo][keys])
                print(length)
                index = int(keys[2])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data1[self.file_name_1][allo])
                #index = keys[2]
                
                split_list = self.data1[self.file_name_1][allo][item_text]
                split_list_2 = self.data1[self.file_name_1][allo][str(index - 1)]
                split_dict = {str(index -1) : split_list_2 + " " + split_list}
                print(split_dict)

                for i in range(index, length):
                    #print(i)
                    #print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]


                del self.data1[self.file_name_1][keys[1]][str(length)]
#                self.treeview1.delete(selected_item)
                
                trimmed_length = self.get_length_paragraphs()

                self.data1[self.file_name_1][allo].update(split_dict)
                self.trim_3_length_label.config(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data1[self.file_name_1][allo][sentences])
                
                index = int(keys[3])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data1[self.file_name_1][allo][sentences])
                #index = keys[2]
                

                split_list_2 = self.data1[self.file_name_1][allo][sentences][str(index - 1)]
                split_list = self.data1[self.file_name_1][allo][sentences][str(index)]


                split_dict = {str(index - 1) : split_list_2 + " " + split_list}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                del self.data1[self.file_name_1][keys[1]][sentences][str(length)]

#                self.treeview1.delete(selected_item)                


                self.data1[self.file_name_1][allo][sentences].update(split_dict)

                trimmed_length = self.get_length_lines()

                self.trim_5_length_label.config(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
    def merge_previous_2(self):
        selected_item = self.treeview2.selection()# or self.treeview2.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path_2(selected_item[0])
        print("Keys are : " +  str(keys))
        #print(keys)
        length_selection = len(keys)
        
        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview2# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]

            # Logic to split item
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            #the index of the selection

            # Implement your split logic here
            
            
                
            if length_selection == 2:
                print("length = 2")
            
                length = len(self.data2[self.file_name_2])
                index = keys[1]


                split_list = self.data2[self.file_name_2][index- 1]
                split_list_2 = self.data2[self.file_name_2][index ]
                merged_item = {index - 1 : split_list + " " + split_list_2}

                

                for i in range(index, length):
                    print(i)
                    

                    self.data2[self.file_name_2][i] = self.data2[self.file_name_2][i+1]
                
                del self.data2[self.file_name_2][length]
                #self.treeview2.delete(selected_item)

                length = len(self.data2[self.file_name_2])

                

                self.data2[self.file_name_2].update(merged_item)
                self.trim_2_length_label.config(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)


            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data2[self.file_name_2][allo])
                #trimmed_length = len(self.data1[self.file_name_1][allo][keys])
                print(length)
                index = int(keys[2])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data2[self.file_name_2][allo])
                #index = keys[2]
                
                split_list = self.data2[self.file_name_2][allo][item_text]
                split_list_2 = self.data2[self.file_name_2][allo][str(index - 1)]
                split_dict = {str(index -1) : split_list_2 + " " + split_list}
                print(split_dict)

                for i in range(index, length):
                    #print(i)
                    #print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]


                del self.data2[self.file_name_2][keys[1]][str(length)]
#                self.treeview2.delete(selected_item)
                
                trimmed_length = self.get_length_paragraphs_2()

                self.data2[self.file_name_2][allo].update(split_dict)
                self.trim_4_length_label.config(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data2[self.file_name_2][allo][sentences])
                
                index = int(keys[3])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data2[self.file_name_2][allo][sentences])
                #index = keys[2]
                

                split_list_2 = self.data2[self.file_name_2][allo][sentences][str(index - 1)]
                split_list = self.data2[self.file_name_2][allo][sentences][str(index)]


                split_dict = {str(index - 1) : split_list_2 + " " + split_list}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data1[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                del self.data2[self.file_name_2][keys[1]][sentences][str(length)]

#                self.treeview2.delete(selected_item)                


                self.data2[self.file_name_2][allo][sentences].update(split_dict)

                trimmed_length = self.get_length_lines_2()

                self.trim_6_length_label.config(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)



    def merge_next(self):
        selected_item = self.treeview1.selection()# or self.treeview2.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path(selected_item[0])
        print("Keys are : " +  str(keys))
        #print(keys)
        length_selection = len(keys)
        
        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview1# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]

            # Logic to split item
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            #the index of the selection

            # Implement your split logic here
            
            
                
            if length_selection == 2:
                print("length = 2")
            
                length = len(self.data1[self.file_name_1])
                index = keys[1]


                split_list = self.data1[self.file_name_1][index]
                split_list_2 = self.data1[self.file_name_1][index + 1 ]
                merged_item = {index : split_list + " " + split_list_2}

                
                for i in range(index + 1, length):
                    print(i)
                    

                    self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i+1]
                
                del self.data1[self.file_name_1][length]
#                self.treeview1.delete(selected_item)

                length = len(self.data1[self.file_name_1])

                self.data1[self.file_name_1].update(merged_item)
                self.trim_1_length_label.config(text=f"Chapters : {length}")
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
                
                split_list = self.data1[self.file_name_1][allo][item_text]
                split_list_2 = self.data1[self.file_name_1][allo][str(index + 1)]
                split_dict = {str(index) : split_list + " " + split_list_2}


                for i in range(index + 1, length):
                    #print(i)
                    #print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]


                del self.data1[self.file_name_1][keys[1]][str(length)]
#                self.treeview1.delete(selected_item)
                
                trimmed_length = self.get_length_paragraphs()

                self.data1[self.file_name_1][allo].update(split_dict)
                self.trim_3_length_label.config(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data1[self.file_name_1][allo][sentences])
                
                index = int(keys[3])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data1[self.file_name_1][allo][sentences])
                #index = keys[2]
                

                split_list = self.data1[self.file_name_1][allo][sentences][str(index)]
                split_list_2 = self.data1[self.file_name_1][allo][sentences][str(index + 1)]


                split_dict = {str(index) : split_list + " " + split_list_2}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                del self.data1[self.file_name_1][keys[1]][sentences][str(length)]
                #self.treeview1.delete(selected_item)

                self.data1[self.file_name_1][allo][sentences].update(split_dict)

                trimmed_length = self.get_length_lines()

                self.trim_5_length_label.config(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
    def merge_next_2(self):
        selected_item = self.treeview2.selection()# or self.treeview2.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path(selected_item[0])
        print("Keys are : " +  str(keys))
        #print(keys)
        length_selection = len(keys)
        
        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview2# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]

            # Logic to split item
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            #the index of the selection

            # Implement your split logic here
            
            
                
            if length_selection == 2:
                print("length = 2")
            
                length = len(self.data2[self.file_name_2])
                index = keys[1]


                split_list = self.data2[self.file_name_2][index]
                split_list_2 = self.data2[self.file_name_2][index + 1 ]
                merged_item = {index : split_list + " " + split_list_2}

                
                for i in range(index + 1, length):
                    print(i)
                    

                    self.data2[self.file_name_2][i] = self.data2[self.file_name_2][i+1]
                
                del self.data2[self.file_name_2][length]
                #self.treeview2.delete(selected_item)

                length = len(self.data2[self.file_name_2])

                self.data2[self.file_name_2].update(merged_item)
                self.trim_2_length_label.config(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)


            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data2[self.file_name_2][allo])
                print(length)
                index = int(keys[2])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data2[self.file_name_2][allo])
                #index = keys[2]
                
                split_list = self.data2[self.file_name_2][allo][item_text]
                split_list_2 = self.data2[self.file_name_2][allo][str(index + 1)]
                split_dict = {str(index) : split_list + " " + split_list_2}


                for i in range(index + 1, length):
                    #print(i)
                    #print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]


                del self.data2[self.file_name_2][keys[1]][str(length)]
                #self.treeview1.delete(selected_item)
                
                trimmed_length = self.get_length_paragraphs_2()

                self.data2[self.file_name_2][allo].update(split_dict)
                self.trim_4_length_label.config(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data2[self.file_name_2][allo][sentences])
                
                index = int(keys[3])


                #print(self.data1[self.file_name_1][keys].keys())
                #length = type(self.data1[self.file_name_1][item_text].keys())
                print(self.data2[self.file_name_2][allo][sentences])
                #index = keys[2]
                

                split_list = self.data1[self.file_name_1][allo][sentences][str(index)]
                split_list_2 = self.data1[self.file_name_1][allo][sentences][str(index + 1)]


                split_dict = {str(index) : split_list + " " + split_list_2}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)

                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                del self.data2[self.file_name_2][keys[1]][sentences][str(length)]
                #self.treeview2.delete(selected_item)

                self.data2[self.file_name_2][allo][sentences].update(split_dict)

                trimmed_length = self.get_length_lines_2()

                self.trim_6_length_label.config(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)




    def split_item(self):
 
        selected_text = self.text_widget_left.get(tk.SEL_FIRST, tk.SEL_LAST)
        selected_item = self.treeview1.selection() or self.treeview2.selection()
        #print(selected_item[-1])
        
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

                    reformed_list = split_list[0] + selected_text
                    split_dict = {index : split_list[0] + selected_text, index + 1 :  split_list[1]}
                    

                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length")

                        self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i-1]

                    self.data1[self.file_name_1].update(split_dict)

                    length = len(self.data1[self.file_name_1])
                
                    self.trim_1_length_label.config(text=f"Chapters : {length}")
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

                    split_dict = {str(index) : split_list[0] + selected_text, str(index + 1) :  split_list[1]}
                    

                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)

                        self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                    self.data1[self.file_name_1][allo].update(split_dict)
                    
                    trimmed_length = self.get_length_paragraphs()

                    self.trim_3_length_label.config(text=f"Paragraphs : {trimmed_length}")
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)
        
                if length_selection == 4:
                    print("length = 4")
                    allo = int(keys[1])
                    sentences = keys[2]
                    length = len(self.data1[self.file_name_1][allo][sentences])
                    print(length)
                    index = int(keys[3])


                    #print(self.data1[self.file_name_1][keys].keys())
                    #length = type(self.data1[self.file_name_1][item_text].keys())
                    print(self.data1[self.file_name_1][allo][sentences])
                    #index = keys[2]
                    
                    split_list = self.data1[self.file_name_1][allo][sentences][item_text].split(selected_text)
                    split_dict = {str(index) : split_list[0] + selected_text, str(index + 1) :  split_list[1]}
                    
                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)

                        self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                    self.data1[self.file_name_1][allo][sentences].update(split_dict)

                    trimmed_length = self.get_length_lines()

                    self.trim_5_length_label.config(text=f"Lines : {trimmed_length}")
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


    def split_item_2(self):
        selected_text = self.text_widget_right.get(tk.SEL_FIRST, tk.SEL_LAST)
        selected_item = self.treeview2.selection()# or self.treeview2.selection()
        #print(selected_item[-1])
        
        if selected_item:
            # Get the selected Treeview and item
            treeview = self.treeview2# if selected_item[0] in self.treeview1.get_children() else self.treeview2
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

                keys = self.get_selected_item_path_2(selected_item[0])
                print("Keys are : " +  str(keys))
                #print(keys)
                length_selection = len(keys)
                print(length_selection)

                #print(length)

                #index = keys.index(item_text)
                #print(index)
                
                
                if length_selection == 2:
                    print("length = 2")
                
                    length = len(self.data2[self.file_name_2])
                    index = keys[1]

                
                    split_list = self.data2[self.file_name_2][item_text].split(selected_text)

                    reformed_list = split_list[0] + selected_text
                    split_dict = {index : split_list[0] + selected_text, index + 1 :  split_list[1]}
                    

                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length")

                        self.data2[self.file_name_2][i] = self.data2[self.file_name_2][i-1]

                    self.data2[self.file_name_2].update(split_dict)

                    length = len(self.data2[self.file_name_2])
                
                    self.trim_2_length_label.config(text=f"Chapters : {length}")
                    self.clear_treeview(self.treeview2)
                    self.populate_treeview(self.treeview2, '', self.data2)


                if length_selection == 3:
                    print("length = 3")
                    allo = int(keys[1])
                    length = len(self.data2[self.file_name_2][allo])
                    print(length)
                    index = int(keys[2])


                    #print(self.data1[self.file_name_1][keys].keys())
                    #length = type(self.data1[self.file_name_1][item_text].keys())
                    print(self.data2[self.file_name_2][allo])
                    #index = keys[2]
                    
                    split_list = self.data2[self.file_name_2][allo][item_text].split(selected_text)

                    split_dict = {str(index) : split_list[0] + selected_text, str(index + 1) :  split_list[1]}
                    

                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)

                        self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                    self.data2[self.file_name_2][allo].update(split_dict)
                    
                    trimmed_length = self.get_length_paragraphs_2()

                    self.trim_4_length_label.config(text=f"Paragraphs : {trimmed_length}")
                    self.clear_treeview(self.treeview2)
                    self.populate_treeview(self.treeview2, '', self.data2)
        
                if length_selection == 4:
                    print("length = 4")
                    allo = int(keys[1])
                    sentences = keys[2]
                    length = len(self.data2[self.file_name_2][allo][sentences])
                    print(length)
                    index = int(keys[3])


                    #print(self.data1[self.file_name_1][keys].keys())
                    #length = type(self.data1[self.file_name_1][item_text].keys())
                    print(self.data2[self.file_name_2][allo][sentences])
                    #index = keys[2]
                    
                    split_list = self.data2[self.file_name_2][allo][sentences][item_text].split(selected_text)
                    split_dict = {str(index) : split_list[0] + selected_text, str(index + 1) :  split_list[1]}
                    
                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)

                        self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                    self.data2[self.file_name_2][allo][sentences].update(split_dict)

                    trimmed_length = self.get_length_lines_2()

                    self.trim_6_length_label.config(text=f"Lines : {trimmed_length}")
                    self.clear_treeview(self.treeview2)
                    self.populate_treeview(self.treeview2, '', self.data2)
        

                               
                #to save the address of the item that is split because we'll add +1 from there
                
                keys = list(self.data2[self.file_name_2][chapter].keys())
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
        print("Delete")
        selected_item = self.treeview1.selection()# or self.treeview2.selection()

        if selected_item:
            print("Selected Item")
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
                #print(keys)
                #split_list = self.data1[self.file_name_1][item_text].split(selected_text)
                #split_dict = {index : split_list[0], index + 1 :  split_list[1]}
                
                #del self.data1[self.file_name_1][item_text]
                #print(length)
                #print(index)
                
                for i in range(index, length):
                    #print(i)

                    self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i+1]

                del self.data1[self.file_name_1][length]
                self.treeview1.delete(selected_item)
                
                
                self.data1[self.file_name_1].update()
                
                length = len(self.data1[self.file_name_1])

                self.trim_1_length_label.config(text=f"Chapters : {length}")
                

                #self.clear_treeview(self.treeview1)
                #self.populate_treeview(self.treeview1, '', self.data1)
                #self.restore_expanded_nodes(treeview, expanded_nodes)
                #self.refresh_treeview(self.treeview1, self.data1)



            if length_selection == 3:
                allo = int(keys[1])
                length = len(self.data1[self.file_name_1][allo])
                index = int(keys[2])

                for i in range(index, length):
                   
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                del self.data1[self.file_name_1][keys[1]][str(length)]
                self.treeview1.delete(selected_item)

                trimmed_length = self.get_length_paragraphs()

                self.data1[self.file_name_1][allo].update()
                self.trim_3_length_label.config(text=f"Paragraphs : {trimmed_length}")

                #self.clear_treeview(self.treeview1)
                #self.populate_treeview(self.treeview1, '', self.data1)
    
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
                self.treeview1.delete(selected_item)
                
                trimmed_length = self.get_length_lines()

                self.trim_5_length_label.config(text=f"Lines : {trimmed_length}")
                #self.clear_treeview(self.treeview1)
                #self.populate_treeview(self.treeview1, '', self.data1)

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

        #delete_from_dict(self.data1[self.file_name_1], item_text)

        #self.clear_treeview(self.treeview1)
        #self.populate_treeview(self.treeview1, '', self.data1)

        #self.refresh_treeview(self.treeview1, self.data1)



    def delete_item_2(self):
        print("Delete")
        selected_item = self.treeview2.selection()# or self.treeview2.selection()

        if selected_item:
            print("Selected Item")
            # Get the selected Treeview and item
            treeview = self.treeview2# if selected_item[0] in self.treeview1.get_children() else self.treeview2
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            keys = self.get_selected_item_path_2(selected_item[0])          
            length_selection = len(keys)
            
         
            
            if length_selection == 2:
            
                length = len(self.data2[self.file_name_2])
                index = int(keys[1])
                #print(keys)
                #split_list = self.data1[self.file_name_1][item_text].split(selected_text)
                #split_dict = {index : split_list[0], index + 1 :  split_list[1]}
                
                #del self.data1[self.file_name_1][item_text]
                #print(length)
                #print(index)
                
                for i in range(index, length):
                    #print(i)

                    self.data2[self.file_name_2][i] = self.data2[self.file_name_2][i+1]

                del self.data2[self.file_name_2][length]
                self.treeview2.delete(selected_item)
                
                
                self.data2[self.file_name_2].update()
                
                length = len(self.data2[self.file_name_2])

                self.trim_2_length_label.config(text=f"Chapters : {length}")
                

                #self.clear_treeview(self.treeview1)
                #self.populate_treeview(self.treeview1, '', self.data1)
                #self.restore_expanded_nodes(treeview, expanded_nodes)
                #self.refresh_treeview(self.treeview1, self.data1)



            if length_selection == 3:
                allo = int(keys[1])
                length = len(self.data2[self.file_name_2][allo])
                index = int(keys[2])

                for i in range(index, length):
                   
                    j = str(i)
                    h = str(i+1)
                    self.data2[self.file_name_1][allo][j] = self.data2[self.file_name_1][allo][h]

                del self.data2[self.file_name_2][keys[1]][str(length)]
                self.treeview2.delete(selected_item)

                trimmed_length = self.get_length_paragraphs_2()

                self.data2[self.file_name_2][allo].update()
                self.trim_4_length_label.config(text=f"Paragraphs : {trimmed_length}")

                #self.clear_treeview(self.treeview1)
                #self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data2[self.file_name_2][allo][sentences])
                index = int(keys[2])
                
                
                for i in range(index, length):

                    j = str(i)
                    h = str(i+1)

                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]
                
                del self.data2[self.file_name_2][keys[1]][keys[2]][str(length)]

                self.data2[self.file_name_2][allo][sentences].update()
                self.treeview2.delete(selected_item)
                
                trimmed_length = self.get_length_lines_2()

                self.trim_6_length_label.config(text=f"Lines : {trimmed_length}")
                #self.clear_treeview(self.treeview1)
                #self.populate_treeview(self.treeview1, '', self.data1)

        selected_item = self.treeview1.selection()
        if not selected_item:
            return

        item_id = selected_item[0]
        item_text = self.treeview2.item(item_id, 'text')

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

        #delete_from_dict(self.data1[self.file_name_1], item_text)

        #self.clear_treeview(self.treeview1)
        #self.populate_treeview(self.treeview1, '', self.data1)




    def delete_string(self):

        selected_item = self.treeview1.selection()
        print(selected_item[0])

        string = self.get_selected_item_path(selected_item[0])
        print(string)

        path_string = ''.join([f"[{key}]" for key in string])
        

        print(path_string)

        #del self.data1[path_string]
        print("Done")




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







    def save_expanded_nodes(self, treeview):
        """Save the state of expanded nodes."""
        expanded = []

        def save_expansion(item):
            if treeview.item(item, 'open'):  # Check if the item is expanded
                expanded.append(item)
            for child in treeview.get_children(item):
                save_expansion(child)

        for item in treeview.get_children():
            save_expansion(item)

        return expanded

    def restore_expanded_nodes(self, treeview, expanded):
        """Restore the expanded state of nodes."""
        for item in expanded:
            treeview.item(item, open=True)

    def refresh_treeview(self, treeview, dictionary):
        """Clear and repopulate the treeview while preserving the expanded state."""
        # Save the state of expanded nodes
        expanded_nodes = self.save_expanded_nodes(treeview)
        print(f"expanded_nodes are {expanded_nodes}")
        # Clear and repopulate the treeview
        self.clear_treeview(treeview)
        self.populate_treeview(treeview, '', dictionary)
        
        print(expanded_nodes)
        # Restore the expanded nodes
        self.restore_expanded_nodes(treeview, expanded_nodes)





        # Example usage
        # Initialize the TreeviewManager
        #tree_manager = TreeviewManager()

        # Whenever you need to update the treeview, use:
        #tree_manager.refresh_treeview(self.treeview1, self.data1)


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
        file_name_with_extension = os.path.basename(file_path)

        self.file_name_2, file_extension = os.path.splitext(file_name_with_extension)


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
                chapters = re.split(r'\n\n\n', content)
                tree_format = enumerate(chapters, start=1)
                                
                #tree_format = {str(index): value for index, value in enumerate(chapters, start=1)}

                #self.data1 = dict(tree_format)
                self.data2 = {self.file_name_2 : dict(tree_format)}

                #my_dict = {str(index): value for index, value in enumerate(my_list)}

                #self.data1[self.file_name_1].append(len(self.data1[self.file_name_1].values()))
                #sub_dict = self.data1.get(self.file_name_1,{})
                #len_sub_dict = len(sub_dict)
                #self.data1[self.file_name_1].append(len_sub_dict)

                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

                #self.populate_text_editor(self.text_widget_left, self.dictionary_content)

                trimmed_length = len(chapters)

                self.trim_2_length_label.config(text=f"Chapters : {trimmed_length}")

    def paragraph_cut_1(self):
        
        for chapter, text in self.data1[self.file_name_1].items():
            self.data1[self.file_name_1][chapter] = self.paragraph_to_dict(text)
            #print(len(self.data1["Book"].item))

        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)

        # Print the updated dictionary

        file_path = self.primary_file_path.get()

        trimmed_length = self.get_length_paragraphs()
        self.trim_3_length_label.config(text=f"Paragraphs : {trimmed_length}")

    def paragraph_to_dict(self, text):
        # Split the text into sentences using regex
        sentences = re.split(r'\n\n', text)
        # Create a dictionary with each sentence as a key-value pair
        #return {f"Paragraph {i+1}": sentence for i, sentence in enumerate(sentences)}
        return {f"{i+1}": sentence for i, sentence in enumerate(sentences)}


    def paragraph_cut_2(self):
        for chapter, text in self.data2[self.file_name_2].items():
            self.data2[self.file_name_2][chapter] = self.paragraph_to_dict(text)
            #print(len(self.data1["Book"].item))

        self.clear_treeview(self.treeview2)
        self.populate_treeview(self.treeview2, '', self.data2)

        # Print the updated dictionary

        #file_path = self.secondary_file_path.get()

        #if file_path:
            #with open(file_path, 'r') as file:
                #content = file.read()
                #chapters = re.split(r'\n{2,}', content)
        trimmed_length = self.get_length_paragraphs_2()
        self.trim_4_length_label.config(text=f"Paragraphs : {trimmed_length}")

    def line_cut_1(self):

        for chapter, paragraphs, in self.data1[self.file_name_1].items():
            for paragraph, text in paragraphs.items():
            
                self.data1[self.file_name_1][chapter][paragraph] = self.sentences_to_dict(text)
                #print(type(self.data1["Book"].item))
        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)
   

        file_path = self.primary_file_path.get()
        if file_path:
            print("Hello World")
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'([.:;])', content)
                #chapters = re.split(r'([.:;])', content)
        trimmed_length = self.get_length_lines()

        print(trimmed_length)
        
        self.trim_5_length_label.config(text=f"Lines : {trimmed_length}")

 
    def sentences_to_dict(self, text):
        # Split the text into sentences using regex
        sentences = re.split(r'(?<=[.!?]) +', text)
        # Create a dictionary with each sentence as a key-value pair
        return {f"{i+1}": sentence for i, sentence in enumerate(sentences)}

    
    def line_cut_2(self):
        for chapter, paragraphs, in self.data2[self.file_name_2].items():
            for paragraph, text in paragraphs.items():
            
                self.data2[self.file_name_2][chapter][paragraph] = self.sentences_to_dict(text)
                #print(type(self.data1["Book"].item))
        self.clear_treeview(self.treeview2)
        self.populate_treeview(self.treeview2, '', self.data2)
   

        file_path = self.secondary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'([.:;])', content)
        trimmed_length = self.get_length_lines_2()

        print(trimmed_length)
        
        self.trim_6_length_label.config(text=f"Lines : {trimmed_length}")

    # for the display of "Line Difference : " (when both "Trim" button from the 3rd row are pressed)


    def get_length_paragraphs(self):
        total_length = 0

        my_dict = self.data1

        # Iterate through the first layer
        for layer1_key, layer1_value in my_dict.items():
            # Iterate through the second layer
            for layer2_key, layer2_value in layer1_value.items():
                # Add the length of the third layer
                total_length += len(layer2_value)

        return total_length

    def get_length_lines(self):

        total_length = 0
        my_dict = self.data1

        # Iterate through the first layer
        for layer1_key, layer1_value in my_dict.items():
            # Iterate through the second layer
            for layer2_key, layer2_value in layer1_value.items():
                # Iterate through the third layer
                for layer3_key, layer3_value in layer2_value.items():
                    # Add the length of the third layer (number of key-value pairs in the fourth layer)
                    total_length += len(layer3_value)
        return total_length


    def get_length_paragraphs_2(self):
        total_length = 0

        my_dict = self.data2

        # Iterate through the first layer
        for layer1_key, layer1_value in my_dict.items():
            # Iterate through the second layer
            for layer2_key, layer2_value in layer1_value.items():
                # Add the length of the third layer
                total_length += len(layer2_value)

        return total_length

    def get_length_lines_2(self):

        total_length = 0
        my_dict = self.data2

        # Iterate through the first layer
        for layer1_key, layer1_value in my_dict.items():
            # Iterate through the second layer
            for layer2_key, layer2_value in layer1_value.items():
                # Iterate through the third layer
                for layer3_key, layer3_value in layer2_value.items():
                    # Add the length of the third layer (number of key-value pairs in the fourth layer)
                    total_length += len(layer3_value)

        return total_length

    def difference_lines(self):
        pass

    def generate(self):
        # Function to handle generate button action
        #file_path = filedialog.asksaveasfilename(title="Save Generated File")
        # Add your logic to generate file
        self.save_parallel_corpus()


    def create_font_selection_widget(self, parent_frame):
        # Font size selection
        #size_label = tk.Label(parent_frame, text="Font Size:")
        #size_label.pack(anchor="w")

        self.font_size = ttk.Combobox(parent_frame, values=[8, 10, 12, 14, 16, 18, 20, 22, 24])
        self.font_size.current(2)  # Default size 12
        self.font_size.pack()

        # Font family selection
        #font_label = tk.Label(parent_frame, text="Font Family:")
        #font_label.pack(anchor="w")

        available_fonts = list(font.families())


        default_font = "Arial" if "Arial" in available_fonts else available_fonts[0]  # Use the first font if Arial is not found

        self.font_family = ttk.Combobox(parent_frame, values=available_fonts)


        self.font_family.current(available_fonts.index(default_font))

        self.font_family.pack()

        # Font style options
        #style_label = tk.Label(parent_frame, text="Font Style:")
        #style_label.pack(anchor="w")

        self.bold_var = tk.IntVar()
        bold_check = tk.Checkbutton(parent_frame, text="Bold", variable=self.bold_var)
        bold_check.pack(anchor="w")

        self.italic_var = tk.IntVar()
        italic_check = tk.Checkbutton(parent_frame, text="Italic", variable=self.italic_var)
        italic_check.pack(anchor="w")

        #self.underline_var = tk.IntVar()
        #underline_check = tk.Checkbutton(parent_frame, text="Underline", variable=self.underline_var)
        #underline_check.pack(anchor="w")

        #self.strikethrough_var = tk.IntVar()
        #strikethrough_check = tk.Checkbutton(parent_frame, text="Strikethrough", variable=self.strikethrough_var)
        #strikethrough_check.pack(anchor="w")

        # Example text label to show the selected style
        #self.example_label = tk.Label(parent_frame, text="Example Text", font=("Arial", 12))
        #self.example_label.pack(pady=10)

        # Apply button
        #apply_button = tk.Button(parent_frame, text="Apply", command=self.apply_font_style)
        #apply_button.pack(pady=5)

    def apply_font_style(self):
        # Retrieve selected font settings
        selected_font_size = int(self.font_size.get())
        selected_font_family = self.font_family.get()
        bold = 'bold' if self.bold_var.get() else 'normal'
        italic = 'italic' if self.italic_var.get() else ''
        underline = 1 if self.underline_var.get() else 0
        strikethrough = 1 if self.strikethrough_var.get() else 0

        # Create the new font and apply it to the example label
        selected_font = font.Font(family=selected_font_family, size=selected_font_size, weight=bold, slant=italic,              underline=underline, overstrike=strikethrough)
        self.example_label.config(font=selected_font)

        # Rest of your widget initialization here

    def save_parallel_corpus(self):
        # Open a dialog for the user to select where to save the document
        file_path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word Documents", "*.docx")])
        
        if not file_path:
            return  # If the user cancels, do nothing

        # Create a new Document
        doc = Document()

        # Iterate through the 4-layer dictionaries: self.data1 and self.data2
        for title1, title2 in zip(self.data1.keys(), self.data2.keys()):
            # Add title
            p1 = doc.add_paragraph()
            p2 = doc.add_paragraph()

            # Apply font styles to the titles
            self.apply_font_to_paragraph(p1, title1, left=True)
            self.apply_font_to_paragraph(p2, title2, left=False)

            for chapter1, chapter2 in zip(self.data1[title1].keys(), self.data2[title2].keys()):
                p1 = doc.add_paragraph()
                p2 = doc.add_paragraph()

                # Apply font styles to the chapters
                self.apply_font_to_paragraph(p1, chapter1, left=True)
                self.apply_font_to_paragraph(p2, chapter2, left=False)

                for paragraph1, paragraph2 in zip(self.data1[title1][chapter1].keys(), self.data2[title2][chapter2].keys()):
                    p1 = doc.add_paragraph()
                    p2 = doc.add_paragraph()

                    # Apply font styles to the paragraphs
                    self.apply_font_to_paragraph(p1, paragraph1, left=True)
                    self.apply_font_to_paragraph(p2, paragraph2, left=False)

                    for line1, line2 in zip(self.data1[title1][chapter1][paragraph1], self.data2[title2][chapter2][paragraph2]):
                        p1 = doc.add_paragraph()
                        p2 = doc.add_paragraph()

                        # Apply font styles to the lines
                        self.apply_font_to_paragraph(p1, line1, left=True)
                        self.apply_font_to_paragraph(p2, line2, left=False)

        # Save the document
        doc.save(file_path)

    def apply_font_to_paragraph(self, paragraph, text, left=True):
        pass
        """
        This function applies the selected font style from the font widget to a paragraph.
        It retrieves font settings from the left widget if 'left=True', and from the right widget if 'left=False'.
        
        if left:
            # Get left widget's selected font options
            selected_font_size = int(self.left_font_size.get())
            selected_font_family = self.left_font_family.get()
            bold = True if self.left_bold_var.get() else False
            italic = True if self.left_italic_var.get() else False
            underline = True if self.left_underline_var.get() else False
            strikethrough = True if self.left_strikethrough_var.get() else False
        else:
            # Get right widget's selected font options
            selected_font_size = int(self.right_font_size.get())
            selected_font_family = self.right_font_family.get()
            bold = True if self.right_bold_var.get() else False
            italic = True if self.right_italic_var.get() else False
            underline = True if self.right_underline_var.get() else False
            strikethrough = True if self.right_strikethrough_var.get() else False

        # Add text to the paragraph and apply styles
        run = paragraph.add_run(text)
        run.font.size = docx.shared.Pt(selected_font_size)  # Font size
        run.font.name = selected_font_family                # Font family
        run.bold = bold                                     # Bold
        run.italic = italic                                 # Italic
        run.underline = underline                           # Underline
        run.strike = strikethrough                          # Strikethrough
        """



if __name__ == "__main__":
    root = tk.Tk()
    app = FileProcessorApp(root)
    root.mainloop()
