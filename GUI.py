import tkinter as tk
from tkinter import ttk, font
from tkinter import filedialog
import os
import re
import customtkinter as ctk
from googletrans import Translator

from docx import Document
from docx.shared import Pt  # This imports Pt to set font size in points


class FileProcessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Corpus Parallel Generator")

        # Calculate center position
        window_width = 1100
        window_height = 800
        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()
        x = (screen_width // 2) - (window_width // 2)
        y = (screen_height // 2) - (window_height // 2)

        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")

        try:
            root.attributes('-zoomed', True)
        except:
            root.state('zoomed')

        # Variables to store selected file paths
        self.primary_file_path = tk.StringVar()
        self.secondary_file_path = tk.StringVar()

        # Frames
        top_frame = ctk.CTkFrame(self.root)
        top_frame.pack(pady=10)
        
        # Entry widgets to display selected file paths
        self.primary_entry = ctk.CTkEntry(top_frame, textvariable=self.primary_file_path, width=200)
        self.primary_entry.grid(row=0, column=1, padx=10, pady=10)
        self.primary_entry.configure(state='disabled') # Readonly equivalent

        self.secondary_entry = ctk.CTkEntry(top_frame, textvariable=self.secondary_file_path, width=200)
        self.secondary_entry.grid(row=0, column=3, padx=10, pady=10)
        self.secondary_entry.configure(state='disabled')

        # Buttons to browse for files
        self.primary_button = ctk.CTkButton(top_frame, text="Primary Text", command=self.select_primary_file)
        self.primary_button.grid(row=0, column=0, pady=10, padx=10)

        self.secondary_button = ctk.CTkButton(top_frame, text="Secondary Text", command=self.select_secondary_file)
        self.secondary_button.grid(row=0, column=2, pady=10, padx=10)


        middle_frame = ctk.CTkFrame(self.root)
        middle_frame.pack(pady=10)


        # Buttons for trim and equalize
        self.trim_1_button = ctk.CTkButton(middle_frame, text="Trim", command=self.chapter_cut_1)
        self.trim_1_button.grid(row=0, column=0, padx=10, pady=5)

        self.trim_2_button = ctk.CTkButton(middle_frame, text="Trim", command=self.chapter_cut_2)
        self.trim_2_button.grid(row=0, column=2, padx=10, pady=5)

        self.trim_3_button = ctk.CTkButton(middle_frame, text="Trim", command=self.paragraph_cut_1)
        self.trim_3_button.grid(row=1, column=0, padx=10, pady=5)

        self.trim_4_button = ctk.CTkButton(middle_frame, text="Trim", command=self.paragraph_cut_2)
        self.trim_4_button.grid(row=1, column=2, padx=10, pady=5)

        self.trim_5_button = ctk.CTkButton(middle_frame, text="Trim", command=self.line_cut_1)
        self.trim_5_button.grid(row=2, column=0, padx=10, pady=5)

        self.trim_6_button = ctk.CTkButton(middle_frame, text="Trim", command=self.line_cut_2)
        self.trim_6_button.grid(row=2, column=2, padx=10, pady=5)

        # Example dictionaries
        self.data1 = {}
        self.data2 = {}

        # Labels to display length after trim
        self.trim_1_length_label = ctk.CTkLabel(middle_frame, text="Chapters : 0")
        self.trim_1_length_label.grid(row=0, column=1, padx=10)

        self.trim_2_length_label = ctk.CTkLabel(middle_frame, text="Chapters : 0")
        self.trim_2_length_label.grid(row=0, column=3, padx=10)

        self.trim_3_length_label = ctk.CTkLabel(middle_frame, text="Paragraphs : 0")
        self.trim_3_length_label.grid(row=1, column=1, padx=10)

        self.trim_4_length_label = ctk.CTkLabel(middle_frame, text="Paragraphs : 0")
        self.trim_4_length_label.grid(row=1, column=3, padx=10)

        self.trim_5_length_label = ctk.CTkLabel(middle_frame, text="Lines : 0")
        self.trim_5_length_label.grid(row=2, column=1, padx=10)


        self.trim_6_length_label = ctk.CTkLabel(middle_frame, text="Lines : 0")
        self.trim_6_length_label.grid(row=2, column=3, padx=10)
      
        # not a trim button

        self.trim_7_length_label = ctk.CTkLabel(middle_frame, text="Chapter Selected : 0")
        self.trim_7_length_label.grid(row=3, column=1, padx=10)

        self.trim_8_length_label = ctk.CTkLabel(middle_frame, text="Chapter Selected : 0")
        self.trim_8_length_label.grid(row=3, column=3, padx=10)


        self.trim_9_length_label = ctk.CTkLabel(middle_frame, text="Paragraph Selected : 0")
        self.trim_9_length_label.grid(row=4, column=1, padx=10)

        self.trim_10_length_label = ctk.CTkLabel(middle_frame, text="Paragraph Selected : 0")
        self.trim_10_length_label.grid(row=4, column=3, padx=10)
        
        self.trim_11_length_label = ctk.CTkLabel(middle_frame, text="Line Selected : 0")
        self.trim_11_length_label.grid(row=5, column=1, padx=10)

        self.trim_12_length_label = ctk.CTkLabel(middle_frame, text="Line Selected : 0")
        self.trim_12_length_label.grid(row=5, column=3, padx=10)

        self.selected_var = tk.IntVar(value=0)

       # Create the main frame for buttons
        editor_frame = ctk.CTkFrame(self.root)
        editor_frame.pack(pady=5, padx=0, fill="none", expand=False)
        
        # Create left and right font selection frames
        left_font = ctk.CTkFrame(editor_frame)
        right_font = ctk.CTkFrame(editor_frame)

        left_font.pack(side="left", padx=5)
        right_font.pack(side="right", padx=5)

        # Add font selection widgets to both frames
        self.left_font = self.create_font_selection_widget(left_font)
        self.right_font = self.create_font_selection_widget(right_font)

        # Create a frame to hold the treeviews and button
        tree_frame = ctk.CTkFrame(self.root, height=160)
        tree_frame.pack_propagate(False)
        tree_frame.pack(expand=False, fill='both', padx=10, pady=5)

        # Create the first Treeview widget
        # Treeview is not available in customtkinter, so we use standard ttk.Treeview
        self.treeview1 = ttk.Treeview(tree_frame)
        self.treeview1.pack(side='left', expand=True, fill='both', padx=5, pady=5)

        # Create the second Treeview widget
        self.treeview2 = ttk.Treeview(tree_frame)
        self.treeview2.pack(side='left', expand=True, fill='both', padx=5, pady=5)

        # Define the columns for the first Treeview
        self.treeview1['columns'] = ('Value',)
        self.treeview1.column("#0", width=150, minwidth=150, stretch=tk.YES)
        self.treeview1.column("Value", anchor=tk.W, width=150, stretch=tk.YES)
        self.treeview1.heading("#0", text="Key", anchor=tk.W)
        self.treeview1.heading("Value", text="Value", anchor=tk.W)

        # Define the columns for the second Treeview
        self.treeview2['columns'] = ('Value',)
        self.treeview2.column("#0", width=150, minwidth=150, stretch=tk.YES)
        self.treeview2.column("Value", anchor=tk.W, width=150, stretch=tk.YES)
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
        
        self.treeview1.bind("<<TreeviewSelect>>", self.on_treeview_select)
        self.treeview2.bind("<<TreeviewSelect>>", self.on_treeview_select_2)

        self.treeview1.bind('<Shift-Right>', self.focus_treeview2)
        self.treeview2.bind('<Shift-Left>', self.focus_treeview1)

        self.treeview1.bind("<Right>", self.prevent_shift_right_treeview1)
        # Bind arrow keys for treeview2 to prevent default left arrow closing
        self.treeview2.bind("<Left>", self.prevent_shift_left_treeview2)

        self.dictionary_content = {
            "key1": "value1",
            "key2": "value2",
            "key3": "value3",
            "key4": "value4",
        }
        # Create a frame to hold the text editor
        frame = ctk.CTkFrame(root, height=120)
        frame.pack_propagate(False) 
        frame.pack(fill=tk.BOTH, expand=False, pady=0)

        # Divide the frame into two parts vertically
        frame_left = ctk.CTkFrame(frame)
        frame_left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)

        frame_right = ctk.CTkFrame(frame)
        frame_right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Create text widgets for left and right frames using CTkTextbox
        self.text_widget_left = ctk.CTkTextbox(frame_left, wrap="word")
        self.text_widget_left.pack(fill=tk.BOTH, expand=True, side=tk.TOP)

        self.text_widget_right = ctk.CTkTextbox(frame_right, wrap="word")
        self.text_widget_right.pack(fill=tk.BOTH, expand=True, side=tk.TOP)


        self.text_widget_left.bind("<Button-3>", self.show_context_menu_editor)
        self.text_widget_left.bind("<Button-1>", self.unshow_context_menu_editor)


        self.text_widget_right.bind("<Button-3>", self.show_context_menu_editor_2)
        self.text_widget_right.bind("<Button-1>", self.unshow_context_menu_editor_2)


        self.create_context_menu()
        self.create_context_menu_2()

        self.translator = Translator()

        # Create bottom frame for Generate button and translations
        bottom_gen_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        bottom_gen_frame.pack(fill=tk.X, pady=10)
        
        # Sub-frames for alignment
        bottom_left = ctk.CTkFrame(bottom_gen_frame, fg_color="transparent")
        bottom_left.pack(side=tk.LEFT, expand=True, fill=tk.X)
        
        bottom_center = ctk.CTkFrame(bottom_gen_frame, fg_color="transparent")
        bottom_center.pack(side=tk.LEFT, expand=False)
        
        bottom_right = ctk.CTkFrame(bottom_gen_frame, fg_color="transparent")
        bottom_right.pack(side=tk.LEFT, expand=True, fill=tk.X)

        # Left Translation Controls
        self.left_lang_var = tk.StringVar(value='en')
        self.left_lang_dropdown = ctk.CTkComboBox(bottom_left, variable=self.left_lang_var, values=['en', 'fr', 'es', 'de', 'el'], width=100)
        self.left_lang_dropdown.pack(side=tk.RIGHT, padx=5)

        self.left_translate_button = ctk.CTkButton(bottom_left, text="Translate", width=100,
                                               command=lambda: self.translate_text(self.text_widget_left, self.left_lang_var))
        self.left_translate_button.pack(side=tk.RIGHT, padx=5)

        # Generate Button (Center)
        self.generate_button = ctk.CTkButton(bottom_center, text="Generate", command=self.generate)
        self.generate_button.pack(padx=20)

        # Right Translation Controls
        self.right_lang_var = tk.StringVar(value='en')
        self.right_translate_button = ctk.CTkButton(bottom_right, text="Translate", width=100,
                                                command=lambda: self.translate_text(self.text_widget_right, self.right_lang_var))
        self.right_translate_button.pack(side=tk.LEFT, padx=5)

        self.right_lang_dropdown = ctk.CTkComboBox(bottom_right, variable=self.right_lang_var, values=['en', 'fr', 'es', 'de', 'el'], width=100)
        self.right_lang_dropdown.pack(side=tk.LEFT, padx=5)

        self.treeview1.bind("<<TreeviewSelect>>", self.on_treeview_select)
        self.treeview2.bind("<<TreeviewSelect>>", self.on_treeview_select_2)


    def translate_text(self, text_widget, lang_var):
        text = text_widget.get("1.0", "end").strip()
        if text:
            lang = lang_var.get()
            try:
                translated = self.translator.translate(text, dest=lang)
                translated_text = translated.text
                text_widget.delete("1.0", "end")
                text_widget.insert("end", translated_text)
            except Exception as e:
                print(f"Translation error: {e}")

    def translate_word(self):
        try:
            selected_text = str(self.text_widget_left.get("sel.first", "sel.last"))
        except:
            selected_text = ""

        if selected_text:
            lang = self.left_lang_var.get()
            try:
                translated = self.translator.translate(selected_text, dest=lang)
                translated_text = translated.text
                self.text_widget_left.delete("sel.first", "sel.last")
                self.text_widget_left.insert("insert", translated_text)
            except Exception as e:
                print(f"Translation error: {e}")


    def translate_word_2(self):
        try:
            selected_text = str(self.text_widget_right.get("sel.first", "sel.last"))
        except:
            selected_text = ""

        if selected_text:
            lang = self.right_lang_var.get()
            try:
                translated = self.translator.translate(selected_text, dest=lang)
                translated_text = translated.text
                self.text_widget_right.delete("sel.first", "sel.last")
                self.text_widget_right.insert("insert", translated_text)
            except Exception as e:
                print(f"Translation error: {e}")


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
        self.populate_text_editor(self.text_widget_left, {'sample_key': 'sample_value'})
        selected_item = self.treeview1.selection()
        if selected_item:
            path = self.get_selected_item_path(selected_item[0])
            print(f"path is : {path}") 

            if len(path) == 1:
                length_chapter = len(self.data1[path[0]])
                self.trim_7_length_label.configure(text=f"Chapter Selected : 0 ({length_chapter})")
                self.trim_9_length_label.configure(text=f"Paragraph Selected : 0")
                self.trim_11_length_label.configure(text=f"Line Selected : 0")

            if len(path) == 2:
                length_chapter = len(self.data1[path[0]])
                length_paragraph = len(self.data1[path[0]][path[1]])
                length_lines_paragraph = self.get_length_lines_chapter()

                self.trim_7_length_label.configure(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_9_length_label.configure(text=f"Paragraph Selected : 0 ({length_paragraph})")
                self.trim_11_length_label.configure(text=f"Line Selected : 0 ({length_lines_paragraph})")
            
            if len(path) == 3:
                length_chapter = len(self.data1[path[0]])
                length_paragraph = len(self.data1[path[0]][path[1]])
                length_line = len(self.data1[path[0]][path[1]][path[2]])

                self.trim_7_length_label.configure(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_9_length_label.configure(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_11_length_label.configure(text=f"Line Selected : 0 ({length_line})")

            if len(path) == 4:
                length_chapter = len(self.data1[path[0]])
                length_paragraph = len(self.data1[path[0]][path[1]])
                length_line = len(self.data1[path[0]][path[1]][path[2]])

                self.trim_7_length_label.configure(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_9_length_label.configure(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_11_length_label.configure(text=f"Line Selected : {path[3]} ({length_line})")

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
        self.populate_text_editor_2(self.text_widget_right, {'sample_key': 'sample_value'})
        selected_item = self.treeview2.selection()
        if selected_item:
            path = self.get_selected_item_path_2(selected_item[0])

            if len(path) == 1:
                length_chapter = len(self.data2[path[0]])
                self.trim_8_length_label.configure(text=f"Chapter Selected : 0 ({length_chapter})")
                self.trim_10_length_label.configure(text=f"Paragraph Selected : 0")
                self.trim_12_length_label.configure(text=f"Line Selected : 0")

            if len(path) == 2:
                length_chapter = len(self.data2[path[0]])
                length_paragraph = len(self.data2[path[0]][path[1]])
                length_lines_chapter = self.get_length_lines_chapter_2()

                self.trim_8_length_label.configure(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_10_length_label.configure(text=f"Paragraph Selected : 0 ({length_paragraph})")
                self.trim_12_length_label.configure(text=f"Line Selected : 0 ({length_lines_chapter})")  
            
            if len(path) == 3:
                length_chapter = len(self.data2[path[0]])
                length_paragraph = len(self.data2[path[0]][path[1]])
                length_line = len(self.data2[path[0]][path[1]][path[2]])
                self.trim_8_length_label.configure(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_10_length_label.configure(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_12_length_label.configure(text=f"Line Selected : 0 ({length_line})")
            if len(path) == 4:
                length_chapter = len(self.data2[path[0]])
                length_paragraph = len(self.data2[path[0]][path[1]])
                length_line = len(self.data2[path[0]][path[1]][path[2]])

                self.trim_8_length_label.configure(text=f"Chapter Selected : {path[1]} ({length_chapter})")
                self.trim_10_length_label.configure(text=f"Paragraph Selected : {path[2]} ({length_paragraph})")
                self.trim_12_length_label.configure(text=f"Line Selected : {path[3]} ({length_line})")
        return path


    def populate_text_editor(self, text_widget, dictionary_content):
        text_widget.delete('1.0', "end")  # Clear previous content
        display_selection = self.treeview1.selection()
        for item in display_selection:
            selection_value = self.treeview1.item(item, 'values')
            text_widget.insert("end", f"{selection_value}\n")


    def populate_text_editor_2(self, text_widget, dictionary_content):
        text_widget.delete('1.0', "end")  # Clear previous content
        display_selection = self.treeview2.selection()
       
        for item in display_selection:
            selection_value = self.treeview2.item(item, 'values')
            text_widget.insert("end", f"{selection_value}\n")

    def create_context_menu(self):
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="Merge with previous", command=self.merge_previous)
        self.context_menu.add_command(label="Merge with next", command=self.merge_next)
        self.context_menu.add_command(label="Delete", command=self.delete_item)
     
        self.context_menu2 = tk.Menu(self.root, tearoff=0)
        self.context_menu2.add_command(label="Split", command=self.split_item)
        self.context_menu2.add_command(label="Translate", command=self.translate_word)
        self.context_menu2.add_command(label="Delete", command=self.delete_string)

    def create_context_menu_2(self):
        self.context_menu3 = tk.Menu(self.root, tearoff=0)
        self.context_menu3.add_command(label="Merge with previous", command=self.merge_previous_2)
        self.context_menu3.add_command(label="Merge with next", command=self.merge_next_2)
        self.context_menu3.add_command(label="Delete", command=self.delete_item_2)
     
        self.context_menu4 = tk.Menu(self.root, tearoff=0)
        self.context_menu4.add_command(label="Split", command=self.split_item_2)
        self.context_menu4.add_command(label="Translate", command=self.translate_word_2)

    def show_context_menu(self, event):
        treeview = event.widget
        item_id = treeview.identify_row(event.y)
        if item_id:
            treeview.selection_set(item_id)
            self.context_menu.post(event.x_root, event.y_root)

    def show_context_menu_2(self, event):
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
        self.context_menu2.post(event.x_root, event.y_root)

    def show_context_menu_editor_2(self, event):
        self.context_menu4.post(event.x_root, event.y_root)

    def unshow_context_menu_editor(self, event):
        self.context_menu2.unpost()

    def unshow_context_menu_editor_2(self, event):
        self.context_menu4.unpost()

    def merge_previous(self):
        selected_item = self.treeview1.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path(selected_item[0])
        print("Keys are : " +  str(keys))
        length_selection = len(keys)
        
        if selected_item:
            treeview = self.treeview1
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
                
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
                length = len(self.data1[self.file_name_1])
                self.data1[self.file_name_1].update(merged_item)
                self.trim_1_length_label.configure(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)

            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data1[self.file_name_1][allo])
                print(length)
                index = int(keys[2])

                print(self.data1[self.file_name_1][allo])
                
                split_list = self.data1[self.file_name_1][allo][item_text]
                split_list_2 = self.data1[self.file_name_1][allo][str(index - 1)]
                split_dict = {str(index -1) : split_list_2 + " " + split_list}
                print(split_dict)

                for i in range(index, length):
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                del self.data1[self.file_name_1][keys[1]][str(length)]
                trimmed_length = self.get_length_paragraphs()
                self.data1[self.file_name_1][allo].update(split_dict)
                self.trim_3_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data1[self.file_name_1][allo][sentences])
                
                index = int(keys[3])
                print(self.data1[self.file_name_1][allo][sentences])

                split_list_2 = self.data1[self.file_name_1][allo][sentences][str(index - 1)]
                split_list = self.data1[self.file_name_1][allo][sentences][str(index)]

                split_dict = {str(index - 1) : split_list_2 + " " + split_list}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][sentences][j] = self.data1[self.file_name_1][allo][sentences][h]

                del self.data1[self.file_name_1][keys[1]][sentences][str(length)]
                self.data1[self.file_name_1][allo][sentences].update(split_dict)
                trimmed_length = self.get_length_lines()
                self.trim_5_length_label.configure(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
    def merge_previous_2(self):
        selected_item = self.treeview2.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path_2(selected_item[0])
        print("Keys are : " +  str(keys))
        length_selection = len(keys)
        
        if selected_item:
            treeview = self.treeview2
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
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
                length = len(self.data2[self.file_name_2])
                self.data2[self.file_name_2].update(merged_item)
                self.trim_2_length_label.configure(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data2[self.file_name_2][allo])
                print(length)
                index = int(keys[2])

                print(self.data2[self.file_name_2][allo])
                
                split_list = self.data2[self.file_name_2][allo][item_text]
                split_list_2 = self.data2[self.file_name_2][allo][str(index - 1)]
                split_dict = {str(index -1) : split_list_2 + " " + split_list}
                print(split_dict)

                for i in range(index, length):
                    j = str(i)
                    h = str(i+1)
                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                del self.data2[self.file_name_2][keys[1]][str(length)]
                trimmed_length = self.get_length_paragraphs_2()
                self.data2[self.file_name_2][allo].update(split_dict)
                self.trim_4_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)
    
            if length_selection == 4:
                print("depth = 4 layers")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data2[self.file_name_2][allo][sentences])
                index = int(keys[3])
                print(self.data2[self.file_name_2][allo][sentences])
                
                split_list_2 = self.data2[self.file_name_2][allo][sentences][str(index - 1)]
                split_list = self.data2[self.file_name_2][allo][sentences][str(index)]

                split_dict = {str(index - 1) : split_list_2 + " " + split_list}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length, "Index : ", index)
                    j = str(i)
                    h = str(i+1)
                    self.data2[self.file_name_2][allo][sentences][j] = self.data2[self.file_name_2][allo][sentences][h]

                del self.data2[self.file_name_2][keys[1]][sentences][str(length)]
                self.data2[self.file_name_2][allo][sentences].update(split_dict)
                trimmed_length = self.get_length_lines_2()
                self.trim_6_length_label.configure(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

    def merge_next(self):
        selected_item = self.treeview1.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path(selected_item[0])
        print("Keys are : " +  str(keys))
        length_selection = len(keys)
        
        if selected_item:
            treeview = self.treeview1
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
                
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
                length = len(self.data1[self.file_name_1])
                self.data1[self.file_name_1].update(merged_item)
                self.trim_1_length_label.configure(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)


            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data1[self.file_name_1][allo])
                print(length)
                index = int(keys[2])

                print(self.data1[self.file_name_1][allo])
                
                split_list = self.data1[self.file_name_1][allo][item_text]
                split_list_2 = self.data1[self.file_name_1][allo][str(index + 1)]
                split_dict = {str(index) : split_list + " " + split_list_2}

                for i in range(index + 1, length):
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][j] = self.data1[self.file_name_1][allo][h]

                del self.data1[self.file_name_1][keys[1]][str(length)]
                trimmed_length = self.get_length_paragraphs()
                self.data1[self.file_name_1][allo].update(split_dict)
                self.trim_3_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data1[self.file_name_1][allo][sentences])
                index = int(keys[3])
                print(self.data1[self.file_name_1][allo][sentences])

                split_list = self.data1[self.file_name_1][allo][sentences][str(index)]
                split_list_2 = self.data1[self.file_name_1][allo][sentences][str(index + 1)]

                split_dict = {str(index) : split_list + " " + split_list_2}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][sentences][j] = self.data1[self.file_name_1][allo][sentences][h]

                del self.data1[self.file_name_1][keys[1]][sentences][str(length)]
                self.data1[self.file_name_1][allo][sentences].update(split_dict)
                trimmed_length = self.get_length_lines()
                self.trim_5_length_label.configure(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
    def merge_next_2(self):
        selected_item = self.treeview2.selection()
        print(selected_item[-1])

        keys = self.get_selected_item_path_2(selected_item[0])
        print("Keys are : " +  str(keys))
        length_selection = len(keys)
        
        if selected_item:
            treeview = self.treeview2
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
                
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
                length = len(self.data2[self.file_name_2])
                self.data2[self.file_name_2].update(merged_item)
                self.trim_2_length_label.configure(text=f"Chapters : {length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

            if length_selection == 3:
                print("length = 3")
                allo = int(keys[1])
                length = len(self.data2[self.file_name_2][allo])
                print(length)
                index = int(keys[2])

                print(self.data2[self.file_name_2][allo])
                
                split_list = self.data2[self.file_name_2][allo][item_text]
                split_list_2 = self.data2[self.file_name_2][allo][str(index + 1)]
                split_dict = {str(index) : split_list + " " + split_list_2}

                for i in range(index + 1, length):
                    j = str(i)
                    h = str(i+1)
                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                del self.data2[self.file_name_2][keys[1]][str(length)]
                trimmed_length = self.get_length_paragraphs_2()
                self.data2[self.file_name_2][allo].update(split_dict)
                self.trim_4_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data2[self.file_name_2][allo][sentences])
                
                index = int(keys[3])
                print(self.data2[self.file_name_2][allo][sentences])

                split_list = self.data1[self.file_name_1][allo][sentences][str(index)]
                split_list_2 = self.data1[self.file_name_1][allo][sentences][str(index + 1)]

                split_dict = {str(index) : split_list + " " + split_list_2}
                
                for i in range(index, length):
                    print(i)
                    print("Length : ", length + 1, "Index : ", index + 1)
                    j = str(i)
                    h = str(i+1)
                    self.data2[self.file_name_2][allo][sentences][j] = self.data2[self.file_name_2][allo][sentences][h]

                del self.data2[self.file_name_2][keys[1]][sentences][str(length)]
                self.data2[self.file_name_2][allo][sentences].update(split_dict)
                trimmed_length = self.get_length_lines_2()
                self.trim_6_length_label.configure(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

    def split_item(self):
        try:
            selected_text = self.text_widget_left.get("sel.first", "sel.last")
        except:
            selected_text = ""
        
        selected_item = self.treeview1.selection()
        if selected_item:
            treeview = self.treeview1
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            if selected_text in str(item_values):
                if selected_text == "," :
                    print("Good")
                
                keys = self.get_selected_item_path(selected_item[0])
                print("Keys are : " +  str(keys))
                length_selection = len(keys)
                print(length_selection)
                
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
                    self.trim_1_length_label.configure(text=f"Chapters : {length}")
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)

                if length_selection == 3:
                    print("length = 3")
                    allo = int(keys[1])
                    length = len(self.data1[self.file_name_1][allo])
                    print(length)
                    index = int(keys[2])

                    print(self.data1[self.file_name_1][allo])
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
                    self.trim_3_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)
        
                if length_selection == 4:
                    print("length = 4")
                    allo = int(keys[1])
                    sentences = keys[2]
                    length = len(self.data1[self.file_name_1][allo][sentences])
                    print(length)
                    index = int(keys[3])

                    print(self.data1[self.file_name_1][allo][sentences])
                    
                    split_list = self.data1[self.file_name_1][allo][sentences][item_text].split(selected_text)
                    split_dict = {str(index) : split_list[0] + selected_text, str(index + 1) :  split_list[1]}
                    
                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)
                        self.data1[self.file_name_1][allo][sentences][j] = self.data1[self.file_name_1][allo][sentences][h]

                    self.data1[self.file_name_1][allo][sentences].update(split_dict)
                    trimmed_length = self.get_length_lines()
                    self.trim_5_length_label.configure(text=f"Lines : {trimmed_length}")
                    self.clear_treeview(self.treeview1)
                    self.populate_treeview(self.treeview1, '', self.data1)
            else:
                print("Not in selected tree selection") 
                print(selected_text)
                print(item_values)
                print(type(item_values))

    def split_item_2(self):
        try:
            selected_text = self.text_widget_right.get("sel.first", "sel.last")
        except:
            selected_text = ""

        selected_item = self.treeview2.selection()
        if selected_item:
            treeview = self.treeview2
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            
            if selected_text in str(item_values):
                if selected_text == "," :
                    print("Good")
                
                keys = self.get_selected_item_path_2(selected_item[0])
                print("Keys are : " +  str(keys))
                length_selection = len(keys)
                print(length_selection)
                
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
                    self.trim_2_length_label.configure(text=f"Chapters : {length}")
                    self.clear_treeview(self.treeview2)
                    self.populate_treeview(self.treeview2, '', self.data2)

                if length_selection == 3:
                    print("length = 3")
                    allo = int(keys[1])
                    length = len(self.data2[self.file_name_2][allo])
                    print(length)
                    index = int(keys[2])

                    print(self.data2[self.file_name_2][allo])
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
                    self.trim_4_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                    self.clear_treeview(self.treeview2)
                    self.populate_treeview(self.treeview2, '', self.data2)
        
                if length_selection == 4:
                    print("length = 4")
                    allo = int(keys[1])
                    sentences = keys[2]
                    length = len(self.data2[self.file_name_2][allo][sentences])
                    print(length)
                    index = int(keys[3])

                    print(self.data2[self.file_name_2][allo][sentences])
                    split_list = self.data2[self.file_name_2][allo][sentences][item_text].split(selected_text)
                    split_dict = {str(index) : split_list[0] + selected_text, str(index + 1) :  split_list[1]}
                    
                    for i in range(length+1, index + 1, -1 ):
                        print(i)
                        print("Length : ", length + 1, "Index : ", index + 1)
                        j = str(i)
                        h = str(i-1)
                        self.data2[self.file_name_2][allo][sentences][j] = self.data2[self.file_name_2][allo][sentences][h]

                    self.data2[self.file_name_2][allo][sentences].update(split_dict)
                    trimmed_length = self.get_length_lines_2()
                    self.trim_6_length_label.configure(text=f"Lines : {trimmed_length}")
                    self.clear_treeview(self.treeview2)
                    self.populate_treeview(self.treeview2, '', self.data2)
            else:
                print("Not in selected tree selection") 
                print(selected_text)
                print(item_values)
                print(type(item_values))

    def delete_item(self):
        print("Delete")
        selected_item = self.treeview1.selection()
        if selected_item:
            print("Selected Item")
            treeview = self.treeview1
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            keys = self.get_selected_item_path(selected_item[0])          
            length_selection = len(keys)
            
            if length_selection == 2:
                length = len(self.data1[self.file_name_1])
                index = int(keys[1])
                
                for i in range(index, length):
                    self.data1[self.file_name_1][i] = self.data1[self.file_name_1][i+1]

                del self.data1[self.file_name_1][length]
                self.data1[self.file_name_1].update()
                length = len(self.data1[self.file_name_1])
                trimmed_length = self.get_length_paragraphs()
                trimmed_length_2 = self.get_length_lines()
                self.trim_1_length_label.configure(text=f"Chapters : {length}")
                self.trim_3_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.trim_5_length_label.configure(text=f"Lines : {trimmed_length_2}")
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
                trimmed_length = self.get_length_paragraphs()
                trimmed_length_2 = self.get_length_lines()
                self.data1[self.file_name_1][allo].update()
                self.trim_3_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.trim_5_length_label.configure(text=f"Lines : {trimmed_length_2}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
    
            if length_selection == 4:
                print("length = 4")
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data1[self.file_name_1][allo][sentences])
                index = int(keys[3])
                
                for i in range(index, length):
                    j = str(i)
                    h = str(i+1)
                    self.data1[self.file_name_1][allo][sentences][j] = self.data1[self.file_name_1][allo][sentences][h]
                
                del self.data1[self.file_name_1][keys[1]][keys[2]][str(length)]

                self.data1[self.file_name_1][allo][sentences].update()
                trimmed_length = self.get_length_lines()
                self.trim_5_length_label.configure(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)

    def delete_item_2(self):
        print("Delete")
        selected_item = self.treeview2.selection()

        if selected_item:
            print("Selected Item")
            treeview = self.treeview2
            item_id = selected_item[0]
            item_text = treeview.item(item_id, 'text')
            item_values = treeview.item(item_id, 'values')
            keys = self.get_selected_item_path_2(selected_item[0])          
            length_selection = len(keys)
            
            if length_selection == 2:
                length = len(self.data2[self.file_name_2])
                index = int(keys[1])
                
                for i in range(index, length):
                    self.data2[self.file_name_2][i] = self.data2[self.file_name_2][i+1]

                del self.data2[self.file_name_2][length]
                self.data2[self.file_name_2].update()
                length = len(self.data2[self.file_name_2])
                trimmed_length = self.get_length_paragraphs_2()
                trimmed_length_2 = self.get_length_lines_2()
                self.trim_2_length_label.configure(text=f"Chapters : {length}")
                self.trim_4_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.trim_6_length_label.configure(text=f"Lines : {trimmed_length_2}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

            if length_selection == 3:
                allo = int(keys[1])
                length = len(self.data2[self.file_name_2][allo])
                index = int(keys[2])

                for i in range(index, length):
                    j = str(i)
                    h = str(i+1)
                    self.data2[self.file_name_2][allo][j] = self.data2[self.file_name_2][allo][h]

                del self.data2[self.file_name_2][keys[1]][str(length)]
                trimmed_length = self.get_length_paragraphs_2()
                trimmed_length_2 = self.get_length_lines_2()
                self.data2[self.file_name_2][allo].update()
                self.trim_4_length_label.configure(text=f"Paragraphs : {trimmed_length}")
                self.trim_6_length_label.configure(text=f"Lines : {trimmed_length_2}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)
    
            if length_selection == 4:
                allo = int(keys[1])
                sentences = keys[2]
                length = len(self.data2[self.file_name_2][allo][sentences])
                index = int(keys[3])
                
                for i in range(index, length):
                    j = str(i)
                    h = str(i+1)
                    print(j)
                    print(h)
                    self.data2[self.file_name_2][allo][sentences][j] = self.data2[self.file_name_2][allo][sentences][h]
                
                del self.data2[self.file_name_2][keys[1]][keys[2]][str(length)]
                print(f"last address is : {length}")
                self.data2[self.file_name_2][allo][sentences].update()
                trimmed_length = self.get_length_lines_2()
                self.trim_6_length_label.configure(text=f"Lines : {trimmed_length}")
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)

    def delete_string(self):
        selected_item = self.treeview1.selection()
        print(selected_item[0])
        string = self.get_selected_item_path(selected_item[0])
        print(string)
        path_string = ''.join([f"[{key}]" for key in string])
        print(path_string)
        print("Done")

    def populate_treeview(self, treeview, parent, dictionary):
        for key, value in dictionary.items():
            if isinstance(value, dict):
                node_id = treeview.insert(parent, 'end', text=key)
                self.populate_treeview(treeview, node_id, value)
            else:
                treeview.insert(parent, 'end', text=key, values=(value,))

    def clear_treeview(self, treeview):
        treeview.delete(*treeview.get_children())

    def save_expanded_nodes(self, treeview):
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
        for item in expanded:
            treeview.item(item, open=True)

    def refresh_treeview(self, treeview, dictionary):
        expanded_nodes = self.save_expanded_nodes(treeview)
        print(f"expanded_nodes are {expanded_nodes}")
        self.clear_treeview(treeview)
        self.populate_treeview(treeview, '', dictionary)
        print(expanded_nodes)
        self.restore_expanded_nodes(treeview, expanded_nodes)

    def swap_trees(self):
        self.clear_treeview(self.treeview1)
        self.clear_treeview(self.treeview2)
        self.populate_treeview(self.treeview1, '', self.data2)
        self.populate_treeview(self.treeview2, '', self.data1)
        self.data1, self.data2 = self.data2, self.data1

    def select_primary_file(self):
        file_path = filedialog.askopenfilename(title="Select Primary File")
        if file_path:
            file_name_with_extension = os.path.basename(file_path)
            self.file_name_1, file_extension = os.path.splitext(file_name_with_extension)
            self.primary_file_path.set(file_path)
            
    def select_secondary_file(self):
        file_path = filedialog.askopenfilename(title="Select Secondary File")
        if file_path:
            file_name_with_extension = os.path.basename(file_path)
            self.file_name_2, file_extension = os.path.splitext(file_name_with_extension)
            self.secondary_file_path.set(file_path)

    def chapter_cut_1(self):
        file_path = self.primary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                content = content.strip()
                chapters = re.split(r'\n\n\n', content)
                tree_format = enumerate(chapters, start=1)
                self.data1 = {self.file_name_1 : dict(tree_format)}
                self.clear_treeview(self.treeview1)
                self.populate_treeview(self.treeview1, '', self.data1)
                trimmed_length = len(chapters)
                self.trim_1_length_label.configure(text=f"Chapters : {trimmed_length}")

    def chapter_cut_2(self):
        file_path = self.secondary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                content = content.strip()
                chapters = re.split(r'\n\n\n', content)
                tree_format = enumerate(chapters, start=1)
                self.data2 = {self.file_name_2 : dict(tree_format)}
                self.clear_treeview(self.treeview2)
                self.populate_treeview(self.treeview2, '', self.data2)
                trimmed_length = len(chapters)
                self.trim_2_length_label.configure(text=f"Chapters : {trimmed_length}")

    def paragraph_cut_1(self):
        for chapter, text in self.data1[self.file_name_1].items():
            self.data1[self.file_name_1][chapter] = self.paragraph_to_dict(text)
        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)
        trimmed_length = self.get_length_paragraphs()
        self.trim_3_length_label.configure(text=f"Paragraphs : {trimmed_length}")

    def paragraph_to_dict(self, text):
        sentences = re.split(r'\n\n', text)
        return {f"{i+1}": sentence for i, sentence in enumerate(sentences)}

    def paragraph_cut_2(self):
        for chapter, text in self.data2[self.file_name_2].items():
            self.data2[self.file_name_2][chapter] = self.paragraph_to_dict(text)
        self.clear_treeview(self.treeview2)
        self.populate_treeview(self.treeview2, '', self.data2)
        trimmed_length = self.get_length_paragraphs_2()
        self.trim_4_length_label.configure(text=f"Paragraphs : {trimmed_length}")

    def line_cut_1(self):
        for chapter, paragraphs, in self.data1[self.file_name_1].items():
            for paragraph, text in paragraphs.items():
                self.data1[self.file_name_1][chapter][paragraph] = self.sentences_to_dict(text)
        self.clear_treeview(self.treeview1)
        self.populate_treeview(self.treeview1, '', self.data1)
   
        file_path = self.primary_file_path.get()
        if file_path:
            print("Hello World")
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'([.:;])', content)
        trimmed_length = self.get_length_lines()
        print(trimmed_length)
        self.trim_5_length_label.configure(text=f"Lines : {trimmed_length}")

    def sentences_to_dict(self, text):
        sentences = re.split(r'(?<=[.!?]) +', text)
        return {f"{i+1}": sentence for i, sentence in enumerate(sentences)}

    def line_cut_2(self):
        for chapter, paragraphs, in self.data2[self.file_name_2].items():
            for paragraph, text in paragraphs.items():
                self.data2[self.file_name_2][chapter][paragraph] = self.sentences_to_dict(text)
        self.clear_treeview(self.treeview2)
        self.populate_treeview(self.treeview2, '', self.data2)
        
        file_path = self.secondary_file_path.get()
        if file_path:
            with open(file_path, 'r') as file:
                content = file.read()
                chapters = re.split(r'([.:;])', content)
        trimmed_length = self.get_length_lines_2()
        print(trimmed_length)
        self.trim_6_length_label.configure(text=f"Lines : {trimmed_length}")

    def get_length_paragraphs(self):
        total_length = 0
        my_dict = self.data1
        for layer1_key, layer1_value in my_dict.items():
            for layer2_key, layer2_value in layer1_value.items():
                total_length += len(layer2_value)
        return total_length

    def get_length_lines(self):
        total_length = 0
        my_dict = self.data1
        for layer1_key, layer1_value in my_dict.items():
            for layer2_key, layer2_value in layer1_value.items():
                for layer3_key, layer3_value in layer2_value.items():
                    total_length += len(layer3_value)
        return total_length

    def get_length_paragraphs_2(self):
        total_length = 0
        my_dict = self.data2
        for layer1_key, layer1_value in my_dict.items():
            for layer2_key, layer2_value in layer1_value.items():
                total_length += len(layer2_value)
        return total_length

    def get_length_lines_2(self):
        total_length = 0
        my_dict = self.data2
        for layer1_key, layer1_value in my_dict.items():
            for layer2_key, layer2_value in layer1_value.items():
                for layer3_key, layer3_value in layer2_value.items():
                    total_length += len(layer3_value)
        return total_length

    def get_length_lines_chapter(self):
        total_length = 0
        selected_item = self.treeview1.selection()
        keys = self.get_selected_item_path(selected_item[0])          
        my_dict = self.data1[keys[0]][keys[1]]
        for layer1_key, layer1_value in my_dict.items():
            total_length += len(layer1_value)
        return total_length

    def get_length_lines_chapter_2(self):
        total_length = 0
        selected_item = self.treeview2.selection()
        keys = self.get_selected_item_path_2(selected_item[0])          
        my_dict = self.data2[keys[0]][keys[1]]
        for layer1_key, layer1_value in my_dict.items():
            total_length += len(layer1_value)
        return total_length

    def difference_lines(self):
        pass

    def generate(self):
        self.save_parallel_corpus(self.data1, self.data2)

    def create_font_selection_widget(self, parent_frame):
        # Frame for selection lists
        selection_frame = ctk.CTkFrame(parent_frame, fg_color="transparent")
        selection_frame.pack(side=tk.TOP, fill=tk.X)

        # Font size selection
        font_size = ctk.CTkComboBox(selection_frame, values=[str(i) for i in [8, 10, 12, 14, 16, 18, 20, 22, 24]], width=60)
        font_size.set("12") 
        font_size.pack(side=tk.LEFT, padx=2)

        # Font family selection
        available_fonts = list(font.families())
        default_font = "Arial" if "Arial" in available_fonts else available_fonts[0]
        font_family = ctk.CTkComboBox(selection_frame, values=available_fonts, width=150)
        font_family.set(default_font)
        font_family.pack(side=tk.LEFT, padx=2, fill=tk.X, expand=True)

        # Frame for checkboxes
        style_frame = ctk.CTkFrame(parent_frame, fg_color="transparent")
        style_frame.pack(side=tk.TOP, fill=tk.X, pady=5)

        # Font style options
        bold_var = tk.IntVar()
        bold_check = ctk.CTkCheckBox(style_frame, text="Bold", variable=bold_var)
        bold_check.pack(side=tk.LEFT, padx=10)

        italic_var = tk.IntVar()
        italic_check = ctk.CTkCheckBox(style_frame, text="Italic", variable=italic_var)
        italic_check.pack(side=tk.LEFT, padx=10)

        # Return the widgets as a dictionary
        return {
            "font_size": font_size,
            "font_family": font_family,
            "bold_var": bold_var,
            "italic_var": italic_var
        }

    def save_parallel_corpus(self, dict1 , dict2):
        # Retrieve font settings from the left and right font widgets
        left_font_size = int(self.left_font['font_size'].get())
        left_font_family = self.left_font['font_family'].get()
        left_bold = 'bold' if self.left_font['bold_var'].get() else 'normal'
        left_italic = 'italic' if self.left_font['italic_var'].get() else ''

        right_font_size = int(self.right_font['font_size'].get())
        right_font_family = self.right_font['font_family'].get()
        right_bold = 'bold' if self.right_font['bold_var'].get() else 'normal'
        right_italic = 'italic' if self.right_font['italic_var'].get() else ''

        # Create a new Word document
        doc = Document()

        # Function to apply font settings to a paragraph
        def apply_font_style(paragraph, font_size, font_family, bold, italic):
            if paragraph.runs:
                run = paragraph.runs[0]  # Get the first run in the paragraph
                run.font.size = Pt(font_size)
                run.font.name = font_family
                run.bold = True if bold == 'bold' else False
                run.italic = True if italic == 'italic' else False

        # Function to recursively iterate over 4-layered dictionaries and add to doc

        for key1 in dict1.keys():
            value1 = dict1[key1]
            value2 = dict2.get(self.file_name_2, '')

            # If value1 and value2 are dictionaries, iterate deeper
            if isinstance(value1, dict) and isinstance(value2, dict):
                for key2 in value1.keys():
                    sub_value1 = value1[key2]
                    sub_value2 = value2.get(key2, '')

                    if isinstance(sub_value1, dict) and isinstance(sub_value2, dict):
                        for key3 in sub_value1.keys():
                            sub_sub_value1 = sub_value1[key3]
                            sub_sub_value2 = sub_value2.get(key3, '')

                            if isinstance(sub_sub_value1, dict) and isinstance(sub_sub_value2, dict):
                                for key4 in sub_sub_value1.keys():
                                    final_value1 = sub_sub_value1[key4]
                                    final_value2 = sub_sub_value2.get(key4, '')

                                    # Add the parallel content from both dictionaries
                                    left_paragraph = doc.add_paragraph(final_value1)
                                    right_paragraph = doc.add_paragraph(final_value2)
                                    apply_font_style(left_paragraph, left_font_size, left_font_family, left_bold, left_italic)
                                    apply_font_style(right_paragraph, right_font_size, right_font_family, right_bold, right_italic)
                            else:
                                left_paragraph = doc.add_paragraph(sub_sub_value1)
                                right_paragraph = doc.add_paragraph(sub_sub_value2)
                                apply_font_style(left_paragraph, left_font_size, left_font_family, left_bold, left_italic)
                                apply_font_style(right_paragraph, right_font_size, right_font_family, right_bold, right_italic)
                    else:
                        left_paragraph = doc.add_paragraph(sub_value1)
                        right_paragraph = doc.add_paragraph(sub_value2)
                        apply_font_style(left_paragraph, left_font_size, left_font_family, left_bold, left_italic)
                        apply_font_style(right_paragraph, right_font_size, right_font_family, right_bold, right_italic)
            else:
                left_paragraph = doc.add_paragraph(value1)
                right_paragraph = doc.add_paragraph(value2)
                apply_font_style(left_paragraph, left_font_size, left_font_family, left_bold, left_italic)
                apply_font_style(right_paragraph, right_font_size, right_font_family, right_bold, right_italic)
        file_path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word documents", "*.docx")],
            title="Save Parallel Corpus"
        )

        # Save the document if a file path is selected
        if file_path:
            doc.save(file_path)
            print(f"Document saved to {file_path}")

    def focus_treeview1(self, event):
        self.treeview1.focus_set()  # Set focus to the first Treeview

    def focus_treeview2(self, event):
        self.treeview2.focus_set()  # Set focus to the second Treeview

    def prevent_shift_right_treeview1(self, event):
        """Prevent opening of branches in treeview1 when Shift + Right is pressed."""
        if event.state & 0x0001:  # Check if Shift is pressed
            return "break"  # Cancel the default opening behavior
        return

    def prevent_shift_left_treeview2(self, event):
        """Prevent closing of branches in treeview2 when Shift + Left is pressed."""
        if event.state & 0x0001:  # Check if Shift is pressed
            return "break"  # Cancel the default closing behavior
        return


if __name__ == "__main__":
    ctk.set_appearance_mode("System")
    ctk.set_default_color_theme("blue")
    root = ctk.CTk()
    app = FileProcessorApp(root)
    root.mainloop()
