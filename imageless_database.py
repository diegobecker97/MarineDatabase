# all imports
import tkinter as tk
from tkinter import messagebox
from tkinter.constants import GROOVE
from tkinter import ttk
from datetime import date
import pathlib
import openpyxl


class Database:
    def __init__(self, master):
        # variables  must be initially declared in init.
        # some variables used in search, save and update functions
        self.row_num = None
        self.found = None
        self.sheet = None
        self.file = None
        self._root = master  # uses master instead of root. this is for safety
        self._root.title("Marine Creature Registration System")
        # programs inputs are connected - generates registration and date
        self._date = tk.StringVar()
        self._registration = tk.IntVar()
        self.search_var = tk.StringVar()

        # user input area 1 variables
        self.sci_name_var = tk.StringVar()
        self.diet_var = tk.StringVar()
        self.species_var = tk.StringVar()
        self.nickname_var = tk.StringVar()

        # radio and selection values
        self.radio_diet = tk.IntVar()
        self.diet = "Unknown"
        self.value = 0  # Initialize self.value here

        # user input area 2 variables
        self.biome_var = tk.StringVar()
        self.details_var = tk.StringVar()
        self.genus_var = tk.StringVar()
        self.phenotypes_var = tk.StringVar()

        # Instance attributes initialized in save method
        self.r1 = self._registration.get()
        # the following aren't too necessary , but I included in case
        self.cn1 = None
        self.s1 = None
        self.d2 = None
        self.d3 = None
        self.c1 = None
        self.d1 = None
        self.n1 = None
        self.ep1 = None
        self.t1 = None
        self.d4 = None
        self.t2 = None

        # instance attributes initialized in search method
        self.x1 = None
        self.x2 = None
        self.x3 = None
        self.x4 = None
        self.x5 = None
        self.x6 = None
        self.x7 = None
        self.x8 = None
        self.x9 = None
        self.x10 = None
        self.x11 = None
        self.x12 = None

        # important for save and update functions
        self.text = None
        self.catalogue_no = None
        self.reg_no_position = None
        self.reg_number = None

        # Check for spreadsheet and create if necessary
        self._check_spreadsheet()

        # Initialize current date
        self._find_date()

        # Generate next registration number
        self._registration_no()

        # Create the UI
        self._create_ui()

    def _check_spreadsheet(self):
        self._file_path = 'Marine_Creatures_Data.xlsx'  # checks for name of spreadsheet
        self._file = pathlib.Path(self._file_path)
        if not self._file.exists():
            self._create_spreadsheet()  # function to create spreadsheet if name not found

    def _create_spreadsheet(self):
        self._file = openpyxl.Workbook()
        self._sheet = self._file.active  # creates the spreadsheet
        # sets the columns names for the spreadsheet
        self._sheet['A1'] = "Registration Number"
        self._sheet['B1'] = "Scientific Name"
        self._sheet['C1'] = "Species"
        self._sheet['D1'] = "Diet"
        self._sheet['E1'] = "Date Registered"
        self._sheet['F1'] = "Endangerment Rating"
        self._sheet['G1'] = "Diet"
        self._sheet['H1'] = "Nickname"
        self._sheet['I1'] = "Biome"
        self._sheet['J1'] = "Genus"
        self._sheet['K1'] = "Additional Details"
        self._sheet['L1'] = "Distinguishable Features"

        self._file.save(self._file_path)  # saves under name mentioned in create spreadsheet function

    def _create_ui(self):
        # Define colors
        background = "#001F3F"  # Dark blue background
        frame_bg = "#F0F8FF"  # Light blue frame background
        frame_fg = "#003366"  # Darker blue frame foreground
        button_bg = "#1E90FF"  # Dodger blue button background
        header_bg = "#4682B4"  # Steel blue header background
        a13 = "arial 13"  # shortened font
        input_font = "arial 10"  # shortened font for input area

        # Main frame
        self.main_frame = tk.Frame(self._root, bg=background)
        self.main_frame.pack(padx=0, pady=0, fill=tk.BOTH, expand=True)

        # Top frame
        top_frame = tk.Frame(self.main_frame, bg="#f2f2f2")
        top_frame.pack(side=tk.TOP, fill=tk.X, padx=0, pady=0)

        # Header label
        header_name_label = tk.Label(top_frame, text="Diego Becker", bg=header_bg, height=3, anchor='e')
        header_name_label.pack(side=tk.TOP, fill=tk.X, padx=0, pady=0)
        header_name_label.config(anchor='e', padx=10)

        # Title label
        self.title_label = tk.Label(top_frame, text="Marine Creature Registration", height=2, bg=button_bg,
                                    fg="#fff", font='arial 20 bold')
        self.title_label.pack(side=tk.TOP, fill=tk.X)

        # Search bar and button
        self._search_bar = tk.Entry(top_frame, textvariable=self.search_var, width=15, bd=2, font='arial 20')
        self._search_bar.place(x=820, y=70)

        self._search_button = tk.Button(top_frame, text="Search", width=12, pady=6, bg=button_bg,
                                        fg="white", font="arial 13 bold", command=self.search)
        self._search_button.place(x=1060, y=66)

        # ###################### REG AND DATE AREA ###############################
        # Registration number label and entry
        self._reg_number_label = tk.Label(self.main_frame, text="Registration Number:", font=a13,
                                          bg=background, fg="#fff")
        self._reg_number_label.place(x=30, y=150)

        self._reg_entry = tk.Entry(self.main_frame, width=15, textvariable=self._registration, font="arial 10")
        self._reg_entry.place(x=200, y=150)
        self._reg_entry.config(state="readonly")

        # Date label and entry
        self._date_label = tk.Label(self.main_frame, text="Date Registered:", font="arial 13", bg=background, fg="#fff")
        self._date_label.place(x=430, y=150)

        self._date_entry = tk.Entry(self.main_frame, textvariable=self._date, width=15, font="arial 10")
        self._date_entry.place(x=580, y=150)
        self._date_entry.config(state="readonly")

        # ######### USER INPUT AREA 1 ###############
        input_area_1 = tk.LabelFrame(self.main_frame, text="Creature Details", font=20, bd=2, width=900,
                                     bg=frame_bg, fg=frame_fg, height=250, relief=GROOVE)
        input_area_1.place(x=30, y=200)

        # set up all the labels and input for the input area 1, left side

        # scientific name input and label
        self.scientific_name_label = tk.Label(input_area_1, text="Scientific Name:", font=a13,
                                              bg=frame_bg, fg=frame_fg)
        self.scientific_name_label.place(x=30, y=50)
        self.scientific_name_entry = tk.Entry(input_area_1, textvariable=self.sci_name_var, width=20, font=input_font)
        self.scientific_name_entry.place(x=200, y=50)

        # diet entry
        self.diet_label = tk.Label(input_area_1, text="Diet:", font=a13,
                                   bg=frame_bg, fg=frame_fg)
        self.diet_label.place(x=30, y=100)
        self.diet_entry = tk.Entry(input_area_1, textvariable=self.diet_var, width=20, font=input_font)
        self.diet_entry.place(x=200, y=100)

        # dietary classification and radio buttons
        self.diet_label = tk.Label(input_area_1, text="Dietary Classification:", font=a13,
                                   bg=frame_bg, fg=frame_fg)
        self.diet_label.place(x=30, y=150)

        self.herbivore_option = tk.Radiobutton(input_area_1, text="Herbivore", variable=self.radio_diet,
                                               value=1, bg=frame_bg, fg=frame_fg, command=self.selection)
        self.herbivore_option.place(x=20, y=180)

        self.carnivore_option = tk.Radiobutton(input_area_1, text="Carnivore", variable=self.radio_diet,
                                               value=2, bg=frame_bg, fg=frame_fg, command=self.selection)
        self.carnivore_option.place(x=120, y=180)

        self.omnivore_option = tk.Radiobutton(input_area_1, text="Omnivore", variable=self.radio_diet,
                                              value=3, bg=frame_bg, fg=frame_fg, command=self.selection)
        self.omnivore_option.place(x=220, y=180)

        self.unknown_option = tk.Radiobutton(input_area_1, text="Unknown", variable=self.radio_diet,
                                             value=4, bg=frame_bg, fg=frame_fg, command=self.selection)
        self.unknown_option.place(x=320, y=180)

        # right hand side of input area 1
        # species entry
        self.species_label = tk.Label(input_area_1, text="Species:", font=a13,
                                      bg=frame_bg, fg=frame_fg)
        self.species_label.place(x=500, y=50)
        self.species_entry = tk.Entry(input_area_1, textvariable=self.species_var, width=20, font=input_font)
        self.species_entry.place(x=680, y=50)

        # endangerment entry
        self.endangerment_label = tk.Label(input_area_1, text="Endangerment Rating:", font=a13,
                                           bg=frame_bg, fg=frame_fg)
        self.endangerment_label.place(x=500, y=100)
        self.endangered_box = ttk.Combobox(input_area_1, values=['Least Concern', 'Near Threatened',
                                                                 'Vulnerable', 'Endangered', 'Critically Endangered'],
                                           width=22,
                                           font=input_font, state="r")
        self.endangered_box.place(x=680, y=100)
        self.endangered_box.set("Select Endangered Rating")

        # nickname input area
        self.nickname_label = tk.Label(input_area_1, text="Common Name:", font=a13,
                                       bg=frame_bg, fg=frame_fg)
        self.nickname_label.place(x=500, y=150)
        self.nickname_entry = tk.Entry(input_area_1, textvariable=self.nickname_var, width=20, font=input_font)
        self.nickname_entry.place(x=680, y=150)

        # INPUT AREA 2 table
        input_area_2 = tk.LabelFrame(self.main_frame, text="Additional Details", font=20, bd=2, width=900,
                                     bg=frame_bg, fg=frame_fg, height=250, relief=GROOVE)
        input_area_2.place(x=30, y=470)

        # estimated period input area
        self.biome_label = tk.Label(input_area_2, text="Biome:", font=a13,
                                    bg=frame_bg, fg=frame_fg)
        self.biome_label.place(x=30, y=50)
        self.biome_entry = tk.Entry(input_area_2, textvariable=self.biome_var,
                                    width=20, font=input_font)
        self.biome_entry.place(x=200, y=50)

        # details input area
        self.details_label = tk.Label(input_area_2, text="Details:", font=a13,
                                      bg=frame_bg, fg=frame_fg)
        self.details_label.place(x=30, y=100)
        self.details_entry = tk.Entry(input_area_2, textvariable=self.details_var, width=50, font=input_font)
        self.details_entry.place(x=30, y=150)

        # genus input area
        self.genus_label = tk.Label(input_area_2, text="Genus:", font=a13,
                                    bg=frame_bg, fg=frame_fg)
        self.genus_label.place(x=500, y=50)
        self.genus_entry = tk.Entry(input_area_2, textvariable=self.genus_var, width=20, font=input_font)
        self.genus_entry.place(x=680, y=50)

        # phenotypes input area
        self.phenotypes_label = tk.Label(input_area_2, text="Distinguishable Features:", font=a13,
                                         bg=frame_bg, fg=frame_fg)
        self.phenotypes_label.place(x=500, y=100)
        self.phenotypes_entry = tk.Entry(input_area_2, textvariable=self.phenotypes_var, width=50, font=input_font)
        self.phenotypes_entry.place(x=500, y=150)

        # ########### RIGHT SIDE PANEL

        # right hand panel buttons
        self.help_button = tk.Button(self.main_frame, text="Help", width=19, height=2,
                                     font="arial 12 bold", bg=button_bg, command=self.show_help)
        self.help_button.place(x=1000, y=210)

        self.update_button = tk.Button(self.main_frame, text="Update", width=19, height=2,
                                       font="arial 12 bold", bg=button_bg, command=self.update, state="disabled")
        self.update_button.place(x=1000, y=290)

        self.credits_button = tk.Button(self.main_frame, text="Credits", width=19, height=2, font="arial 12 bold",
                                        bg=button_bg, command=self.show_credits)
        self.credits_button.place(x=1000, y=370)

        self.save_button = tk.Button(self.main_frame, text="Save", width=19, height=2,
                                     font="arial 12 bold", bg='#87CEEB', command=self.save)
        self.save_button.place(x=1000, y=450)

        self.reset_button = tk.Button(self.main_frame, text="Reset", width=19, height=2, font="arial 12 bold",
                                      bg=button_bg, command=self.clear)
        self.reset_button.place(x=1000, y=530)

        self.exit_button = tk.Button(self.main_frame, text="Exit", width=19, height=2, font="arial 12 bold",
                                     bg=button_bg, command=self.exit)
        self.exit_button.place(x=1000, y=610)

    @staticmethod
    def exit():
        root.destroy()  # just closes program

    def search(self):
        try:
            # Reset the registration number each time a new search is performed
            self.reg_number = None

            # Open workbook and set up variables
            self.file = openpyxl.load_workbook(self._file_path)
            self.sheet = self.file.active
            text = self.search_var.get()
            self.x1 = 0
            self.found = False  # makes sure that registration number is linked to an existing entry
            for row in self.sheet.iter_rows(min_row=2, max_col=12, max_row=self.sheet.max_row):
                for cell in row:
                    if cell.value == int(text):
                        x1, x2, x3, x4, x5, x6, x7, x8, x9, x10, x11, x12 = [c.value for c in row]

                        self.sci_name_var.set(x2)
                        self.diet_var.set(x4)
                        self.species_var.set(x3)
                        self._date.set(x5)
                        self.diet = x7

                        # selection function reversed
                        if self.diet == "Herbivore":
                            self.radio_diet.set(1)
                        elif self.diet == "Carnivore":
                            self.radio_diet.set(2)
                        elif self.diet == "Omnivore":
                            self.radio_diet.set(3)
                        elif self.diet == "Unknown":
                            self.radio_diet.set(4)

                        self.nickname_var.set(x8)
                        self.biome_var.set(x9)
                        self.endangered_box.set(x6)
                        self.details_var.set(x11)
                        self.genus_var.set(x10)
                        self.phenotypes_var.set(x12)

                        self.update_button.config(state='normal')
                        self.save_button.config(state='disabled')
                        self.found = True
                        self.reg_number = x1  # Set the found registration number
                        return  # Exit the method once a match is found

            if not self.found:
                messagebox.showerror("Error", "Record not found")
                self.clear()
        except ValueError:  # incase an invalid registration number is somehow entered (impossible)
            messagebox.showerror("Error", "Please enter a valid registration number")
            self.clear()

    def update(self):
        # assigning all variables with column numbers for the spreadsheet - this cna be simplified
        self.cn1 = self.sci_name_var.get()
        self.s1 = self.species_var.get()
        self.d2 = self.diet_var.get()
        self.d3 = self._date.get()
        self.c1 = self.endangered_box.get()
        self.selection()  # use selection function to make sure its right (not much point)
        self.d1 = self.diet
        self.n1 = self.nickname_var.get()
        self.ep1 = self.biome_var.get()
        self.t1 = self.genus_var.get()
        self.d4 = self.details_var.get()
        self.t2 = self.phenotypes_var.get()

        self.file = openpyxl.load_workbook(self._file_path)
        self.sheet = self.file.active

        # make sure reg number exists
        if self.reg_number is not None:
            for row in self.sheet.iter_rows(min_row=2, max_row=self.sheet.max_row, max_col=1):
                if row[0].value == self.reg_number:
                    self.row_num = row[0].row
                    break

            # Update the corresponding cells in the row found
            self.sheet.cell(column=2, row=self.row_num, value=self.cn1)
            self.sheet.cell(column=3, row=self.row_num, value=self.s1)
            self.sheet.cell(column=4, row=self.row_num, value=self.d2)
            self.sheet.cell(column=5, row=self.row_num, value=self.d3)
            self.sheet.cell(column=6, row=self.row_num, value=self.c1)
            self.sheet.cell(column=7, row=self.row_num, value=self.d1)
            self.sheet.cell(column=8, row=self.row_num, value=self.n1)
            self.sheet.cell(column=9, row=self.row_num, value=self.ep1)
            self.sheet.cell(column=10, row=self.row_num, value=self.t1)
            self.sheet.cell(column=11, row=self.row_num, value=self.d4)
            self.sheet.cell(column=12, row=self.row_num, value=self.t2)

            self.file.save(self._file_path)

            messagebox.showinfo("Info", "Data Updated Successfully")

            self.clear()
        else:  # if invalid registration number is entered (not existing reg number)
            messagebox.showerror("Error", "Registration Number not found!")

    def save(self):  # saves the user input into the spreadsheet
        self.r1 = self._registration.get()
        self.cn1 = self.sci_name_var.get()
        self.s1 = self.species_var.get()
        self.d2 = self.diet_var.get()
        self.d3 = self._date.get()
        self.c1 = self.endangered_box.get()
        self.d1 = self.diet  # Use the diet string instead of the radio_diet variable
        self.n1 = self.nickname_var.get()
        self.ep1 = self.biome_var.get()
        self.t1 = self.genus_var.get()
        self.d4 = self.details_var.get()
        self.t2 = self.phenotypes_var.get()

        # check to see that all data is inputted
        if self.cn1 == "" or self.c1 == "Select Endangered Rating" or self.d2 == "" or self.s1 == "" \
                or self.n1 == "" or self.ep1 == "" or self.t1 == "" or self.d4 == "" or self.t2 == "":
            messagebox.showerror("Error", "All Data Must Be Entered!")
        else:
            file = openpyxl.load_workbook(self._file_path)
            sheet = file.active
            new_row = sheet.max_row + 1  # goes to next row with empty values
            sheet.cell(column=1, row=new_row, value=self.r1)
            sheet.cell(column=2, row=new_row, value=self.cn1)
            sheet.cell(column=3, row=new_row, value=self.s1)
            sheet.cell(column=4, row=new_row, value=self.d2)
            sheet.cell(column=5, row=new_row, value=self.d3)
            sheet.cell(column=6, row=new_row, value=self.c1)
            sheet.cell(column=7, row=new_row, value=self.d1)
            sheet.cell(column=8, row=new_row, value=self.n1)
            sheet.cell(column=9, row=new_row, value=self.ep1)
            sheet.cell(column=10, row=new_row, value=self.t1)
            sheet.cell(column=11, row=new_row, value=self.d4)
            sheet.cell(column=12, row=new_row, value=self.t2)

            file.save(self._file_path)
            messagebox.showinfo("Success", "Data saved successfully.")

            self.clear()
            self._registration_no()
    
    def clear(self):  # resets the user inputs from the tables to make the program clear (for next user input)
        self.sci_name_var.set('')
        self.diet_var.set('')
        self.species_var.set('')
        self.nickname_var.set('')
        self.biome_var.set('')
        self.genus_var.set('')
        self.details_var.set('')
        self.phenotypes_var.set('')
        self.endangered_box.set("Select Endangered Rating")
        self._find_date()  # finds the current date to reset old date

        self._registration_no()  # refreshes the registration number to get new registration number

        self.save_button.config(state='normal')  # make save function enabled after being cleared
        self.scientific_name_entry.config(state='normal')
        self.update_button.config(state='disabled')  # make update function disabled until the suer searches something

        self.radio_diet.set(0)  # clears the radio

    def _find_date(self):  # finds date for date registered
        today = date.today()
        d1 = today.strftime("%d/%m/%Y")
        self._date.set(d1)

    def _registration_no(self):  # finds new registration number
        file = openpyxl.load_workbook(self._file_path)
        sheet = file.active
        row = sheet.max_row

        max_row_value = sheet.cell(row=row, column=1).value

        try:
            self._registration.set(max_row_value + 1)
            # add 1 to the previous registration number in column.
            # makes so that the rows will have a new registration number on it
        except TypeError:
            self._registration.set(1)  # incase there is something wrong

    def selection(self):
        # Fetch the current value of self.radio_diet
        self.value = self.radio_diet.get()

        if self.value == 1:
            self.diet = "Herbivore"
        elif self.value == 2:
            self.diet = "Carnivore"
        elif self.value == 3:
            self.diet = "Omnivore"
        else:
            self.diet = "Unknown"

        # print(self.diet) used for testing function

    @staticmethod
    def show_help():  # simple window with help text
        help_text = (
            """
    Species Endangerment Level Checker

    This program helps you determine the endangerment level of a species. Follow these steps to use the program:

    1. Input Species Name: Enter the name of the species you want to check.
    2. Search: The program will search for the species in the database.
    3. View Results: The program will display the endangerment level of the species. 
    The possible endangerment levels are:
        - Critically Endangered: Extremely high risk of extinction in the wild in the immediate future.
        - Endangered: Very high risk of extinction in the wild in the near future.
        - Vulnerable: High risk of extinction in the wild in the medium-term future.
        - Near Threatened: Close to qualifying for a threatened category in the near future.
        - Least Concern: Widespread and abundant in the wild.

    Once the data is submitted, it will save to an attached spreadsheet that can either be access directly by the user, 
    or search using the registration number through the program to view or update the data submission.
    """
        )
        messagebox.showinfo("Help", help_text)

    @staticmethod
    def show_credits():  # simple credits window with text
        credits_text = (
            "Credits:\n\n"
            "The Amazing Creator: Diego Becker\n\n"
            "Colour Choice: Coolors Website\n\n"
            "Text Generation: ChatGPT\n\n"
            "Wireframe Design: Wireframe.cc\n\n"
            "Inspiration and Role Model: Stephen Ye\n\n"
        )
        messagebox.showinfo("Credits", credits_text)


if __name__ == "__main__":
    root = tk.Tk()
    app = Database(root)
    root.geometry("1250x740+210+100")  # set size of window
    root.config(bg="#0D3B29")  # set background of window
    root.mainloop()
