from tkinter import *
from tkinter import ttk, filedialog
from PIL import Image, ImageTk
import os
import openpyxl
import cv2


'''
    Author : Prajyot Pawar
    About: NEET Analyser Program.
    Open-Source : This Program is Open Source (The Code is Free To Use).

'''


class App(Tk):

    def __init__(self):

        super().__init__()

        ''' Settings '''

        # Dimensions
        self.WIDTH = 1050
        self.HEIGHT = 600
        self.geometry(str(self.WIDTH) + 'x' + str(self.HEIGHT))
        self.title('NEET ANALYZER')
        icon = PhotoImage(file='img/rsmlogo.png')
        self.iconphoto(False, icon)
        self.resizable(False,False)

        # Background Image.
        # Add code here later

        # Frames
        self.CONTAINER_FRAME = Frame(
            self, width=400, height=580, relief=SUNKEN, bg='#32a852').place(x=10, y=10)
        Label(self, text='Extractor', font=('sans-serif', 28),
              bg='#32a852', fg='white').place(x=20, y=20)

        self.DATAFRAME = Frame(self, width=self.WIDTH -
                               430, height=150, bg='#32a8a8').place(x=420, y=10)
        Label(self, text='STATS', font=('sans-serif', 20),
              bg='#32a8a8', fg='white').place(x=430, y=20)

        self.DISPLAYFRAME = Frame(
            self, width=self.WIDTH - 430, height=420, bg='#e8e3e3').place(x=420, y=170)

        # HTML GLOBALS
        self.NAMES = []
        self.ROLLS = []
        self.GENDERS = []
        self.PHY_MARKS = []
        self.CHEM_MARKS = []
        self.BIO_MARKS = []
        self.TOTAL_MARKS = []
        self.AIRS = []
        self.CATEGORY = []
        self.CATEGORY_RANK = []
        self.PWD = []
        self.CATEGORY_PWD_RANK = []
        self.TOTALS = []

        self.name = ''
        self.rollno = ''
        self.gender = ''
        self.phy_marks = ''
        self.chem_marks = ''
        self.bio_marks = ''
        self.total_marks = ''
        self.AIR = ''
        self.category = ''
        self.category_rank = ''
        self.pwd = ''
        self.category_pwd_rank = ''
        self.total = ''

        # GLOBALS TKINTER
        self.HTMLINPUT_PATH = StringVar()
        self.HTMLOUTPUT_PATH = StringVar()
        self.EXCELINPUT_PATH = StringVar()
        self.EXCELOUPUT_PATH = StringVar()

        self.TOTAL_STUDENTS = StringVar()
        self.TOTAL_CATEGORY = StringVar()
        self.HIGHEST = StringVar()
        self.LOWEST = StringVar()
        self.CATEGORY_LIST = StringVar()

        self.WHICH_OPTION = StringVar()

        # Globals
        self.CATEGORIES = {}
        self.DATASET = {}
        self.FILE = {}
        self.HEADS = []
        self.CATS = []
        self.LIST_FOR_LISTBOX = []
        self.highest_mark = 0
        self.lowest_mark = 0
        self.MAX_ROW = 1
        self.MAX_COL = 1
        self.HTMLTOEXCEL_PATH = ''
        self.COMMON_PATH = ''
        self.NEETFILE_PATH = ''
        self.ROLLNO_idx = 1
        self.TOTAL_idx = 1
        self.test_var = 0
        self.X_COORDINATE = 0
        self.Y_COORDINATE = 0
        self.CORD_AND_FIELD = []

    def CreateExcel(self):
        workbook = openpyxl.Workbook()
        sheet = workbook.active

        sheet.cell(row=1, column=1).value = "RollNo"
        sheet.cell(row=1, column=2).value = "Name"
        sheet.cell(row=1, column=3).value = "Gender"
        sheet.cell(row=1, column=4).value = "Category"
        sheet.cell(row=1, column=5).value = "AIR"
        sheet.cell(row=1, column=6).value = "CategoryRank"
        sheet.cell(row=1, column=7).value = "PhysicsMarks"
        sheet.cell(row=1, column=8).value = "BiologyMarks"
        sheet.cell(row=1, column=9).value = "ChemistryMarks"
        sheet.cell(row=1, column=10).value = "TotalPercentile"
        sheet.cell(row=1, column=11).value = "TotalMarks"
        sheet.cell(row=1, column=12).value = "PWD"
        sheet.cell(row=1, column=13).value = "PWDRank"

        for var in range(1, len(self.ROLLS)):
            sheet.cell(row=var+1, column=1).value = self.ROLLS[var]

        for var in range(1, len(self.NAMES)):
            sheet.cell(row=var+1, column=2).value = self.NAMES[var]

        for var in range(1, len(self.GENDERS)):
            sheet.cell(row=var+1, column=3).value = self.GENDERS[var]

        for var in range(1, len(self.CATEGORY)):
            sheet.cell(row=var+1, column=4).value = self.CATEGORY[var]

        for var in range(1, len(self.AIRS)):
            sheet.cell(row=var+1, column=5).value = self.AIRS[var]

        for var in range(1, len(self.CATEGORY_RANK)):
            sheet.cell(row=var+1, column=6).value = self.CATEGORY_RANK[var]

        for var in range(1, len(self.PHY_MARKS)):
            sheet.cell(row=var+1, column=7).value = float(self.PHY_MARKS[var])

        for var in range(1, len(self.BIO_MARKS)):
            sheet.cell(row=var+1, column=8).value = float(self.BIO_MARKS[var])

        for var in range(1, len(self.CHEM_MARKS)):
            sheet.cell(row=var+1, column=9).value = float(self.CHEM_MARKS[var])

        for var in range(1, len(self.TOTAL_MARKS)):
            sheet.cell(
                row=var+1, column=10).value = float(self.TOTAL_MARKS[var])

        for var in range(1, len(self.PWD)):
            sheet.cell(row=var+1, column=11).value = int(self.TOTALS[var])

        for var in range(1, len(self.PWD)):
            sheet.cell(row=var+1, column=12).value = self.PWD[var]

        for var in range(1, len(self.CATEGORY_PWD_RANK)):
            sheet.cell(
                row=var+1, column=13).value = self.CATEGORY_PWD_RANK[var]

        # SORT THE EXCEL FILE ACCORDING TO MARKS
        TEMP_DATA = []

        for row in sheet.iter_rows(min_row=2, values_only=True):
            TEMP_DATA.append(row)

        TEMP_DATA.sort(key=lambda x: x[10], reverse=True)
        sheet.delete_rows(2, sheet.max_row)

        for row in TEMP_DATA:
            sheet.append(row)

        x = sheet[2]
        y = [cell.value for cell in x]
        self.highest_mark = y[10]
        self.MAX_ROW = sheet.max_row + 1
        x = sheet[self.MAX_ROW - 1]
        y = [cell.value for cell in x]
        self.lowest_mark = y[10]

        # SAVING

        if self.HTMLOUTPUT_PATH.get() != '':
            self.HTMLTOEXCEL_PATH += self.HTMLOUTPUT_PATH.get() + '/NEET.xlsx'
            workbook.save(self.HTMLTOEXCEL_PATH)
        else:
            self.HTMLTOEXCEL_PATH += os.getcwd() + '/NEET.xlsx'
            workbook.save(self.HTMLTOEXCEL_PATH)

        TEMP_DATA.clear()

    ###########################################################################

    def getFile(self, path):
        ''' loading the file. '''
        workbook = openpyxl.load_workbook(path)
        sheet = workbook.active

        # Get The Indexes
        indexes = []

        count = 1
        l = len(self.FILE)
        for row in sheet[1]:
            for key in self.FILE:
                if (row.value) == key:
                    indexes.append(count)
                    break
            count += 1

        # Store it in the File
        index = 0
        while index < len(indexes):
            for col in sheet.iter_cols(min_row=indexes[index], min_col=1, values_only=True):
                for elem in col:
                    self.FILE[self.HEADS[index]].append(elem)
                index += 1

    def getCategories(self, path):

        # This Function Extracts all the categories from the file.
        workbook = openpyxl.load_workbook(path)
        sheet = workbook.active

        # Rows And Cols
        self.MAX_ROW = sheet.max_row + 1
        self.MAX_COL = sheet.max_column + 1

        # Adding Head and Data to sheet
        head = sheet[1]
        for elem in head:
            self.HEADS.append(elem.value)
            self.FILE[elem.value] = []

        # loop through the sheet.
        for row in range(1, self.MAX_ROW):
            for col in range(1, self.MAX_COL):
                cell_obj = sheet.cell(row=row, column=col)
                temp = str(cell_obj.value)

                # Add All the Categories to the list.

                if 'category' in temp.lower():
                    self.ROW_INDEX = row
                    self.COL_INDEX = col
                    for r in range(1, self.MAX_ROW):
                        cats = sheet.cell(row=r, column=col)
                        if str((cats.value)).lower() not in self.CATEGORIES and isinstance(cats.value, str):
                            self.CATEGORIES.update(
                                {str(cats.value).lower(): []})
                            
                    break

         # Add Rollno too.
        for row in range(1, self.MAX_ROW):
            for col in range(1, self.MAX_COL):
                cell_obj = sheet.cell(row=row, column=col)
                temp = str(cell_obj.value)

                if 'rollno' in temp.lower():
                    self.ROLLNO_idx = col
                    break

        # to get total or marks
        for row in range(1, self.MAX_ROW):
            for col in range(1, self.MAX_COL):
                cell_obj = sheet.cell(row=row, column=col)
                temp = str(cell_obj.value)

                if 'totalmarks' == temp.lower() or 'marks' == temp.lower() or 'total' == temp.lower():
                    self.TOTAL_idx = col
                    break
        
        if 'category' in self.CATEGORIES:
            self.CATEGORIES.pop("category")  # Remove Category

        # Cats
        self.CATS = list(self.CATEGORIES)

    def CalculateData(self):
        ''' Calculate all the Data '''
        self.DATASET.update({'total_students': (self.MAX_ROW - 1)})
        self.DATASET.update({'categories': (len(self.CATEGORIES))})
        self.DATASET.update({'highest': self.highest_mark})
        self.DATASET.update({'lowest': self.lowest_mark})

    def Classify(self, path):
        ''' Classifier '''
        worksheet = openpyxl.load_workbook(path)
        sheet = worksheet.active

        # Classify the Students according to category

        data = []
        for cat in self.CATEGORIES.keys():
            count = 0
            for row in range(2, self.MAX_ROW):
                cel = sheet.cell(row=row, column=self.COL_INDEX)

                ''' Here we are storing the classifying students '''
                if str(cel.value).lower() == cat:
                    (self.CATEGORIES.get(cat)).append(row)

        ''' Store it to files (excel)'''
        t = []
        for elem in self.CATEGORIES.keys():
            data.clear()

            new_ws = openpyxl.Workbook()
            new_sheet = new_ws.active

            temp = self.CATEGORIES[elem][:]
            count = 1

            for i in temp:
                for x in range(1, self.MAX_COL):
                    if x == self.TOTAL_idx:
                        new_sheet.cell(row=count, column=x).value = int(
                            sheet.cell(row=i, column=x).value)
                    else:
                        new_sheet.cell(row=count, column=x).value = sheet.cell(
                            row=i, column=x).value

                count += 1

            for row in new_sheet.iter_rows(min_row=1, values_only=True):
                data.append(row)

            data.sort(key=lambda x: x[self.TOTAL_idx - 1], reverse=True)
            new_sheet.delete_rows(1, self.MAX_ROW)

            t = sheet[1]
            new_sheet.append(x.value for x in t)
            for row in data:
                new_sheet.append(row)

            if self.COMMON_PATH != '':
                new_ws.save(self.COMMON_PATH +
                            '/{}_students.xlsx'.format(elem))
                new_ws.close()

            else:
                new_ws.save(os.getcwd() + '/{}_students.xlsx'.format(elem))
                new_ws.close()

        # sort the sheet
        for row in sheet.iter_rows(min_row=2, values_only=True):
            data.append(row)

        data.sort(key=lambda x: x[self.TOTAL_idx - 1], reverse=True)
        sheet.delete_rows(1, self.MAX_ROW)

        sheet.append(x.value for x in t)

        for row in data:
            sheet.append(row)

        # Calculate Highest and Lowest
        x = sheet[2]
        self.MAX_ROW = sheet.max_row
        y = [c.value for c in x]
        self.highest_mark = y[self.TOTAL_idx-1]
        x = sheet[self.MAX_ROW]
        y = [c.value for c in x]
        self.lowest_mark = y[self.TOTAL_idx-1]

        if self.COMMON_PATH != '':
            worksheet.save(self.COMMON_PATH + '/NEET.xlsx')
            self.NEETFILE_PATH += self.COMMON_PATH + '/NEET.xlsx'
            worksheet.close()

        else:
            worksheet.save(os.getcwd() + '/NEET.xlsx')
            self.NEETFILE_PATH += os.getcwd() + '/NEET.xlsx'
            worksheet.close()

    def scrapper(self, path):

        # Open the Html File
        with open(str(f"{self.HTMLINPUT_PATH.get()}/{path}"), 'r') as file:

            # Name
            count = 0

            for line in file:
                if count == 128:  # name
                    self.name += line

                if count == 109:  # rollno
                    self.rollno += line

                if count == 157:  # Gender
                    self.gender += line

                if count == 178:
                    self.total += line  # Total

                if count == 218:  # AIR
                    self.AIR += line

                if count == 173:  # phy
                    self.phy_marks += line

                if count == 186:  # chem
                    self.chem_marks += line

                if count == 200:  # bio
                    self.bio_marks += line

                if count == 213:  # total
                    self.total_marks += line

                if count == 236:  # category
                    self.category += line

                if count == 239:  # category rank
                    self.category_rank += line

                if count == 245:  # category pwd rank
                    self.category_pwd_rank += line

                if count == 242:  # pwd
                    self.pwd += line

                count += 1

            self.name = self.name.replace(
                '''                                    <span id="ctl00_ContentPlaceHolder1_lblName">''', '')
            self.name = self.name.replace('</span>', '')

            self.rollno = self.rollno.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_lblrollno">''', '')
            self.rollno = self.rollno.replace('</span></strong>', '')

            self.gender = self.gender.replace(
                '''                                    <span id="ctl00_ContentPlaceHolder1_lblGender">''', '')
            self.gender = self.gender.replace('</span>', '')

            self.AIR = self.AIR.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_lblrank">''', '')
            self.AIR = self.AIR.replace('</span>', '')

            self.phy_marks = self.phy_marks.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_pblphysics">''', '')
            self.phy_marks = self.phy_marks.replace('</span>', '')

            self.chem_marks = self.chem_marks.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_lblchemistry">''', '')
            self.chem_marks = self.chem_marks.replace('</span>', '')

            self.bio_marks = self.bio_marks.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_lblbiology">''', '')
            self.bio_marks = self.bio_marks.replace('</span>', '')

            self.total_marks = self.total_marks.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_lbltotalp">''', '')
            self.total_marks = self.total_marks.replace('</span>', '')

            self.category = self.category.replace(
                '''                                    <span id="ctl00_ContentPlaceHolder1_lblcategory">''', '')
            self.category = self.category.replace('</span>', '')

            self.category_rank = self.category_rank.replace(
                '''                                    <span id="ctl00_ContentPlaceHolder1_lblcategory_Rank">''', '')
            self.category_rank = self.category_rank.replace('</span>', '')

            self.category_pwd_rank = self.category_pwd_rank.replace(
                '''                                    <span id="ctl00_ContentPlaceHolder1_lblph_Rank">''', '')
            self.category_pwd_rank = self.category_pwd_rank.replace(
                '</span>', '')

            self.pwd = self.pwd.replace(
                '''                                    <span id="ctl00_ContentPlaceHolder1_lblph">''', '')
            self.pwd = self.pwd.replace('</span>', '')

            self.total = self.total.replace(
                '''                                        <span id="ctl00_ContentPlaceHolder1_lbltotal">''', '')
            self.total = self.total.replace('</span>', '')

            self.name = self.name.replace('\n', '')
            self.rollno = self.rollno.replace('\n', '')
            self.gender = self.gender.replace('\n', '')
            self.phy_marks = self.phy_marks.replace('\n', '')
            self.chem_marks = self.chem_marks.replace('\n', '')
            self.bio_marks = self.bio_marks.replace('\n', '')
            self.total_marks = self.total_marks.replace('\n', '')
            self.AIR = self.AIR.replace('\n', '')
            self.category = self.category.replace('\n', '')
            self.category_rank = self.category_rank.replace('\n', '')
            self.pwd = self.pwd.replace('\n', '')
            self.category_pwd_rank = self.category_pwd_rank.replace('\n', '')
            self.total = self.total.replace('\n', '')

            self.NAMES.append(self.name)
            self.ROLLS.append(self.rollno)
            self.GENDERS.append(self.gender)
            self.AIRS.append(self.AIR)
            self.PHY_MARKS.append(self.phy_marks)
            self.CHEM_MARKS.append(self.chem_marks)
            self.BIO_MARKS.append(self.bio_marks)
            self.TOTAL_MARKS.append(self.total_marks)
            self.CATEGORY_RANK.append(self.category_rank)
            self.CATEGORY_PWD_RANK.append(self.category_pwd_rank)
            self.CATEGORY.append(self.category)
            self.PWD.append(self.pwd)
            self.TOTALS.append(self.total)

            self.name = ''
            self.rollno = ''
            self.gender = ''
            self.phy_marks = ''
            self.chem_marks = ''
            self.bio_marks = ''
            self.total_marks = ''
            self.AIR = ''
            self.category = ''
            self.category_rank = ''
            self.pwd = ''
            self.category_pwd_rank = ''
            self.total = ''

    def Read(self):
        for file in os.listdir(self.HTMLINPUT_PATH.get()):
            self.scrapper(file)

        self.CreateExcel()
        self.COMMON_PATH += self.HTMLTOEXCEL_PATH
        self.getCategories(self.COMMON_PATH)
        self.COMMON_PATH = self.COMMON_PATH.replace('/NEET.xlsx', '')
        self.Classify(self.HTMLTOEXCEL_PATH)
        self.getFile(self.NEETFILE_PATH)
        self.CalculateData()

        self.TOTAL_STUDENTS.set("Total : {}".format(
            self.DATASET['total_students']))
        self.TOTAL_CATEGORY.set(
            "Category : {}".format(self.DATASET['categories']))
        self.HIGHEST.set("Highest: {}".format(self.DATASET['highest']))
        self.LOWEST.set("Lowest : {}".format(self.DATASET['lowest']))
        self.CATEGORY_LIST.set("{}".format(
            [x for x in self.CATEGORIES.keys()]))

        # Display Frame #####################################################

        if self.COMMON_PATH != '':
            wb = openpyxl.load_workbook(self.COMMON_PATH + '/NEET.xlsx')

        else:
            wb = openpyxl.load_workbook(os.getcwd() + '/NEET.xlsx')

        sheet = wb.active

        for r in sheet.iter_rows(min_row=1, values_only=True):
            self.LIST_FOR_LISTBOX.append(r)

        self.list_of_students = StringVar(value=self.LIST_FOR_LISTBOX)
        self.listbox = Listbox(self.DISPLAYFRAME, height=26, width=77, bg="#e8e3e3",
                               activestyle='dotbox', font="Helvetica", fg="Black", listvariable=self.list_of_students)

        self.listbox.place(x=420, y=170)
        wb.close()
        #####################################################################

        
        self.COMMON_PATH = ''
        self.HTMLTOEXCEL_PATH = ''
        self.NEETFILE_PATH = ''
        self.CATEGORIES.clear()
        # self.HEADS.clear()
        self.DATASET.clear()
        self.LIST_FOR_LISTBOX.clear()

    def Analyze(self):
        ''' This is for Excel Files (direct)'''

        self.getCategories(self.EXCELINPUT_PATH.get())
        self.COMMON_PATH = ''
        self.COMMON_PATH += self.EXCELOUPUT_PATH.get()
        self.Classify(self.EXCELINPUT_PATH.get())
        self.getFile(self.NEETFILE_PATH)
        self.CalculateData()

        self.TOTAL_STUDENTS.set("Total : {}".format(
            self.DATASET['total_students']))
        self.TOTAL_CATEGORY.set(
            "Category : {}".format(self.DATASET['categories']))
        self.HIGHEST.set("Highest: {}".format(self.DATASET['highest']))
        self.LOWEST.set("Lowest : {}".format(self.DATASET['lowest']))
        self.CATEGORY_LIST.set("{}".format(
            [x for x in self.CATEGORIES.keys()]))

        # Display Frame #####################################################

        if self.COMMON_PATH != '':
            wb = openpyxl.load_workbook(self.COMMON_PATH + '/NEET.xlsx')
            self.NEETFILE_PATH += self.COMMON_PATH + '/NEET.xlsx'
        else:
            wb = openpyxl.load_workbook(os.getcwd() + '/NEET.xlsx')
            self.NEETFILE_PATH += os.getcwd() + '/NEET.xlsx'
        sheet = wb.active

        for r in sheet.iter_rows(min_row=1, values_only=True):
            self.LIST_FOR_LISTBOX.append(r)

        self.list_of_students = StringVar(value=self.LIST_FOR_LISTBOX)
        self.listbox = Listbox(self.DISPLAYFRAME, height=26, width=77, bg="#e8e3e3",
                               activestyle='dotbox', font="Helvetica", fg="Black", listvariable=self.list_of_students)

        self.listbox.place(x=420, y=170)
        wb.close()
        #####################################################################

        
        self.COMMON_PATH = ''
        self.HTMLTOEXCEL_PATH = ''
        self.NEETFILE_PATH = ''
        self.CATEGORIES.clear()
        self.DATASET.clear()
        self.LIST_FOR_LISTBOX.clear()

    def Create(self):

        # Main Code Here

        img_path = self.photoinput.get()

        # Some Config
        font1 = cv2.FONT_HERSHEY_COMPLEX
        fontScale1 = 0.8  # Variable
        color1 = (cv2.COLOR_YUV2BGR_NV12)  # (B, G, R)
        thickness1 = 1
        lineType1 = cv2.LINE_AA
        bottomLeftOrigin = False

        main_counter = 0
        outer_count = 0
        #self.names = self.FILE.get(self.HEADS[0])

        while outer_count <= len(self.FILE[self.HEADS[0]]):

            image = cv2.imread(img_path)

            count = 0
            while count <= len(self.CORD_AND_FIELD):

                try:
                    field = self.CORD_AND_FIELD[count][0]
                    coord = self.CORD_AND_FIELD[count][1]
                    temp = self.FILE.get(field)

                    try:
                        img_text = cv2.putText(image, str(
                            temp[main_counter]), coord, font1, fontScale1, color1, thickness1, lineType1, bottomLeftOrigin)
                    except:
                        break

                except:
                    break

                count += 1

            if self.photooutput.get() != '':
                cv2.imwrite(str(self.photooutput.get() + f"/{outer_count}.png"), img_text)
                

            else:
                cv2.imwrite(str(os.getcwd() + f"/{outer_count}.png"), img_text)
                

            main_counter += 1
            outer_count += 1

    def open_panel(self):
        ''' This Function opens the image'''

        ''' some functions '''
        def photoIn_fn(e):
            self.photoinput.delete(0, END)

        def photoOut_fn(e):
            self.photooutput.delete(0, END)

        def find_photo():

            def get_cord(e):
                self.X_COORDINATE = e.x
                self.Y_COORDINATE = e.y

                def selected(e):
                    self.CORD_AND_FIELD.append(
                        (self.WHICH_OPTION.get(), (self.X_COORDINATE, self.Y_COORDINATE)))

                    CB.destroy()

                CB = ttk.Combobox(self.PHOTO, width=20,
                                  textvariable=self.WHICH_OPTION)
                CB["values"] = self.HEADS
                CB.current(0)
                CB.place(x=self.X_COORDINATE, y=self.Y_COORDINATE)
                CB.bind('<<ComboboxSelected>>', selected)

            filename = filedialog.askopenfilename(initialdir=os.getcwd(), title="Select a File", filetypes=[
                                                  ("Photo files", ".png .jpeg .jpg"), ("all files", "*.*")])
            self.photoinput.delete(0, END)
            self.photoinput.insert(0, filename)

            ''' Load Image '''
            img = Image.open(filename)
            img_size = img.size

            self.PHOTO = Toplevel(self)
            self.PHOTO.title('Image Opener')
            
            

            SIZE = 0.8
            if img_size[0] > 1000 and img_size[1] > 700:
                new_img = img.resize(
                    (int(img_size[0] - (img_size[0] * SIZE)), int(img_size[1] - (img_size[1] * SIZE))))
                img_size = new_img.size
                self.PHOTO.geometry(str(img_size[0]) + 'x' + str(img_size[1]))
                
                renderIMG = ImageTk.PhotoImage(new_img)
                imgLabel = Label(self.PHOTO, image=renderIMG)
                imgLabel.image = renderIMG
                imgLabel.place(x=0, y=0)

                self.PHOTO.bind('<Double-Button-1>', get_cord) ##

            else:
                self.PHOTO.geometry(str(img_size[0]) + 'x' + str(img_size[1]))
                renderIMG = ImageTk.PhotoImage(img)
                imgLabel = Label(self.PHOTO, image=renderIMG)
                imgLabel.image = renderIMG
                imgLabel.place(x=0, y=0)

                self.PHOTO.bind('<Double-Button-1>', get_cord)

        def store_photo():
            filename = filedialog.askdirectory(
                initialdir=os.getcwd(), title="Select file")
            self.photooutput.insert(0, filename)
            self.photooutput.delete(0, END)
            self.photooutput.insert(0, filename)

        self.CERT_PANEL = Toplevel(self)
        self.CERT_PANEL.geometry("400x200")
        self.CERT_PANEL.title('Choose certificate')

        SHIFT = 20
        self.photoinput = Entry(self.CERT_PANEL, width=30, relief=SUNKEN)
        self.photoinput.insert(0, '(Path of Image)')
        self.photoinput.bind('<FocusIn>', photoIn_fn)
        self.photoinput.place(x=20, y=SHIFT)
        Button(self.CERT_PANEL, text="Open", bg='#e6e6df',
               width=5, command=find_photo).place(x=310, y=SHIFT)

        self.photooutput = Entry(self.CERT_PANEL, width=30, relief=SUNKEN)
        self.photooutput.insert(0, 'Save Location (Default:Current Directory)')
        self.photooutput.bind('<FocusIn>', photoOut_fn)
        self.photooutput.place(x=20, y=SHIFT + 50)
        Button(self.CERT_PANEL, text="Location", bg='#e6e6df',
               width=5, command=store_photo).place(x=310, y=SHIFT + 50)

        Button(self.CERT_PANEL, text="Create Certificate", bg='#e6e6df',
               command=self.Create).place(x=20, y=SHIFT + 100)

    def main(self):
        ''' This Function Contains the Structure of the Program. '''

        def htmlfn_fn(e):
            self.htmlinput.delete(0, END)

        def htmlOfn_fn(e):
            self.htmloutput.delete(0, END)

        def excel_fn(e):
            self.excelinput.delete(0, END)

        def excelO_fn(e):
            self.exceloutput.delete(0, END)

        ''' Find Functions '''

        def find_html():
            filename = filedialog.askdirectory(
                initialdir=os.getcwd(), title="Select file")
            self.HTMLINPUT_PATH.set(filename)
            self.htmlinput.delete(0, END)
            self.htmlinput.insert(0, filename)

        def store_html():
            filename = filedialog.askdirectory(
                initialdir=os.getcwd(), title="Select file")
            self.HTMLOUTPUT_PATH.set(filename)
            self.htmloutput.delete(0, END)
            self.htmloutput.insert(0, filename)

        def find_excel():
            filename = filedialog.askopenfilename(initialdir=os.getcwd(), title="Select a File", filetypes=[
                                                  ("Excel files", ".xlsx .xls"), ("all files", "*.*")])
            self.EXCELINPUT_PATH.set(filename)
            self.excelinput.delete(0, END)
            self.excelinput.insert(0, filename)

        def store_excel():
            filename = filedialog.askdirectory(
                initialdir=os.getcwd(), title="Select file")
            self.EXCELOUPUT_PATH.set(filename)
            self.exceloutput.delete(0, END)
            self.exceloutput.insert(0, filename)

        def clear():
            self.listbox.delete(0, END)

        # HTML LOADER
        Label(self.CONTAINER_FRAME, text="HTML LOADER", font=(
            'sans-serif', 16), bg='#32a852', fg='white').place(x=20, y=90)
        HTML_SHIFT = 130
        self.htmlinput = Entry(self.CONTAINER_FRAME, width=30, relief=SUNKEN)
        self.htmlinput.insert(0, '(Path of Html Folder)')
        self.htmlinput.bind('<FocusIn>', htmlfn_fn)
        self.htmlinput.place(x=20, y=HTML_SHIFT)
        Button(self.CONTAINER_FRAME, text="Find", bg='#e6e6df',
               width=5, command=find_html).place(x=310, y=HTML_SHIFT)

        self.htmloutput = Entry(self.CONTAINER_FRAME, width=30, relief=SUNKEN)
        self.htmloutput.insert(0, 'Save Location (Default:Current Directory)')
        self.htmloutput.bind('<FocusIn>', htmlOfn_fn)
        self.htmloutput.place(x=20, y=HTML_SHIFT + 50)
        Button(self.CONTAINER_FRAME, text="Find", bg='#e6e6df', width=5,
               command=store_html).place(x=310, y=HTML_SHIFT + 50)

        Button(self.CONTAINER_FRAME, text="Load", bg='#e6e6df', width=5,
               command=self.Read).place(x=20, y=HTML_SHIFT + 100)

        # Direct Excel File
        EXCEL_SHIFT = 350
        Label(self.CONTAINER_FRAME, text="EXCEL FILE LOADER", font=(
            'sans-serif', 16), bg='#32a852', fg='white').place(x=20, y=300)
        self.excelinput = Entry(self.CONTAINER_FRAME, width=30, relief=SUNKEN)
        self.excelinput.insert(0, '(Path of Excel File)')
        self.excelinput.bind('<FocusIn>', excel_fn)
        self.excelinput.place(x=20, y=EXCEL_SHIFT)
        Button(self.CONTAINER_FRAME, text="Find", bg='#e6e6df',
               width=5, command=find_excel).place(x=310, y=EXCEL_SHIFT)

        self.exceloutput = Entry(self.CONTAINER_FRAME, width=30, relief=SUNKEN)
        self.exceloutput.insert(0, 'Save Location (Default:Current Directory)')
        self.exceloutput.bind('<FocusIn>', excelO_fn)
        self.exceloutput.place(x=20, y=EXCEL_SHIFT + 50)
        Button(self.CONTAINER_FRAME, text="Find", bg='#e6e6df', width=5,
               command=store_excel).place(x=310, y=EXCEL_SHIFT + 50)

        Button(self.CONTAINER_FRAME, text="Analyze", bg='#e6e6df',
               width=5, command=self.Analyze).place(x=20, y=EXCEL_SHIFT + 100)

        # Create Cerifiacte
        self.OPEN_CERT_BUT = Button(self.CONTAINER_FRAME, text="Open Certificate", bg='#e6e6df', height=3,
               width=17, command=self.open_panel )
        self.OPEN_CERT_BUT.place(x=20, y=EXCEL_SHIFT + 170)

        ''' STATS FRAME '''
        DATA_SHIFT = 50
        self.TOTAL_STUDENTS.set("Total : 0")
        self.TOTAL_CATEGORY.set("Category: 0")
        self.HIGHEST.set("Highest : 0")
        self.LOWEST.set("Lowest: 0")
        self.CATEGORY_LIST.set("[]")
        Label(self.DATAFRAME, textvariable=self.TOTAL_STUDENTS, bg='#32a8a8',
              fg='white', font=('sans-serif', 16)).place(x=430, y=DATA_SHIFT)
        Label(self.DATAFRAME, textvariable=self.TOTAL_CATEGORY, bg='#32a8a8',
              fg='white', font=('sans-serif', 16)).place(x=520, y=DATA_SHIFT)
        Label(self.DATAFRAME, textvariable=self.HIGHEST, bg='#32a8a8',
              fg='white', font=('sans-serif', 16)).place(x=650, y=DATA_SHIFT)
        Label(self.DATAFRAME, textvariable=self.LOWEST, bg='#32a8a8',
              fg='white', font=('sans-serif', 16)).place(x=750, y=DATA_SHIFT)
        Button(self.CONTAINER_FRAME, text="Clear Pallete",
               bg='#e6e6df', command=clear).place(x=870, y=DATA_SHIFT)

        Label(self.DATAFRAME, text='Category:', bg='#32a8a8', fg='white',
              font=('sans-serif', 23)).place(x=430, y=DATA_SHIFT + 30)

        Label(self.DATAFRAME, textvariable=self.CATEGORY_LIST, bg='#32a8a8',
              fg='white', font=('sans-serif', 16)).place(x=430, y=DATA_SHIFT + 60)


if __name__ == '__main__':
    win = App()
    win.main()
    win.mainloop()

