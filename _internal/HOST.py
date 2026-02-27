from tkinter import *
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
import openpyxl
from openpyxl import load_workbook, Workbook
from PIL import ImageTk, Image
import os, sys, time, random
import pathlib, shutil
from tkcalendar import Calendar, DateEntry
from datetime import date
import pandas as pd
import time
from tkinter import messagebox
from flask_babel import Babel
import operator as op

os.path.dirname(sys.argv[0])
current_directory = os.path.dirname(__file__)
file_path = pathlib.Path(__file__).parent.resolve()
final_path = os.path.join(file_path,"Speech Therapy Database")

def open_app():
    global new_path_visit, new_path, level, new_path_visit2, participant_name
    participant_name=''


    def open2():
        global counter_positive, counter_negative, sound_img, counter, counter_prepost, score, final_score, key_score, key_score_old, level, selected_sheet,  run, score1, score2, score3, score4, word, temp, new_path_visit, new_path, new_path2, new_path_visit2, participant_name, orderedWords, answers
        counter_prepost = 1
        score1 = 0
        score2 = 0
        score3 = 0
        score4 = 0
        temp = 0
        level=0
        orderedWords, answers=[], []
        def treat():

            def print_text(int):
                if int ==1:
                    return ('Pre-treatment Assessment')
                elif int ==3:
                    return ('Post-treatment Assessment')
            pre_post_window = Toplevel(root)
            pre_post_window.attributes('-fullscreen',True)
            pre_post_window.title(print_text(var_session.get()))
            index = []
            get1 = var_pre_post1.get()
            if get1 != 0:
                index.append(get1-1)
            get2 = var_pre_post2.get()
            if get2 != 0:
                index.append(get2-1)
            get3 = var_pre_post3.get()
            if get3 != 0:
                index.append(get3-1)
            get4 = var_pre_post4.get()
            if get4 != 0:
                index.append(get4-1)
            get5 = var_pre_post5.get()
            if get5 != 0:
                index.append(get5-1)
            get6 = var_pre_post6.get()
            if get6 != 0:
                index.append(get6-1)
            get7 = var_pre_post7.get()
            if get7 != 0:
                index.append(get7-1)
            get8 = var_pre_post8.get()
            if get8 != 0:
                index.append(get8-1)
            get9 = var_pre_post9.get()
            if get9 != 0:
                index.append(get9-1)
            get10 = var_pre_post10.get()
            if get10 != 0:
                index.append(get10-1)
            get11 = var_pre_post11.get()
            if get11 != 0:
                index.append(get11-1)
            get12 = var_pre_post12.get()
            if get12 != 0:
                index.append(get12-1)
            get13 = var_pre_post13.get()
            if get13 != 0:
                index.append(get13-1)
            get14 = var_pre_post14.get()
            if get14 != 0:
                index.append(get14-1)
            get15 = var_pre_post15.get()
            if get15 != 0:
                index.append(get15-1)
            get16 = var_pre_post16.get()
            if get16 != 0:
                index.append(get16-1)
            get17 = var_pre_post17.get()
            if get17 != 0:
                index.append(get17-1)
            get18 = var_pre_post18.get()
            if get18 != 0:
                index.append(get18-1)
            get19 = var_pre_post19.get()
            if get19 != 0:
                index.append(get19-1)
            get20 = var_pre_post20.get()
            if get20 != 0:
                index.append(get20-1)
            get21 = var_pre_post21.get()
            if get21 != 0:
                index.append(get21-1)
            get22 = var_pre_post22.get()
            if get22 != 0:
                index.append(get22-1)

            workbook_Pre_post=Workbook()
            pre_post_sheet= workbook_Pre_post.create_sheet(title=print_text(var_session.get()))

            def configwindow(event):
                global counter_prepost, score1, score2, score3, score4, word, sound1, sound2, sound3, sound4, sounds, temp
                key = (event.char)
                def update(ind, limit):
                    frame = frames[ind]
                    ind += 1
                    limit+=1
                    if ind == len(frames)-1:
                        ind = 0
                    label_i.configure(image=frames[ind], compound='top')
                    if limit == len(frames)-1:
                        return None
                    else:
                        pre_post_window.after(100, update, ind, limit)


                if counter_prepost < maxi:
                    if key == '1' or key== '0':
                        answers.append(key)
                        if temp == 1:
                            score1 = score1 + int(key)
                        elif temp == 2:
                            score2 = score2 + int(key)
                        elif temp == 3:
                            score3 = score3 + int(key)
                        elif temp == 4:
                            score4 = score4 + int(key)
                    elif key == ' ':
                        counter_prepost -= 1
                    else:
                        label_i.config(image='')
                        label_t.config(image= '', text='wrong key pressed.', compound='top', font=("Arial", 25))
                        counter_prepost -= 1
                    word = data.iat[counter_prepost,0]
                    if word in sound1['word'].unique():
                        temp = 1
                        temp_folder = sounds[0]
                    elif word in sound2['word'].unique():
                        temp = 2
                        temp_folder = sounds[1]
                    elif word in sound3['word'].unique():
                        temp = 3
                        temp_folder = sounds[2]
                    elif word in sound4['word'].unique():
                        temp = 4
                        temp_folder = sounds[3]
                    path = current_directory+ '\\Word_img\\' + temp_folder + '\\' + word + '.jpg'
                    orderedWords.append(word)
                    img = Image.open(path)
                    expectsize = [rx,ry]
                    Img = img.resize(expectsize)
                    img = ImageTk.PhotoImage(Img)
                    label_i.config(image=img)
                    label_i.image = img
                    label_t.config(text=''+ word)
                    label_counter.config(text=str(counter_prepost))
                    counter_prepost += 1

                elif counter_prepost == maxi:
                    if key == '1' or key== '0':
                        answers.append(key)
                        if temp == 1:
                            score1 = score1 + int(key)
                        elif temp == 2:
                            score2 = score2 + int(key)
                        elif temp == 3:
                            score3 = score3 + int(key)
                        elif temp == 4:
                            score4 = score4 + int(key)

                        if soundslength == 1:
                            temp_text = 'score of ' + sounds[0] + ' : ' + str(score1) + '/16'
                        elif soundslength == 2:
                            temp_text = 'score of ' + sounds[0] + ' : ' + str(score1) + '/16' + ' | ' + 'score of ' + \
                                        sounds[1] + ' : ' + str(
                                score2) + '/16'
                        elif soundslength ==3:
                            temp_text = 'score of ' + sounds[0] + ' : ' + str(score1) + '/16' + ' | ' + 'score of ' + \
                                        sounds[1] + ' : ' + str(
                                score2) + '/16'   + ' | ' + 'score of ' + sounds[2] + ' : ' + str(score3) + '/16'
                        elif soundslength == 4:
                            temp_text = 'score of ' + sounds[0] + ' : ' + str(score1) + '/16' + ' | ' + 'score of ' + \
                                        sounds[1] + ' : ' + str(
                                score2) + '/16'   + ' | ' + 'score of ' + sounds[2] + ' : ' + str(score3) + '/16' + ' | ' + 'score of ' + sounds[3] + ' : ' + str(score4) + '/16'

                        counter_prepost+=1
                        label_counter.config(text=str(maxi))
                        label_t.config(text='')
                        label_i.config(image='', text=temp_text, font=("Arial", 25))
                        uniqueWords = []
                        for i in orderedWords:
                            if(op.countOf(uniqueWords, i) == 0):
                                uniqueWords.append(i)
                        countOfWords = len(uniqueWords)
                        if soundslength==1:
                            # pre_post_sheet.cell(row=1, column=1).value = 'score of ' + sounds[0] + ' : ' + str(score1)
                            pre_post_sheet.cell(row=1, column=1).value = 'Words of ' + sounds[0]
                            rowNum = 2
                            for i in range(2, countOfWords+2):
                                # if(uniqueWords[i-2][0] == sounds[0]):
                                #     pre_post_sheet.cell(row=rowNum, column=1).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                #     rowNum+=1
                                pre_post_sheet.cell(row=rowNum, column=1).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=1).value = 'Total score of ' + sounds[0] + ' : ' + str(score1) + '/16'

                        elif soundslength == 2:
                            # pre_post_sheet.cell(row=1, column=1).value = 'score of ' + sounds[0] + ' : ' + str(score1)
                            # pre_post_sheet.cell(row=2, column=1).value = 'score of ' + sounds[1] + ' : ' + str(score2)
                            pre_post_sheet.cell(row=1, column=1).value = 'Words of ' + sounds[0]
                            pre_post_sheet.cell(row=1, column=2).value = 'Words of ' + sounds[1]
                            rowNum=2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound1_assess):
                                    pre_post_sheet.cell(row=rowNum, column=1).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=1).value = 'Total score of ' + sounds[0] + ' : ' + str(score1) + '/16'
                            rowNum = 2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound2_assess):
                                    pre_post_sheet.cell(row=rowNum, column=2).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=2).value = 'Total score of ' + sounds[1] + ' : ' + str(score2) + '/16'
                            
                        elif soundslength ==3:
                            # pre_post_sheet.cell(row=1, column=1).value = 'score of ' + sounds[0] + ' : ' + str(score1)
                            # pre_post_sheet.cell(row=2, column=1).value = 'score of ' + sounds[1] + ' : ' + str(score2)
                            # pre_post_sheet.cell(row = 3,column =1).value='score of ' + sounds[2] + ' : ' + str(score3)
                            pre_post_sheet.cell(row=1, column=1).value = 'Words of ' + sounds[0]
                            pre_post_sheet.cell(row=1, column=2).value = 'Words of ' + sounds[1]
                            pre_post_sheet.cell(row=1, column=3).value = 'Words of ' + sounds[2]
                            rowNum=2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound1_assess):
                                    pre_post_sheet.cell(row=rowNum, column=1).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=1).value = 'Total score of ' + sounds[0] + ' : ' + str(score1) + '/16'
                            rowNum=2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound2_assess):
                                    pre_post_sheet.cell(row=rowNum, column=2).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=2).value = 'Total score of ' + sounds[1] + ' : ' + str(score2) + '/16'
                            rowNum = 2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound3_assess):
                                    pre_post_sheet.cell(row=rowNum, column=3).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=3).value = 'Total score of ' + sounds[2] + ' : ' + str(score3) + '/16'
                            
                        elif soundslength == 4:
                            # pre_post_sheet.cell(row=1, column=1).value = 'score of ' + sounds[0] + ' : ' + str(score1)
                            # pre_post_sheet.cell(row=2, column=1).value = 'score of ' + sounds[1] + ' : ' + str(score2)
                            # pre_post_sheet.cell(row = 3,column =1).value='score of ' + sounds[2] + ' : ' + str(score3)
                            # pre_post_sheet.cell(row = 4,column =1).value='score of ' + sounds[3] + ' : ' + str(score4)
                            pre_post_sheet.cell(row=1, column=1).value = 'Words of ' + sounds[0]
                            pre_post_sheet.cell(row=1, column=2).value = 'Words of ' + sounds[1]
                            pre_post_sheet.cell(row=1, column=3).value = 'Words of ' + sounds[2]
                            pre_post_sheet.cell(row=1, column=4).value = 'Words of ' + sounds[3]
                            rowNum=2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound1_assess):
                                    pre_post_sheet.cell(row=rowNum, column=1).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=1).value = 'Total score of ' + sounds[0] + ' : ' + str(score1) + '/16'
                            rowNum=2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound2_assess):
                                    pre_post_sheet.cell(row=rowNum, column=2).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=2).value = 'Total score of ' + sounds[1] + ' : ' + str(score2) + '/16'
                            rowNum = 2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound3_assess):
                                    pre_post_sheet.cell(row=rowNum, column=3).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=3).value = 'Total score of ' + sounds[2] + ' : ' + str(score3) + '/16'
                            rowNum = 2
                            for i in range(2, len(uniqueWords)+2):
                                if (uniqueWords[i-2] in sound4_assess):
                                    pre_post_sheet.cell(row=rowNum, column=4).value = '' + uniqueWords[i-2] + ' - ' + answers[i-2]
                                    rowNum+=1
                            pre_post_sheet.cell(row=rowNum, column=4).value = 'Total score of ' + sounds[3] + ' : ' + str(score4) + '/16'

                        #pre_post_sheet.cell(row = 1,column =1).value='score of ' + sounds[0] + ' : ' + str(score1)
                        #pre_post_sheet.cell(row = 2,column =1).value='score of ' + sounds[1] + ' : ' + str(score2)
                        #pre_post_sheet.cell(row = 3,column =1).value='score of ' + sounds[2] + ' : ' + str(score3)
                        #pre_post_sheet.cell(row = 4,column =1).value='score of ' + sounds[3] + ' : ' + str(score4)
                        workbook_Pre_post.save(new_path_visit2+ '\\'+print_text(var_session.get())+'.xlsx')

                        reward_path=current_directory+'/Animation/'+str(random.choice(os.listdir(current_directory+'/Animation/')))
                        frames = [PhotoImage(file=reward_path,format = 'gif -index %i' %(i), height=500) for i in range(25)]
                        pre_post_window.after(500, update, 1, 1)

            sound_names=['b', 'p', 't', 'd', 'k', 'g', 'f', 'v', 's', 'z', 'θ', 'ʃ', 'h', 'tʃ', 'dʒ', 'm', 'n', 'w', 'j', 'l', 'r']
            global sound1, sound2, sound3, sound4, sounds
            sounds=[]
            soundslength = len(index)
            for i in range(soundslength):
                sounds.append(sound_names[index[i]])

# Word_Lists_2024
            #sounds =[sound_names[index[0]],sound_names[index[1]]];
            # starts
            # sound1 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name='Sheet1')
            # sound2 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name='Sheet1')
            # sound3 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name='Sheet1')
            # sound4 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name='Sheet1')

            # if soundslength == 1:
            #     sound1 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[0])
            #     sound1 = [sound1[0:10].sample(n=5), sound1[10:20].sample(n=5), sound1[20:26].sample(n=3),
            #               sound1[26:32].sample(n=3)]
            #     sound1 = pd.concat(sound1)
            #     frames = [sound1]
            #     maxi = 16
            # elif soundslength == 2:
            #     sound1 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[0])
            #     sound2 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[1])
            #     sound1 = [sound1[0:10].sample(n=5), sound1[10:20].sample(n=5), sound1[20:26].sample(n=3),
            #               sound1[26:32].sample(n=3)]
            #     sound1 = pd.concat(sound1)

            #     sound2 = [sound2[0:10].sample(n=5), sound2[10:20].sample(n=5), sound2[20:26].sample(n=3),
            #               sound2[26:32].sample(n=3)]
            #     sound2 = pd.concat(sound2)
            #     frames = [sound1, sound2]
            #     maxi = 32
            # elif soundslength == 3:
            #     sound1 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[0])
            #     sound2 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[1])
            #     sound3 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[2])
            #     sound1 = [sound1[0:10].sample(n=5), sound1[10:20].sample(n=5), sound1[20:26].sample(n=3),
            #               sound1[26:32].sample(n=3)]
            #     sound1 = pd.concat(sound1)

            #     sound2 = [sound2[0:10].sample(n=5), sound2[10:20].sample(n=5), sound2[20:26].sample(n=3),
            #               sound2[26:32].sample(n=3)]
            #     sound2 = pd.concat(sound2)

            #     sound3 = [sound3[0:10].sample(n = 5),sound3[10:20].sample(n = 5),sound3[20:26].sample(n = 3),sound3[26:32].sample(n = 3)]
            #     sound3 = pd.concat(sound3)
            #     frames = [sound1, sound2,sound3]
            #     maxi = 48
            # elif soundslength == 4:
            #     sound1 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[0])
            #     sound2 = pd.read_excel(current_directory + "\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[1])
            #     sound3 = pd.read_excel(current_directory+"\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[2])
            #     sound4 = pd.read_excel(current_directory+"\\Word_Lists.xlsx", usecols='B', sheet_name=sounds[3])
            #     sound1 = [sound1[0:10].sample(n=5), sound1[10:20].sample(n=5), sound1[20:26].sample(n=3),
            #               sound1[26:32].sample(n=3)]
            #     sound1 = pd.concat(sound1)

            #     sound2 = [sound2[0:10].sample(n=5), sound2[10:20].sample(n=5), sound2[20:26].sample(n=3),
            #               sound2[26:32].sample(n=3)]
            #     sound2 = pd.concat(sound2)

            #     sound3 = [sound3[0:10].sample(n = 5),sound3[10:20].sample(n = 5),sound3[20:26].sample(n = 3),sound3[26:32].sample(n = 3)]
            #     sound3 = pd.concat(sound3)

            #     sound4 = [sound4[0:10].sample(n = 5),sound4[10:20].sample(n = 5),sound4[20:26].sample(n = 3),sound4[26:32].sample(n = 3)]
            #     sound4 = pd.concat(sound4)
            #     frames = [sound1, sound2,sound3,sound4]
            #     maxi = 64
            # ends
            # nikhil_start
            sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name='Sheet1')
            sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name='Sheet1')
            sound3 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name='Sheet1')
            sound4 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name='Sheet1')
            sound1_assess = [] 
            if soundslength == 1:
                sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[0])
                category_assess_or_int = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[0])
                sound1_assess = []
                for idx, row in category_assess_or_int.iterrows():
                    if (row['category'] == 'a'):
                        sound1_assess.append(sound1.iat[idx, 0])
                random.shuffle(sound1_assess)
                sound1_assess_df = pd.DataFrame(sound1_assess, columns=['word'])
                frames = [sound1_assess_df]
                maxi = 16
            elif soundslength == 2:
                sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[0])
                category_assess_or_int_sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[0])
                sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[1])
                category_assess_or_int_sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[1])
                sound1_assess, sound2_assess = [], []
                for idx, row in category_assess_or_int_sound1.iterrows():
                    if (row['category'] == 'a'):
                        sound1_assess.append(sound1.iat[idx, 0])
                for idx, row in category_assess_or_int_sound2.iterrows():
                    if (row['category'] == 'a'):
                        sound2_assess.append(sound2.iat[idx, 0])
                random.shuffle(sound1_assess)
                random.shuffle(sound2_assess)
                sound1_assess_df, sound2_assess_df = pd.DataFrame(sound1_assess, columns=['word']), pd.DataFrame(sound2_assess, columns=['word'])
                frames = [sound1_assess_df, sound2_assess_df]
                maxi = 32
            elif soundslength == 3:
                sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[0])
                category_assess_or_int_sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[0])
                sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[1])
                category_assess_or_int_sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[1])
                sound3 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[2])
                category_assess_or_int_sound3 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[2])
                sound1_assess, sound2_assess, sound3_assess = [], [], []
                for idx, row in category_assess_or_int_sound1.iterrows():
                    if (row['category'] == 'a'):
                        sound1_assess.append(sound1.iat[idx, 0])
                for idx, row in category_assess_or_int_sound2.iterrows():
                    if (row['category'] == 'a'):
                        sound2_assess.append(sound2.iat[idx, 0])
                for idx, row in category_assess_or_int_sound3.iterrows():
                    if (row['category'] == 'a'):
                        sound3_assess.append(sound3.iat[idx, 0])
                random.shuffle(sound1_assess)
                random.shuffle(sound2_assess)
                random.shuffle(sound3_assess)
                sound1_assess_df = pd.DataFrame(sound1_assess, columns=['word'])
                sound2_assess_df = pd.DataFrame(sound2_assess, columns=['word'])
                sound3_assess_df = pd.DataFrame(sound3_assess, columns=['word'])
                frames = [sound1_assess_df, sound2_assess_df, sound3_assess_df]
                maxi = 48
            elif soundslength == 4:
                sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[0])
                category_assess_or_int_sound1 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[0])
                sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[1])
                category_assess_or_int_sound2 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[1])
                sound3 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[2])
                category_assess_or_int_sound3 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[2])
                sound4 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='C', sheet_name=sounds[3])
                category_assess_or_int_sound4 = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sounds[3])
                sound1_assess, sound2_assess, sound3_assess, sound4_assess = [], [], [], []
                for idx, row in category_assess_or_int_sound1.iterrows():
                    if (row['category'] == 'a'):
                        sound1_assess.append(sound1.iat[idx, 0])
                for idx, row in category_assess_or_int_sound2.iterrows():
                    if (row['category'] == 'a'):
                        sound2_assess.append(sound2.iat[idx, 0])
                for idx, row in category_assess_or_int_sound3.iterrows():
                    if (row['category'] == 'a'):
                        sound3_assess.append(sound3.iat[idx, 0])
                for idx, row in category_assess_or_int_sound4.iterrows():
                    if (row['category'] == 'a'):
                        sound4_assess.append(sound4.iat[idx, 0])
                random.shuffle(sound1_assess)
                random.shuffle(sound2_assess)
                random.shuffle(sound3_assess)
                random.shuffle(sound4_assess)
                sound1_assess_df = pd.DataFrame(sound1_assess, columns=['word'])
                sound2_assess_df = pd.DataFrame(sound2_assess, columns=['word'])
                sound3_assess_df = pd.DataFrame(sound3_assess, columns=['word'])
                sound4_assess_df = pd.DataFrame(sound4_assess, columns=['word'])
                frames = [sound1_assess_df, sound2_assess_df, sound3_assess_df, sound4_assess_df]
                maxi = 64
            # nikhil_till
            #sound1 = [sound1[0:10].sample(n = 5),sound1[10:20].sample(n = 5),sound1[20:26].sample(n = 3),sound1[26:32].sample(n = 3)]
            #sound1 = pd.concat(sound1)

            #sound2 = [sound2[0:10].sample(n = 5),sound2[10:20].sample(n = 5),sound2[20:26].sample(n = 3),sound2[26:32].sample(n = 3)]
            #sound2 = pd.concat(sound2)

            #sound3 = [sound3[0:10].sample(n = 5),sound3[10:20].sample(n = 5),sound3[20:26].sample(n = 3),sound3[26:32].sample(n = 3)]
            #sound3 = pd.concat(sound3)

            #sound4 = [sound4[0:10].sample(n = 5),sound4[10:20].sample(n = 5),sound4[20:26].sample(n = 3),sound4[26:32].sample(n = 3)]
            #sound4 = pd.concat(sound4)

            #frames = [sound1,sound2]
            data = pd.concat(frames)
            data = data.sample(frac = 1)
            #maxi = 32
            word = data.iat[0,0]
            width = root.winfo_screenwidth()
            height = root.winfo_screenheight()

            bg = Image.new('RGB', (width,height), (255, 255, 255))
            rx = int(height//3)
            ry = int(height//3)
            label_i = Label(pre_post_window, image='')
            label_i.place(x = (width - ry) // 2, y = (height - rx) // 2)
            label_t = Label(pre_post_window, text='press key to start', font=("Arial", 50))
            label_i.pack(pady=20)
            label_t.pack(pady=20)
            label_counter=Label(pre_post_window, image= '', text='', font=("Arial", 50))
            label_counter.place(relx=1, y=0, anchor='ne')
            
            pre_post_window.bind('<Key>', configwindow)
            pre_post_window.focus_set()
            Button(pre_post_window, text="Quit", command=pre_post_window.destroy).pack(side = BOTTOM, pady=20)

        def var_states():
            textwindow=Toplevel(root)
            textwindow.title("Interface")
            textwindow.configure(background='white')
            textwindow.attributes('-fullscreen',True)
            global counter_positive, counter_negative, sound_img, counter, score, final_score, key_score, level, selected_sheet, counter_positive, counter_negative, run, row_max, flag, failed_level, key_score_old,total_key_score,total_level_accuracy
            total_key_score=0
            total_level_accuracy = 0
            key_score=0
            counter=0
            prev_level=0
            flag=1
            run+=1
            height = root.winfo_screenheight()
            width = root.winfo_screenwidth()
            rx = int(height//2)
            ry = int(height//2)
            expectsize = [rx,ry]

            databse2=load_workbook(new_path2)
            sheet=databse2["sound and level list"]
            row_max=row_max
            level=Level_entry_var.get()
            if level <1 or level>150 :
                messagebox.showwarning("warning", "Level should be between 1 and 150")
                run-=1
                textwindow.destroy()

            sound_names=['b', 'p', 't', 'd', 'k', 'g', 'f', 'v', 's', 'z', 'θ', 'ʃ', 'h', 'tʃ', 'dʒ', 'm', 'n', 'w', 'j', 'l', 'r']
            vowels=['a', 'e', 'o', 'i', 'u']
            sound=sound_names[var.get()-1]
            levelaccuracy=var_levelaccuracy.get()
            wb_words=load_workbook(current_directory+'\\Word_Lists_2024.xlsx')
            ws_words=wb_words[sound]
            category_assess_or_int = pd.read_excel(current_directory + "\\Word_Lists_2024.xlsx", usecols='B', sheet_name=sound)
            mid_low_1_syl, high_1_syl, all_1_syl, mid_low_2_syl, high_2_syl, all_2_syl = [], [], [], [], [], []
            for idx, row in category_assess_or_int.iterrows():
                if (row['category'] == 'i'):
                    actualRowNum = idx + 2
                    if (actualRowNum < 11):
                        high_1_syl.append(actualRowNum)
                    elif (actualRowNum < 20):
                        mid_low_1_syl.append(actualRowNum)
                    elif (actualRowNum < 26):
                        high_2_syl.append(actualRowNum)
                    elif (actualRowNum < 32):
                        mid_low_2_syl.append(actualRowNum)
            all_1_syl = mid_low_1_syl + high_1_syl
            all_2_syl = mid_low_2_syl + high_2_syl


            wb_cv=Workbook()
            wb_cv_s1 = wb_cv.create_sheet(title="sound list")
            wb_cv_s2 = wb_cv.create_sheet(title="Trials for "+str(run))
            wb_cv_s3 = wb_cv.create_sheet(title=sound+" "+str(run)+' Sound & Score Detail')
            wb_cv_s4 = wb_cv.create_sheet(title="Results")
            wb_cv_s4.cell(row=1, column=1).value = 'Sound'
            wb_cv_s4.cell(row=1, column=2).value = 'Trials'
            wb_cv_s4.cell(row=1, column=3).value = 'Level'
            wb_cv_s4.cell(row=1, column=4).value = 'Number of Correct Responses'
            wb_cv_s4.cell(row=1, column=5).value = 'Total Number of Responses'
            wb_cv_s4.cell(row=1, column=6).value = 'Accuracy Percentage of each trial'
            wb_cv_s4.cell(row=1, column=7).value = 'Overall Accuracy of experiment'
            wb_cv_s4.cell(row=1, column=8).value = 'correct responses in overall experiment'
            wb_cv_s4.cell(row=1, column=9).value = 'total number of responses in experiment'
            for i in range (1,61):
                    wb_cv_s1.cell(row = 1,column =i).value=sound
                    wb_cv_s1.cell(row = 2,column =i).value=sound
                    wb_cv_s1.cell(row = 3,column =i).value=sound
                    wb_cv_s1.cell(row = 6, column =i).value=sound+random.choice(vowels[0:3])
                    wb_cv_s1.cell(row = 9, column =i).value=sound+random.choice(vowels[3:5])
                    wb_cv_s1.cell(row = 10,column =i).value=sound+random.choice(vowels[0:5])
                    wb_cv_s1.cell(row = 27,column =i).value=ws_words.cell(row=random.choice(mid_low_1_syl), column=3).value
                    wb_cv_s1.cell(row = 30,column =i).value=ws_words.cell(row=random.choice(high_1_syl), column=3).value
                    wb_cv_s1.cell(row = 31,column =i).value=ws_words.cell(row=random.choice(all_1_syl), column=3).value
                    wb_cv_s1.cell(row = 48,column =i).value=ws_words.cell(row=random.choice(mid_low_1_syl), column=3).value
                    wb_cv_s1.cell(row = 51,column =i).value=ws_words.cell(row=random.choice(high_1_syl), column=3).value
                    wb_cv_s1.cell(row = 52,column =i).value=ws_words.cell(row=random.choice(all_1_syl), column=3).value
                    wb_cv_s1.cell(row = 69,column =i).value=ws_words.cell(row=random.choice(mid_low_1_syl), column=6).value
                    wb_cv_s1.cell(row = 72,column =i).value=ws_words.cell(row=random.choice(high_1_syl), column=6).value
                    wb_cv_s1.cell(row = 73,column =i).value=ws_words.cell(row=random.choice(all_1_syl), column=6).value
                    wb_cv_s1.cell(row = 90,column =i).value=ws_words.cell(row=random.choice(mid_low_2_syl), column=6).value
                    wb_cv_s1.cell(row = 93,column =i).value=ws_words.cell(row=random.choice(high_2_syl), column=6).value
                    wb_cv_s1.cell(row = 94,column =i).value=ws_words.cell(row=random.choice(all_2_syl), column=6).value
                    wb_cv_s1.cell(row = 111,column =i).value=ws_words.cell(row=random.choice(mid_low_1_syl), column=7).value
                    wb_cv_s1.cell(row = 114,column =i).value=ws_words.cell(row=random.choice(high_1_syl), column=7).value
                    wb_cv_s1.cell(row = 115,column =i).value=ws_words.cell(row=random.choice(all_1_syl), column=7).value
                    wb_cv_s1.cell(row = 132,column =i).value=ws_words.cell(row=random.choice(mid_low_2_syl), column=7).value
                    wb_cv_s1.cell(row = 135,column =i).value=ws_words.cell(row=random.choice(high_2_syl), column=7).value
                    wb_cv_s1.cell(row = 136,column =i).value=ws_words.cell(row=random.choice(all_2_syl), column=7).value

            for i in range (0,5):
                s=random.choice(vowels[0:3])
                s_sound_midlow_1=ws_words.cell(row=random.choice(mid_low_1_syl), column=3)
                s_sound_high_1=ws_words.cell(row=random.choice(high_1_syl), column=3)
                s_sound_midlow_2=ws_words.cell(row=random.choice(mid_low_2_syl), column=3)
                s_sound_high_2=ws_words.cell(row=random.choice(high_2_syl), column=3)
                s_phrase_midlow_1=ws_words.cell(row=random.choice(mid_low_1_syl), column=6)
                s_phrase_high_1=ws_words.cell(row=random.choice(high_1_syl), column=6)
                s_phrase_midlow_2=ws_words.cell(row=random.choice(mid_low_2_syl), column=6)
                s_phrase_high_2=ws_words.cell(row=random.choice(high_2_syl), column=6)
                s_sentence_midlow_1=ws_words.cell(row=random.choice(mid_low_1_syl), column=7)
                s_sentence_high_1=ws_words.cell(row=random.choice(high_1_syl), column=7)
                s_sentence_midlow_2=ws_words.cell(row=random.choice(mid_low_2_syl), column=7)
                s_sentence_high_2=ws_words.cell(row=random.choice(high_2_syl), column=7)
                for j in range (1,13):
                    wb_cv_s1.cell(row =4,column =i*12+j).value=sound+s
                    wb_cv_s1.cell(row = 25,column =i*12+j).value=s_sound_midlow_1.value
                    wb_cv_s1.cell(row = 28,column =i*12+j).value=s_sound_high_1.value
                    wb_cv_s1.cell(row = 46,column =i*12+j).value=s_sound_midlow_2.value
                    wb_cv_s1.cell(row = 49,column =i*12+j).value=s_sound_high_2.value
                    wb_cv_s1.cell(row = 67,column =i*12+j).value=s_phrase_midlow_1.value
                    wb_cv_s1.cell(row = 70,column =i*12+j).value=s_phrase_high_1.value
                    wb_cv_s1.cell(row = 88,column =i*12+j).value=s_phrase_midlow_2.value
                    wb_cv_s1.cell(row = 91,column =i*12+j).value=s_phrase_high_2.value
                    wb_cv_s1.cell(row = 109,column =i*12+j).value=s_sentence_midlow_1.value
                    wb_cv_s1.cell(row = 112,column =i*12+j).value=s_sentence_high_1.value
                    wb_cv_s1.cell(row = 130,column =i*12+j).value=s_sentence_midlow_2.value
                    wb_cv_s1.cell(row = 133,column =i*12+j).value=s_sentence_high_2.value
            for i in range (0, 10):
                s=random.choice(vowels[0:3])
                s_sound_midlow_1=ws_words.cell(row=random.choice(mid_low_1_syl), column=3)
                s_sound_high_1=ws_words.cell(row=random.choice(high_1_syl), column=3)
                s_sound_midlow_2=ws_words.cell(row=random.choice(mid_low_2_syl), column=3)
                s_sound_high_2=ws_words.cell(row=random.choice(high_2_syl), column=3)
                s_phrase_midlow_1=ws_words.cell(row=random.choice(mid_low_1_syl), column=6)
                s_phrase_high_1=ws_words.cell(row=random.choice(high_1_syl), column=6)
                s_phrase_midlow_2=ws_words.cell(row=random.choice(mid_low_2_syl), column=6)
                s_phrase_high_2=ws_words.cell(row=random.choice(high_2_syl), column=6)
                s_sentence_midlow_1=ws_words.cell(row=random.choice(mid_low_1_syl), column=7)
                s_sentence_high_1=ws_words.cell(row=random.choice(high_1_syl), column=7)
                s_sentence_midlow_2=ws_words.cell(row=random.choice(mid_low_2_syl), column=7)
                s_sentence_high_2=ws_words.cell(row=random.choice(high_2_syl), column=7)
                for j in range (1,7):
                    wb_cv_s1.cell(row =5 , column =i*6+j).value=sound+s
                    wb_cv_s1.cell(row = 26,column =i*6+j).value=s_sound_midlow_1.value
                    wb_cv_s1.cell(row = 29,column =i*6+j).value=s_sound_high_1.value
                    wb_cv_s1.cell(row = 47,column =i*6+j).value=s_sound_midlow_2.value
                    wb_cv_s1.cell(row = 50,column =i*6+j).value=s_sound_high_2.value
                    wb_cv_s1.cell(row = 68,column =i*6+j).value=s_phrase_midlow_1.value
                    wb_cv_s1.cell(row = 71,column =i*6+j).value=s_phrase_high_1.value
                    wb_cv_s1.cell(row = 89,column =i*6+j).value=s_phrase_midlow_2.value
                    wb_cv_s1.cell(row = 92,column =i*6+j).value=s_phrase_high_2.value
                    wb_cv_s1.cell(row = 110,column =i*6+j).value=s_sentence_midlow_1.value
                    wb_cv_s1.cell(row = 113,column =i*6+j).value=s_sentence_high_1.value
                    wb_cv_s1.cell(row = 131,column =i*6+j).value=s_sentence_midlow_2.value
                    wb_cv_s1.cell(row = 134,column =i*6+j).value=s_sentence_high_2.value
            for i in range (0,5):
                s=random.choice(vowels[3:5])
                for j in range (1,13):
                    wb_cv_s1.cell(row =7,column = i*12+j).value=sound+s
            for i in range (0, 10):
                s=random.choice(vowels[3:5])
                for j in range (1,7):
                    wb_cv_s1.cell(row =8,column =i*6+j).value=sound+s
            for j in range (4, 11):
                column_sound_src_0=wb_cv_s1[j]
                column_sound_dest_01=wb_cv_s1[j+7]
                column_sound_dest_02=wb_cv_s1[j+14]
                column_sound_src_1=wb_cv_s1[j+21]
                column_sound_dest_11=wb_cv_s1[j+28]
                column_sound_dest_12=wb_cv_s1[j+35]
                column_sound_src_2=wb_cv_s1[j+42]
                column_sound_dest_21=wb_cv_s1[j+49]
                column_sound_dest_22=wb_cv_s1[j+56]
                column_phrase_src_1=wb_cv_s1[j+63]
                column_phrase_dest_11=wb_cv_s1[j+70]
                column_phrase_dest_12=wb_cv_s1[j+77]
                column_phrase_src_2=wb_cv_s1[j+84]
                column_phrase_dest_21=wb_cv_s1[j+91]
                column_phrase_dest_22=wb_cv_s1[j+98]
                column_sentence_src_1=wb_cv_s1[j+105]
                column_sentence_dest_11=wb_cv_s1[j+112]
                column_sentence_dest_12=wb_cv_s1[j+119]
                column_sentence_src_2=wb_cv_s1[j+126]
                column_sentence_dest_21=wb_cv_s1[j+133]
                column_sentence_dest_22=wb_cv_s1[j+140]
                for i in range (60):
                    column_sound_dest_01[i].value=column_sound_src_0[i].value
                    column_sound_dest_02[i].value=column_sound_src_0[i].value
                    column_sound_dest_11[i].value=column_sound_src_1[i].value
                    column_sound_dest_12[i].value=column_sound_src_1[i].value
                    column_sound_dest_21[i].value=column_sound_src_2[i].value
                    column_sound_dest_22[i].value=column_sound_src_2[i].value
                    column_phrase_dest_11[i].value=column_phrase_src_1[i].value
                    column_phrase_dest_12[i].value=column_phrase_src_1[i].value
                    column_phrase_dest_21[i].value=column_phrase_src_2[i].value
                    column_phrase_dest_22[i].value=column_phrase_src_2[i].value
                    column_sentence_dest_11[i].value=column_sentence_src_1[i].value
                    column_sentence_dest_12[i].value=column_sentence_src_1[i].value
                    column_sentence_dest_21[i].value=column_sentence_src_2[i].value
                    column_sentence_dest_22[i].value=column_sentence_src_2[i].value
            for m in range (1, 151):
                for n in range (1, 61):
                    wb_cv_s3.cell(row=(m-1)*60+n, column =1).value = wb_cv_s1.cell(row=m, column =n).value
            for m in range (1, 150*60):
                    wb_cv_s2.cell(row = m, column =1).value=0

            def timarfunc():
                global counter, score, key_score, final_score, level
                counter=0
                score = 0
                key_score=0
                final_score=0
                messagebox.showwarning("Info", "Time is up, \n positive feedback= "+str(counter_positive)+ "\n Negative feedbacks= "+ str(counter_negative))
                textwindow.destroy()
                # textwindow.destroy()

            def warningfunc():
                messagebox.showwarning("Warning", "Time remaining 2 minute 30 seconds")

            def start_screen():
                global counter, key_score_old
                label_a.config(image='', text='')
                label_a.config(text='Level: ' + str(ws_imitate.cell(row=level, column=2).value) + ' ' + str(
                    ws_imitate.cell(row=level, column=3).value) + ' ' + str(ws_imitate.cell(row=level,
                                                                                            column=4).value) + ' \n Please imitate the clinician\'s model for ' + str(
                    ws_imitate.cell(row=level, column=1).value) + '. \n Press Space to continue')
                textwindow.bind('<space>', nclick_space)

            def nclick(event):
                global counter, trial, score, key_score, final_score, level, counter_positive, counter_negative, sound_img, count_img, new_path_subject, new_path_visit, flag, failed_level, key_score_old, prev_level,total_key_score,total_level_accuracy
                key=event.char
                failed_level=wb_cv_s2.cell(row =  ((level-1)*60)+1,column =1).value
                def update(ind, limit):
                    frame = frames[ind]
                    ind += 1
                    limit+=1
                    if ind == len(frames)-1:
                        ind = 0
                    label_a.configure(image=frame, compound='top')
                    if limit == len(frames)-1:
                        return None
                    else:
                        textwindow.after(100, update, ind, limit)

                if key=='2':
                    counter_positive=counter_positive+1
                    failed_level2=wb_cv_s2.cell(row =  ((prev_level-1)*60)+1,column =1).value
                    if counter == 0:
                        wb_cv_s3.cell(row =  ((prev_level-1)*60+levelaccuracy),column =3+3*(failed_level2-1)).value=1
                    else:
                        wb_cv_s3.cell(row =  ((level-1)*60)+counter,column =3+3*failed_level).value=1

                elif key=='9':
                    counter_negative=counter_negative+1
                    failed_level2=wb_cv_s2.cell(row =  ((prev_level-1)*60)+1,column =1).value
                    if counter == 0:
                        wb_cv_s3.cell(row =  ((prev_level-1)*60+levelaccuracy),column =4+3*(failed_level2-1)).value=1
                    else:
                        wb_cv_s3.cell(row =  ((level-1)*60)+counter,column =4+3*failed_level).value=1

                if key=='1' or key=='0':
                    answers.append(int(key))
                    counter+=1
                    key_score=key_score+int(key)
                    label_a.config(image= '', text='')
                    label_b.config(image= '', text='')

                    wb_cv_s3.cell(row = ((level-1)*60)+counter,column =2+3*failed_level).value=key
                    if ((counter + 1) % 6 == 2):
                        count_image_path = (current_directory + '//Word_img//' + 'count_img' + '//' + '5' + '.jpg')
                        count_img = ImageTk.PhotoImage(Image.open(count_image_path))

                    elif ((counter + 1) % 6 == 3):
                        count_image_path = (current_directory + '//Word_img//' + 'count_img' + '//' + '4' + '.jpg')
                        count_img = ImageTk.PhotoImage(Image.open(count_image_path))

                    elif ((counter + 1) % 6 == 4):
                        count_image_path = (current_directory + '//Word_img//' + 'count_img' + '//' + '3' + '.jpg')
                        count_img = ImageTk.PhotoImage(Image.open(count_image_path))

                    elif ((counter + 1) % 6 == 5):
                        count_image_path = (current_directory + '//Word_img//' + 'count_img' + '//' + '2' + '.jpg')
                        count_img = ImageTk.PhotoImage(Image.open(count_image_path))

                    elif ((counter + 1) % 6 == 0):
                        count_image_path = (current_directory + '//Word_img//' + 'count_img' + '//' + '1' + '.jpg')
                        count_img = ImageTk.PhotoImage(Image.open(count_image_path))

                    else:
                        count_img = ''

                    label_balls = Label(textwindow, image=count_img, background='white')
                    label_balls.place(relx=1, y=170, anchor='ne')

                    if level >=25 and level <=66:
                        sound_img=ImageTk.PhotoImage(file=current_directory+'/Word_img/'+str(sound)+'/'+ str(wb_cv_s1.cell(row=level, column=counter+1).value) +'.jpg')
                        label_b.config(image= sound_img, text=''+str(wb_cv_s1.cell(row=level, column=counter+1).value ), compound='top')
                        label_counter.config(text= str(counter+1))
                    else:
                        label_b.config(image='', text='' + str(wb_cv_s1.cell(row=level, column=counter + 1).value),compound='center')
                        label_counter.config(text= str(counter+1))

                    if counter% levelaccuracy==0:
                        label_a.config(image= '', text='')
                        label_b.config(image= '', text='')
                        prev_level=level
                        if level > 24:
                            levelaccuracy_change=0.8
                        else:
                            levelaccuracy_change=1
                        if key_score >= levelaccuracy*levelaccuracy_change: #accuracy %
                            level = level+1
                            reward_path=current_directory+'/Animation/'+str(random.choice(os.listdir(current_directory+'/Animation/')))
                            frames = [PhotoImage(file=reward_path,format = 'gif -index %i' %(i), height=500) for i in range(25)]
                            textwindow.after(500, update, 1, 1)
                            label_counter.config(text=str(''))
                            label_a.config(image= '',text='Good job on completing another block! \n Score: '+ str(key_score), compound='center')
                            wb_cv_s2.cell(row =  ((level-2)*60)+1,column =1).value+=1
                            trial = len(list(wb_cv_s4.rows))
                            trial=trial+1
                            wb_cv_s4.cell(row=trial, column=1).value = str(sound)
                            wb_cv_s4.cell(row=trial,column=2).value=str(trial-1)
                            wb_cv_s4.cell(row=trial, column=3).value = level-1
                            wb_cv_s4.cell(row=trial,column=4).value=key_score
                            wb_cv_s4.cell(row=trial, column=5).value = levelaccuracy
                            wb_cv_s4.cell(row=trial, column=6).value = (key_score/levelaccuracy)*100

                            failed_level = wb_cv_s2.cell(row=((level - 2) * 60) + 1, column=1).value
                        elif key_score <= levelaccuracy*.6: # accuracy %
                            if level ==1:
                                level=1
                                wb_cv_s2.cell(row =((level-1)*60)+1,column =1).value+=1
                                failed_level=wb_cv_s2.cell(row =((level-1)*60)+1,column =1).value
                            else:
                                level-=1
                                wb_cv_s2.cell(row =((level)*60)+1,column =1).value+=1
                                failed_level=wb_cv_s2.cell(row =((level)*60)+1,column =1).value
                            label_counter.config(text=str(''))
                            label_a.config(image= '',text='Let’s try a few more. \n Score: '+ str(key_score), compound= 'center')
                            reward_path=current_directory+'/Animation/'+str(random.choice(os.listdir(current_directory+'/Animation/')))
                            frames = [PhotoImage(file=reward_path,format = 'gif -index %i' %(i), height=500) for i in range(25)]
                            trial = len(list(wb_cv_s4.rows))
                            trial = trial + 1
                            wb_cv_s4.cell(row=trial, column=1).value = str(sound)
                            wb_cv_s4.cell(row=trial, column=2).value = str(trial - 1)
                            wb_cv_s4.cell(row=trial, column=3).value = level
                            wb_cv_s4.cell(row=trial, column=4).value = key_score
                            wb_cv_s4.cell(row=trial, column=5).value = levelaccuracy
                            wb_cv_s4.cell(row=trial, column=6).value = (key_score / levelaccuracy) * 100
                            textwindow.after(500, update, 1, 1)

                        else:
                            label_a.config(image= '', text='')
                            label_b.config(image= '', text='')
                            reward_path=current_directory+'/Animation/'+str(random.choice(os.listdir(current_directory+'/Animation/')))
                            frames = [PhotoImage(file=reward_path,format = 'gif -index %i' %(i), height=500) for i in range(25)]
                            textwindow.after(500, update, 1, 1)
                            label_counter.config(text=str(''))
                            label_a.config(image= '',text='Let’s do it again! \n Score: '+ str(key_score), compound='top')
                            wb_cv_s2.cell(row =((level-1)*60)+1,column =1).value+=1
                            trial = len(list(wb_cv_s4.rows))
                            trial = trial + 1
                            wb_cv_s4.cell(row=trial, column=1).value = str(sound)
                            wb_cv_s4.cell(row=trial, column=2).value = str(trial - 1)
                            wb_cv_s4.cell(row=trial, column=3).value = level
                            wb_cv_s4.cell(row=trial, column=4).value = key_score
                            wb_cv_s4.cell(row=trial, column=5).value = levelaccuracy
                            wb_cv_s4.cell(row=trial, column=6).value = (key_score / levelaccuracy) * 100
                            failed_level=wb_cv_s2.cell(row =((level-1)*60)+1,column =1).value

                        textwindow.unbind('<Key>')
                        textwindow.after(4000, start_screen)
                        counter = 0
                        total_key_score = total_key_score + key_score
                        total_level_accuracy = total_level_accuracy + levelaccuracy
                        key_score_old=key_score
                        key_score=0


                        def start_screen2(event):
                            global counter, sound_img,count_img
                            key=event.char
                            label_a.config(image= '', text='')
                            label_b.config(image= '', text='')
                            count_image_path = current_directory + '//Word_img//' + 'count_img' + '//' + '6' + '.jpg'
                            count_img = ImageTk.PhotoImage(Image.open(count_image_path))
                            label_balls = Label(textwindow, image=count_img, background='white')
                            label_balls.place(relx=1, y=170, anchor='ne')
                            if level >=25 and level <=66:
                                sound_image_path=(current_directory+'//Word_img//'+str(sound)+'//'+ str(wb_cv_s1.cell(row=level, column=counter+1).value) +'.jpg')
                                sound_img=ImageTk.PhotoImage(Image.open(sound_image_path))
                                label_b.config(image= sound_img, text=''+str(wb_cv_s1.cell(row=level, column=counter+1).value), compound='top')
                                label_counter.config(text= str(counter+1))
                            else:
                                label_b.config(text=''+str(wb_cv_s1.cell(row=level, column=counter+1).value ), compound='center')
                                label_counter.config(text= str(counter+1))
                        textwindow.bind('<space>', start_screen2)

                    elif counter%6==0:
                        #counter+=1
                        label_a.config(image= '', text='')
                        label_b.config(image= '', text='')
                        wb_cv_s3.cell(row = ((level-1)*60)+counter,column =2+ 3*failed_level).value=key
                        reward_path=current_directory+'/Animation/'+str(random.choice(os.listdir(current_directory+'/Animation/')))
                        frames = [PhotoImage(file=reward_path,format = 'gif -index %i' %(i), height=500) for i in range(25)]
                        textwindow.after(500, update, 1, 1)
                        label_counter.config(text= str(''))
                        label_a.config(image= '',text=" Good job on completing one block! \n Press the space key to continue.",  compound='top')
                        textwindow.unbind('<Key>')
                        textwindow.bind('<space>')
                    else:
                        pass
                else:
                    pass

                if(total_level_accuracy !=0):
                    wb_cv_s4.cell(row=2, column=7).value = (total_key_score / total_level_accuracy) * 100
                    wb_cv_s4.cell(row=2, column=8).value = total_key_score
                    wb_cv_s4.cell(row=2, column=9).value = total_level_accuracy

                databse2=load_workbook(new_path2)
                sheet=databse2["sound and level list"]
                sheet.cell(column=1, row=row_max+1,value=row_max)
                sheet.cell(column=2*run, row=row_max+1,value=str(sound))
                sheet.cell(column=1+2*run, row=row_max+1,value=level)
                databse2.save(new_path2)
                visit_number=sheet.cell(column=1, row=row_max+1).value
                wb_cv.save(new_path_visit2+'\\Visit- '+str(visit_number)+ '_'+str(run)+ ' ' +sound+ '.xlsx')

            def nclick_space(event= None):
                global counter, sound_img,count_img
                key=event.char
                label_a.config(image= '', text='')
                label_b.config(image= '', text='')
                count_image_path = current_directory + '//Word_img//' + 'count_img' + '//' + '6' + '.jpg'
                count_img = ImageTk.PhotoImage(Image.open(count_image_path))
                label_balls = Label(textwindow, image=count_img, background='white')
                label_balls.place(relx=1, y=170, anchor='ne')
                orderedWords.append(''+str(wb_cv_s1.cell(row=level, column=counter+1).value))
                if level >=25 and level <=66:
                    sound_image_path=(current_directory+'//Word_img//'+str(sound)+'//'+ str(wb_cv_s1.cell(row=level, column=counter+1).value) +'.jpg')
                    sound_img=ImageTk.PhotoImage(Image.open(sound_image_path))
                    label_b.config(image= sound_img, text=str(wb_cv_s1.cell(row=level, column=counter+1).value), compound='top')
                    label_counter.config(text= str(counter+1))
                    textwindow.bind('<Key>', nclick)
                    textwindow.focus_set()
                else:
                    label_b.config(image='', text=''+str(wb_cv_s1.cell(row=level, column=counter+1).value), compound='top')
                    label_counter.config(text= str(counter+1))
                    textwindow.bind('<Key>', nclick)
                    textwindow.focus_set()


            label_a=Label(textwindow, image= '', text='Level: '+str(ws_imitate.cell(row=level, column=2).value) + ' ' +str(ws_imitate.cell(row=level, column=3).value) + ' ' +str(ws_imitate.cell(row=level, column=4).value) + ' \n Please imitate the clinician\'s model for ' + (ws_imitate.cell(row=level, column=counter+1).value)  +'. \n \n Press the space key to begin ', font=("Arial", 25))
            label_a.pack(pady=20)
            label_a.configure(background='white')
            label_b=Label(textwindow, image= '', text='', font=("Arial", 50))
            label_b.pack(pady=20)
            label_b.configure(background='white')
            label_counter=Label(textwindow, image= '', text='', font=("Arial", 50))
            label_counter.place(relx=0.99, y=0, anchor='ne')
            label_counter.configure(background='white')

            textwindow.bind('<space>', nclick_space)
            #textwindow.bind('<Key>', nclick)
            textwindow.focus_set()
            Button(textwindow, text="Quit", command=textwindow.destroy).pack(side = BOTTOM, pady=20)

            textwindow.after(1050000,warningfunc)
            textwindow.after(1200000,timarfunc)

        if participant_name== '':
            messagebox.showwarning("warning", "No Participant Entered")
            app2.destroy()
        else:
            if var_session.get()==1 or var_session.get()==3:

                def print_text(int):
                    if int ==1:
                        return ('Pre-treatment Assessment')
                    elif int ==3:
                        return ('Post-treatment Assessment')

                #tk.messagebox.showinfo(title='Information', message='Please select 4 different sounds')
                root = Toplevel (app2)
                root.title('Target Speech Sounds')

                if os.path.exists(new_path_visit2+ '\\'+print_text(var_session.get())+'.xlsx'):
                    messagebox.showwarning("warning", str(print_text(var_session.get()))+ " already exists")
                    root.destroy()
                else:
                    #tk.messagebox.showinfo(title='Information', message='Please select 4 different sounds')
                    var_pre_post1 = IntVar()
                    var_pre_post2 = IntVar()
                    var_pre_post3 = IntVar()
                    var_pre_post4 = IntVar()
                    var_pre_post5 = IntVar()
                    var_pre_post6 = IntVar()
                    var_pre_post7 = IntVar()
                    var_pre_post8 = IntVar()
                    var_pre_post9 = IntVar()
                    var_pre_post10 = IntVar()
                    var_pre_post11 = IntVar()
                    var_pre_post12 = IntVar()
                    var_pre_post13 = IntVar()
                    var_pre_post14 = IntVar()
                    var_pre_post15 = IntVar()
                    var_pre_post16 = IntVar()
                    var_pre_post17 = IntVar()
                    var_pre_post18 = IntVar()
                    var_pre_post19 = IntVar()
                    var_pre_post20 = IntVar()
                    var_pre_post21 = IntVar()
                    var_pre_post22 = IntVar()
                    Label(root,text="stop: ").grid(row=1, column=1)
                    stop_1= Checkbutton(root, text='b', variable=var_pre_post1, onvalue=1, offvalue=0).grid(row=1, column=2)
                    stop_2= Checkbutton(root, text='p', variable=var_pre_post2, onvalue=2, offvalue=0).grid(row=1, column=3)
                    stop_3= Checkbutton(root, text='t', variable=var_pre_post3, onvalue=3, offvalue=0).grid(row=1, column=4)
                    stop_4= Checkbutton(root, text='d', variable=var_pre_post4, onvalue=4, offvalue=0).grid(row=1, column=5)
                    stop_5= Checkbutton(root, text='k', variable=var_pre_post5, onvalue=5, offvalue=0).grid(row=1, column=6)
                    stop_6= Checkbutton(root, text='g', variable=var_pre_post6, onvalue=6, offvalue=0).grid(row=1, column=7)
                    Label(root,text="fricative: ").grid(row=2, column=1)
                    fricative_1= Checkbutton(root, text='f', variable=var_pre_post7, onvalue=7, offvalue=0).grid(row=2, column=2)
                    fricative_2= Checkbutton(root, text='v', variable=var_pre_post8, onvalue=8, offvalue=0).grid(row=2, column=3)
                    fricative_3= Checkbutton(root, text='s', variable=var_pre_post9, onvalue=9, offvalue=0).grid(row=2, column=4)
                    fricative_4= Checkbutton(root, text='z', variable=var_pre_post10, onvalue=10, offvalue=0).grid(row=2, column=5)
                    fricative_5= Checkbutton(root, text='\u03F4', variable=var_pre_post11, onvalue=11, offvalue=0).grid(row=2, column=6)
                    fricative_7= Checkbutton(root, text='\u03C2', variable=var_pre_post12, onvalue=12, offvalue=0).grid(row=2, column=7)
                    fricative_8= Checkbutton(root, text='h', variable=var_pre_post13, onvalue=13, offvalue=0).grid(row=2, column=8)
                    Label(root,text="affricate: ").grid(row=3, column=1)
                    affricate_1= Checkbutton(root, text='tS', variable=var_pre_post14, onvalue=14, offvalue=0).grid(row=3, column=2)
                    affricate_2= Checkbutton(root, text='dz', variable=var_pre_post15, onvalue=15, offvalue=0).grid(row=3, column=3)
                    Label(root,text="nasal: ").grid(row=4, column=1)
                    nasal_1= Checkbutton(root, text='m', variable=var_pre_post16, onvalue=16, offvalue=0).grid(row=4, column=2)
                    nasal_2= Checkbutton(root, text='n', variable=var_pre_post17, onvalue=17, offvalue=0).grid(row=4, column=3)
                    Label(root,text="others: ").grid(row=5, column=1)
                    others_1= Checkbutton(root, text='w', variable=var_pre_post18, onvalue=18, offvalue=0).grid(row=5, column=2)
                    others_2= Checkbutton(root, text='j', variable=var_pre_post19, onvalue=19, offvalue=0).grid(row=5, column=3)
                    others_3= Checkbutton(root, text='l', variable=var_pre_post20, onvalue=20, offvalue=0).grid(row=5, column=4)
                    others_4= Checkbutton(root, text='r', variable=var_pre_post21, onvalue=21, offvalue=0).grid(row=5, column=5)
                    Label(root, text="Please select upto 4 sounds").grid(row=20, column=1)
                    process_button=Button(root,text='Start', height = 2, width = 5, command=treat)
                    process_button.grid(row=20, column=8, padx=5, pady=5)

            elif var_session.get()==2:

                
                run=0
                score =0
                final_score=0
                key_score=0
                key_score_old=0
                counter_positive=0
                counter_negative=0

                Level_entry_var=IntVar()
                wb_imitate=load_workbook(current_directory+'\\imitate.xlsx')
                ws_imitate=wb_imitate.active

                root = Toplevel (app2)
                root.title('Target Speech Sounds')

                var = IntVar()
                var_V = IntVar()
                var_levelaccuracy=IntVar()

                patient_name_label=Label(root, text="Visit summary").grid(row=0, column=1)
                listBox  = ttk.Treeview(root, columns=5, show="headings")
                listBox['columns']=('visit','sound 1','Last Level sound 1', 'sound 2', 'Last Level sound 2')
                listBox.heading('#1', text='Visit', anchor=CENTER)
                listBox.heading('#2', text='Sound 1', anchor=CENTER)
                listBox.heading('#3', text='Level', anchor=CENTER)
                listBox.heading('#4', text='Sound 2', anchor=CENTER)
                listBox.heading('#5', text='Level', anchor=CENTER)
                listBox.column('#1', width=50, anchor=CENTER)
                listBox.column('#2', width=60, anchor=CENTER)
                listBox.column('#3', width=80, anchor=CENTER)
                listBox.column('#4', width=60, anchor=CENTER)
                listBox.column('#5', width=80, anchor=CENTER)

                listBox.grid(row=1, column=1, columnspan=3, rowspan=6,  sticky=E)
                scrollbar=Scrollbar(root)
                scrollbar.grid(row=2, column=4, rowspan=6)
                listBox.configure(yscrollcommand=scrollbar.set)
                scrollbar.configure(command=listBox.yview)

                global row_max
                if os.path.exists(new_path2):
                    databse2=load_workbook(new_path2)
                    sheet=databse2["sound and level list"]
                    ws_summary = pd.read_excel(new_path2, sheet_name="sound and level list")
                    row_max=sheet.max_row
                    df_rows = ws_summary.to_numpy().tolist()

                    for i in df_rows:
                        listBox.insert("", "end", values=i)
                else:
                    databse2=Workbook()
                    sheet = databse2.create_sheet(title="sound and level list")
                    row_max=1
                    sheet["A1"]="Visit No"
                    sheet["B1"]="Sound 1"
                    sheet["C1"]="Level 1"
                    sheet["D1"]="Sound 2"
                    sheet["E1"]="Level 2"
                    databse2.save(new_path2)

                Label(root, text="stop: ").grid(row=1, column=5)
                stop_1= Checkbutton(root, text='b', variable=var, onvalue=1, offvalue=0).grid(row=1, column=6)
                stop_2= Checkbutton(root, text='p', variable=var, onvalue=2, offvalue=0).grid(row=1, column=7)
                stop_3= Checkbutton(root, text='t', variable=var, onvalue=3, offvalue=0).grid(row=1, column=8)
                stop_4= Checkbutton(root, text='d', variable=var, onvalue=4, offvalue=0).grid(row=1, column=9)
                stop_5= Checkbutton(root, text='k', variable=var, onvalue=5, offvalue=0).grid(row=1, column=10)
                stop_6= Checkbutton(root, text='g', variable=var, onvalue=6, offvalue=0).grid(row=1, column=11)
                Label(root, text="fricative: ").grid(row=2, column=5)
                fricative_1= Checkbutton(root, text='f', variable=var, onvalue=7, offvalue=0).grid(row=2, column=6)
                fricative_2= Checkbutton(root, text='v', variable=var, onvalue=8, offvalue=0).grid(row=2, column=7)
                fricative_3= Checkbutton(root, text='s', variable=var, onvalue=9, offvalue=0).grid(row=2, column=8)
                fricative_4= Checkbutton(root, text='z', variable=var, onvalue=10, offvalue=0).grid(row=2, column=9)
                fricative_5= Checkbutton(root, text='\u03F4', variable=var, onvalue=11, offvalue=0).grid(row=2, column=10)
                fricative_7= Checkbutton(root, text='\u03C2', variable=var, onvalue=12, offvalue=0).grid(row=2, column=11)
                fricative_8= Checkbutton(root, text='h', variable=var, onvalue=13, offvalue=0).grid(row=2, column=12)
                Label(root, text="affricate: ").grid(row=3, column=5)
                affricate_1= Checkbutton(root, text='tS', variable=var, onvalue=14, offvalue=0).grid(row=3, column=6)
                affricate_2= Checkbutton(root, text='dz', variable=var, onvalue=15, offvalue=0).grid(row=3, column=7)
                Label(root, text="nasal: ").grid(row=4, column=5)
                nasal_1= Checkbutton(root, text='m', variable=var, onvalue=16, offvalue=0).grid(row=4, column=6)
                nasal_2= Checkbutton(root, text='n', variable=var, onvalue=17, offvalue=0).grid(row=4, column=7)
                Label(root, text="others: ").grid(row=5, column=5)
                others_1= Checkbutton(root, text='w', variable=var, onvalue=18, offvalue=0).grid(row=5, column=6)
                others_2= Checkbutton(root, text='j', variable=var, onvalue=19, offvalue=0).grid(row=5, column=7)
                others_3= Checkbutton(root, text='l', variable=var, onvalue=20, offvalue=0).grid(row=5, column=8)
                others_4= Checkbutton(root, text='r', variable=var, onvalue=21, offvalue=0).grid(row=5, column=9)
                levelaccuracyentry_label=Label(root, text="Level Accuracy: ").grid(row=8, column=1)
                R1 = Radiobutton(root, text="12", variable=var_levelaccuracy, value=12).grid(row=8, column=2)
                R2 = Radiobutton(root, text="24", variable=var_levelaccuracy, value=24).grid(row=8, column=3)
                R3 = Radiobutton(root, text="36", variable=var_levelaccuracy, value=36).grid(row=8, column=4)
                R4 = Radiobutton(root, text="48", variable=var_levelaccuracy, value=48).grid(row=8, column=5)
                R5 = Radiobutton(root, text="60", variable=var_levelaccuracy, value=60).grid(row=8, column=6)

                process_button=Button(root, text='Start',  height = 2, width = 5, command=var_states)
                process_button.grid(row=10, column=13, padx=5, pady=5)

                Label(root, text="Level: ").grid(row=9, column=1)
                level_entry = Entry(root, textvariable= Level_entry_var).grid(row=9, column=2, columnspan= 2)

                root.grid_columnconfigure([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], weight=1, uniform='a')
                root.grid_rowconfigure([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], weight=1, uniform='a')

    def client_information():
        global participant_name

        profile=Toplevel()
        profile.title("Profile Creation")

        def create_column(wb2,x):
            wb2.create_sheet(x)
            sheet = wb2[x]
            sheet["A1"]="Date"
            sheet["B1"]="Full Name"
            sheet["C1"]="Age"
            sheet["D1"]="Gender"
            sheet["E1"]="Comments"

        def get_age():
            today = date.today()
            d= int(dayEntry.get())
            m=int(monthEntry.get())
            y=int(yearEntry.get())
            age =today.year-y-((today.month, today.day)<(m,d))
            t1.config(state='normal')
            t1.delete('1.0', tk.END)
            t1.insert(tk.END,age)
            t1.config(state='disabled')

        def check():
            global participant_name

            participant_name=name.get()
            patient_list.insert(END, (name.get()))
            def clear():
                name.delete(0, END)
                comment.delete(0, END)

            def submit(visit):
                global new_path, new_path2, new_path_visit, new_path_visit2
                # v = 'visit-'+str(visit-1)

                z2=cal.get()
                y=name.get()

                today = date.today()
                birthDate = date(int(yearEntry.get()), int(monthEntry.get()), int(dayEntry.get()))
                age = today.year - birthDate.year - ((today.month, today.day) < (birthDate.month, birthDate.day))
                month=abs(today.month-birthDate.month)
                day=abs(today.day-birthDate.day)
                string_resource='resource'
                string="\\Database.xlsx"
                string2="\\Database2.xlsx"
                if os.path.exists(os.path.join(final_path, y, string_resource)):
                    pass
                else:
                    os.makedirs(os.path.join(final_path, y, string_resource))
                    new_path_visit2=os.path.join(final_path, str(y))
                    subject_database_path=os.path.join(final_path, 'Database_subjects.xlsx')
                    new_path=final_path+'\\'+str(y)+ '\\'+string_resource+string
                    new_path2=final_path+'\\'+str(y)+ '\\'+string_resource+string2
                    z1=comment.get()
                    databse_subject_ws=load_workbook(subject_database_path)
                    sheet=databse_subject_ws.active
                    sheet["A1"]="Date"
                    sheet["B1"]="Full Name"
                    sheet["C1"]="Age"
                    sheet["D1"]="Gender"
                    sheet["E1"]="Comments"

                    sheet.cell(column=1, row=sheet.max_row +1, value=z2)
                    sheet.cell(column=2, row=sheet.max_row,    value=y)
                    sheet.cell(column=3, row=sheet.max_row,    value=age)
                    sheet.cell(column=3, row=sheet.max_row,    value=str(age)+' '+'Years '+str(month) +' months ' + ' ' + str(day) + ' days')
                    sheet.cell(column=5, row=sheet.max_row,    value=z1)

                    if var_gender.get()==1:
                        sheet.cell(column=4, row=sheet.max_row, value="Male")
                    else:
                        sheet.cell(column=4, row=sheet.max_row, value="Female")

                    databse_subject_ws.save(new_path)

            y=name.get()
            string=str(y)+' '+"Database.xlsx"
            new_path=os.path.join(file_path, str(y),string)
            string2=str(y)+' '+"Database2.xlsx"
            new_path2=os.path.join(file_path, str(y),string2)
            database_subjects_file = os.path.join(final_path,'Database_subjects.xlsx')
            database_subjects = load_workbook(filename=database_subjects_file)
            database_subjects_worksheet = database_subjects.active

            database_subjects_worksheet["A1"]="Participant Name"
            database_subjects_worksheet["B1"]="Number of Visits"
            database_subjects_worksheet["C1"]="Year"
            database_subjects_worksheet["D1"]="Month"
            database_subjects_worksheet["E1"]="Day"
            database_subjects.save(database_subjects_file)

            for i in range(2,database_subjects_worksheet.max_row+1):
                if(database_subjects_worksheet[i][0].value == str(y)):
                    database_subjects_worksheet.cell(column = 2,row=i,value = database_subjects_worksheet[i][1].value+1)
                    # submit(database_subjects_worksheet[i][1].value)
                    submit(database_subjects_worksheet[i][1].value)

                    break
            else:
                newRowLocation = database_subjects_worksheet.max_row+1

                database_subjects_worksheet["A1"]="Participant Name"
                database_subjects_worksheet["B1"]="Number of Visits"
                database_subjects_worksheet["C1"]="Year"
                database_subjects_worksheet["D1"]="Month"
                database_subjects_worksheet["E1"]="Day"
                database_subjects_worksheet.cell(column=1,row=newRowLocation, value=y)
                database_subjects_worksheet.cell(column = 2, row=newRowLocation, value = 1)
                database_subjects_worksheet.cell(column = 3, row=newRowLocation, value =yearEntry.get())
                database_subjects_worksheet.cell(column = 4, row=newRowLocation, value = monthEntry.get())
                database_subjects_worksheet.cell(column = 5, row=newRowLocation, value = dayEntry.get())
                submit(1)

            database_subjects.save(database_subjects_file)
            clear()

            profile.destroy()

        part_text=StringVar()
        Label(profile, text="Participant Name").grid(row=1)
        name= Entry(profile, textvariable=part_text)
        name.grid(row=1, column=1)

        #AGE Calculator
        Label(profile,text="Year").grid(row=2)
        yearValue = StringVar()
        yearEntry = Entry(profile, textvariable=yearValue)

        Label(profile,text="Month").grid(row=3)
        monthValue = StringVar()
        monthEntry = Entry(profile, textvariable=monthValue)
        Label(profile,text="Day").grid(row=4)
        dayValue = StringVar()
        dayEntry = Entry(profile, textvariable=dayValue)

        yearEntry.grid(row=2, column=1, pady=10)
        monthEntry.grid(row=3, column=1, pady=10)
        dayEntry.grid(row=4, column=1, pady=10)

        year_value = ''
        month_value = ''
        day_value = ''
        name_value = ''


        for item in  patient_list.curselection():
            part_name = patient_list.get(item)


            if len(part_name) > 0:

                wb = load_workbook(os.path.join(final_path,'Database_subjects.xlsx'))
                ws = wb['Sheet']
                for i in range(1,ws.max_row+1):
                    if(ws[i][0].value == part_name):
                        name_value = (ws[i][0].value)
                        year_value = (ws[i][2].value)
                        month_value = (ws[i][3].value)
                        day_value = (ws[i][4].value)
                        name.insert(0,name_value)
                        yearEntry.insert(0,year_value)
                        monthEntry.insert(0,month_value)
                        dayEntry.insert(0,day_value)
                        ws.cell(column = 1, row=i, value =name.get())

        computeButton = Button(profile,text="Calculate", command=get_age)
        computeButton.grid(row=5, column=1, pady=10)
        l3 = Label(profile,text="Age ",font=('Helvetica',10,"bold")).grid(row=6)
        t1=Text(profile,width=5,height=0,state="disabled")
        t1.grid(row=6, column=1)

        Label(profile, text="Gender").grid(row=7)
        var_gender=IntVar()
        Radiobutton(profile, text="Male", variable=var_gender, value=1).grid(column=1, row=7)
        Radiobutton(profile, text="Female", variable=var_gender, value=2).grid(column=2, row=7)

        Label(profile, text= "Choose a Date").grid(row=8)
        Date=Entry(profile)
        Date.grid(row=8, column=1)
        cal = DateEntry(profile, width= 16, foreground= "white", bd=2)
        cal.grid(row=8, column=1)
        Label(profile, text="Comments").grid(row=9)
        comment= Entry(profile)
        comment.grid(row=9, column=1)

        btn1=Button(profile, text = "Ok", command=check)
        btn1.grid(row=14, column=0)
        btn2=Button(profile, text = "Cancel", command=profile.destroy)
        btn2.grid(row=14, column=1)

    def remove_item_warning ():
        def remove_item ():
            for item in  patient_list.curselection():
                del_item = patient_list.get(item)
                patient_list.delete(item)
                filename = os.path.join(final_path,'Database_subjects.xlsx')
                wb = load_workbook(filename)
                ws = wb['Sheet']
                ws.delete_rows(item+1,1)
                wb.save(filename)
                wb.close()
                shutil.rmtree(os.path.join(final_path,del_item))

        MsgBox = messagebox.askquestion ('Remove Participant','Are you sure you want to remove this participant?',icon = 'warning')
        if MsgBox == 'yes':
           remove_item()
        else:
            tk.messagebox.showinfo('Return','You will now return to the application screen')

    def select_item(event):
        global new_path_visit, new_path2, new_path_visit2, participant_name
        for item in  patient_list.curselection():
            select_item = patient_list.get(item)
            participant_name=select_item
            # patient_list.insert(END, ('Selected Profile: '+select_item))

            filename = os.path.join(final_path,'Database_subjects.xlsx')
            wb = load_workbook(filename)
            ws = wb['Sheet']
            y=str(ws[item+1][0].value)

            string_resource='resource\\'
            string="Database.xlsx"
            string2="Database2.xlsx"
            new_path_visit2=os.path.join(final_path, str(y))
            new_path=final_path+'\\'+str(y)+ '\\'+string_resource+string
            new_path2=final_path+'\\'+ y + '\\'+string_resource+string2
            if y == 'None' or y=='Participant Name':
                messagebox.showwarning("warning", "Please select the original entry")
            else:
                if os.path.exists(new_path2):
                    pass
                else:
                    databse2=Workbook()
                    sheet = databse2.create_sheet(title="sound and level list")
                    row_max=1
                    sheet["A1"]="Visit No"
                    sheet["B1"]="Sound 1"
                    sheet["C1"]="Level 1"
                    sheet["D1"]="Sound 2"
                    sheet["E1"]="Level 2"
                    databse2.save(new_path2)
                wb2 = load_workbook(new_path2)
                ws2 = wb2['sound and level list']
                ws[item+1][1].value=ws2.max_row
                wb.save(filename)

    app2=Toplevel(app)
    app2.title('HOST (Hierarchy Of Speech Targets)')

    patient_name_label=Label(app2, text="").grid(row=0, column=0)
    patient_list=Listbox(app2, height=12, width=20, border=0)
    patient_list.grid(row=1, column=0, columnspan=2, rowspan=6)

    scrollbar=Scrollbar(app2)
    scrollbar.grid(row=1, column=2, rowspan=6)
    patient_list.configure(yscrollcommand=scrollbar.set)
    scrollbar.configure(command=patient_list.yview)
    patient_list.bind('<<ListboxSelect>>', select_item)

    if not os.path.isdir(final_path):
        os.makedirs(final_path)
    if os.path.exists(os.path.join(final_path,'Database_subjects.xlsx')):
        wb = load_workbook(os.path.join(final_path,'Database_subjects.xlsx'))
    else:
        wb = openpyxl.Workbook()
        dest_filename = 'Database_subjects.xlsx'
        wb.save(os.path.join(final_path,'Database_subjects.xlsx'))

    ws = wb.active

    ws["A1"]="Participant Name"
    ws["B1"]="Number of Visits"
    ws["C1"]="Year"
    ws["D1"]="Month"
    ws["E1"]="Day"
    col_a = ws['A']
    for item in col_a:
        patient_list.insert(END,item.value)

    session_typ_label=Label(app2, text="Type of Session").grid(row=0, column=6)
    var_session=IntVar()
    R1 = Radiobutton(app2, text="Pre-treatment Assessment", variable=var_session, value=1).grid(row=1, column=6)
    R2=Radiobutton(app2, text="Intervention", variable=var_session, value=2).grid(row=2, column=6)
    R3=Radiobutton(app2, text="Post-treatment Assessment", variable=var_session, value=3).grid(row=3, column=6)
    new_btn=Button (app2, text='Add', width=12, command=client_information)
    new_btn.grid(row=8, column=0)
    delete_btn=Button (app2, text='Remove', width=12, command=remove_item_warning)
    delete_btn.grid(row=8, column=1)
    start_btn=Button (app2, text='Start', height = 2, width = 10, command=open2)
    start_btn.grid(row=10, column=8, padx=5, pady=5)

def session_type():
    session_type_window=Toplevel(app)
    btn_pretreatment=Button (session_type_window, text='Pre-treatment Assessment', width=30).pack()
    btn_treatment=Button (session_type_window, text='Intervention', width=30).pack()
    btn_posttreatment=Button (session_type_window, text='Post-treatment Assessment', width=30).pack()

def about():
    about_window=Toplevel(app)
    about_label=Label(about_window, text=" The desktop application was developed by \n the funding of National Institute of Dental and Craniofacial Research (Grant 1UG3DE030869).\n \n Principal Investigator \n Dr. Sue Ann Lee, \n Texas Tech University Health Sciences Center \n\n Co-Investigators  \n  Dr. Jo Woon Chong \n Dr. Francisco Ortega, \n Texas Tech University \n").pack()

app=Tk()
style = ttk.Style()
style.theme_use('clam')

start_btn=Button (app, text='Start Session', width=30, command=open_app)
start_btn.grid(row=0, column=3, pady=20)
session_type_btn=Button (app, text='Session Types', width=30, command=session_type)
session_type_btn.grid(row=4, column=3, padx=20, pady=20)
about_btn=Button (app, text='About', width=30, command=about)
about_btn.grid(row=6, column=3, padx=20, pady=20)
exit_btn=Button (app, text='Exit Program', width=30, command=app.destroy)
exit_btn.grid(row=9, column=3, padx=20, pady=20)

app.title('HOST (Hierarchy Of Speech Targets)')
app.geometry('250x300')

app.mainloop()
