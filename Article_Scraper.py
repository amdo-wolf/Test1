import time
from selenium import webdriver
# from selenium.webdriver import ChromeOptions as Options
from pywinauto.application import Application
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
import re
import openpyxl
from datetime import datetime
import os
import win32gui
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
import json
from inputimeout import inputimeout, TimeoutOccurred
import sys 
from pathlib import Path
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager


# determine if application is a script file or frozen exe
if getattr(sys, 'frozen', False):
    root_path = Path(sys.executable).parent
elif __file__:
    root_path = Path(__file__).parent


with open(root_path/'Config.json',encoding='utf-8') as json_file:
    Config=json.load(json_file)

#Proxy Options:
PROXY_HOST = Config["PROXY_HOST"]
PROXY_PORT = Config["PROXY_PORT"]
PROXY_USER = Config["PROXY_USER"]
PROXY_PASS = Config["PROXY_PASS"]
# should set automatic proxy server (scripted proxy) http://wpad.polimi.it/wpad.dat


#Article Page CSS:
Author2URL_CSS=Config["Author2URL_CSS"]
Authors_Of_Article_CSS=Config["Authors_Of_Article_CSS"]
Next_CSS=Config["Next_CSS"]
ArticleTitle_CSS=Config["ArticleTitle_CSS"] # h2>span.Highlight-module__1p2SO
Journal_CSS=Config["Journal_CSS"]
PublishDate_CSS=Config["PublishDate_CSS"]
Close_Detail_Btn_CSS=Config["Close_Detail_Btn_CSS"]
show_additional_authors_CSS = Config["show_additional_authors_CSS"]

#Other Options
global BrowserTitleToHide
BrowserTitleToHide = Config["BrowserTitleToHide"]
BrowserHide = Config["BrowserHide"]
URLTXT=root_path/Config["URLTXT"]
TimeOut=Config["TimeOut"]
TryNum=Config["TryNum"]
request_time_out_seconds = TimeOut
sleep_time = Config["sleep_time"]
debug = Config["debug"]

try:
    os.makedirs(root_path/'export')
except Exception as error:
    if debug:
        print('error 1 on make export folder. error message: ', error)
    pass

#Get Beginning Of Output Excel:
try:
    Filename = inputimeout(prompt='Please Insert Beginning Of Name Of OutPutFile:     ', timeout=TimeOut)
except TimeoutOccurred:
    Filename= ''
Filename+=' '

now=datetime.now()
OutPut_Filename=root_path/('export/'+Filename+str(now.year)+'-'+str(now.month)+'-'+str(now.day)+ '   '+('0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+'.xlsx')

workbook = openpyxl.Workbook()
sheet = workbook.active


def enter_proxy_auth(driver,username,password):
    global BrowserTitleToHide
    driver.execute_script('document.title = "%s"' % BrowserTitleToHide)
    time.sleep(sleep_time)
    app = Application().connect(title_re=BrowserTitleToHide)
    app.top_window().send_keystrokes(username)
    app.top_window().send_keystrokes("{TAB 1}")
    app.top_window().send_keystrokes(password)
    time.sleep(sleep_time)
    app.top_window().send_keystrokes("{ENTER 1}")

def enumWindowFunc(hwnd, windowList):
    global BrowserTitleToHide
    """ win32gui.EnumWindows() callback """
    text = win32gui.GetWindowText(hwnd)
    #className = win32gui.GetClassName(hwnd)
    if text.find(BrowserTitleToHide) != -1 :
        windowList.append(hwnd)


thin_border = Border(left=Side(style='thin'),right=Side(style='thin'),top=Side(style='thin'),bottom=Side(style='thin'))
thick_border = Border(left=Side(style='thick'),right=Side(style='thick'),top=Side(style='thick'),bottom=Side(style='thick'))


def BorderRange(sheet,From, To, border):
    for i in range(From[0], To[0] + 1):
        for j in range(From[1], To[1] + 1):
            sheet.cell(row=i, column=j).border = border

def SetFontBold(sheet,From, To):
    fontStyle = Font(bold=True)
    for j in range(From[1], To[1] + 1):
        for i in range(From[0], To[0] + 1):
            sheet.cell(row=i, column=j).font = fontStyle


#Set Chrome Oprions:
prefs = {"profile.default_content_setting_values.notifications" : 2 ,"permissions.default.image": 2 ,"permissions.default.script":2 ,"permissions.default.stylesheet": 2,"permissions.default.subdocument":2}
chrome_options = Options()
chrome_options.add_argument("--start-maximized")
chrome_options.add_experimental_option("prefs",prefs)
chrome_options.add_argument("--proxy-server=%s:%s"%(PROXY_HOST,PROXY_PORT))
# browser = webdriver.Chrome('chromedriver.exe', options=chrome_options)
browser = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
# browser = webdriver.Chrome(executable_path="C:\\Users\\Administrator\\Downloads\\chromedriver-win64\\chromedriver.exe", options=chrome_options)
action = webdriver.common.action_chains.ActionChains(browser)


if __name__ == "__main__" :
    # Open A Page Of Site:
    browser.get('https://www.scopus.com')
    # Set Proxy:
    enter_proxy_auth(browser,PROXY_USER,PROXY_PASS)
    myWindows = []

    # Hide Browser
    if BrowserHide:
        win32gui.EnumWindows(enumWindowFunc, myWindows)
        for hwnd in myWindows:
            win32gui.ShowWindow(hwnd, False)


    #Set Titles Of Excel Columns And Save:
    sheet.cell(1,1).value='Author Name'
    sheet.cell(1,2).value='Type'
    sheet.cell(1,3).value='Email'
    sheet.cell(1,4).value='Other Emails'
    sheet.cell(1,5).value='Author URL'
    sheet.cell(1,6).value='Affiliation History'
    sheet.cell(1,7).value='Documents'
    sheet.cell(1,8).value='Citations'
    sheet.cell(1,9).value='H-Index'
    sheet.cell(1,10).value='Article Journal'
    sheet.cell(1,11).value='Article Title'
    sheet.cell(1,12).value='Article Year'
    sheet.cell(1,13).value='Article URL'
    sheet.column_dimensions['A'].width=22
    sheet.column_dimensions['B'].width=8
    sheet.column_dimensions['C'].width=24
    sheet.column_dimensions['D'].width=24
    sheet.column_dimensions['E'].width=77
    sheet.column_dimensions['F'].width=17
    sheet.column_dimensions['G'].width=11
    sheet.column_dimensions['H'].width=10
    sheet.column_dimensions['I'].width=10
    sheet.column_dimensions['J'].width=45
    sheet.column_dimensions['K'].width=96
    sheet.column_dimensions['L'].width=12
    sheet.column_dimensions['M'].width=40
    BorderRange(sheet,[1,1], [1,13],thick_border)
    SetFontBold(sheet,[1,1], [1,13])
    workbook.save(OutPut_Filename)
    
    #Get Urls As a List:
    urls = open(root_path/('urls-articles.txt')).read()
    URL_List = list(filter(None, urls.split("\n")))

    #Open Urls in While Loop:
    salimi = []
    i=0
    tryer1=0
    while i < len(URL_List):
        ArticleURL=URL_List[i]
        print("\n======================================================================================")
        print('Article Link Number %s try %s:'%(i+1, tryer1+1))
        print("======================================================================================")
        print("URL :")
        print(ArticleURL)
        try:
            #Try To Open And If Not Open Try Again:
            browser.get(ArticleURL)
            #Wait For Load an Element
            WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.CSS_SELECTOR,PublishDate_CSS)))  # Authors_Of_Article_CSS+" els-button"
            time.sleep(sleep_time)
            #Author Element List:
            ArticleTitle='Not Found'
            Article_Journal='Not Found'
            Article_Year='Not Found'
            #Get Elements' Texts:

            try:
                time.sleep(sleep_time)
                if debug:
                    print(f"ArticleTitle_CSS: {ArticleTitle_CSS}\n Journal_CSS: {Journal_CSS}:nth-child(1)\n PublishDate_CSS: {PublishDate_CSS}")
                ArticleTitle=browser.find_element(By.CSS_SELECTOR,ArticleTitle_CSS).text
                Article_Journal=browser.find_element(By.CSS_SELECTOR,Journal_CSS+':nth-child(1)').text
            except Exception as error:
                if debug:
                    print('error 5 on find ArticleTitle and Article_Journal, ... . error message is: --\n',error)
            for child_index in range(2,5):
                try:
                    Article_Year=re.findall(r'\d{4}',browser.find_element(By.CSS_SELECTOR,PublishDate_CSS+f':nth-child({str(child_index)})').text)
                    if len(Article_Year) > 0:
                        Article_Year = Article_Year[0]
                        break
                except Exception as error:
                    if debug:
                        print('error 5.1 on find Article_Year, ... . error message is: --\n',error)

            try:
                clickpoint = browser.find_element(By.CSS_SELECTOR, show_additional_authors_CSS)
                action.move_to_element(WebDriverWait(browser, request_time_out_seconds)
                                                .until(EC.element_to_be_clickable(clickpoint))).click().perform()
                time.sleep(sleep_time)
            except Exception as error:
                if debug:
                    print("---error 4 dont have additional_authors: ---")
            authors=browser.find_elements(By.CSS_SELECTOR,Authors_Of_Article_CSS)
            numberofAuthors=len(authors)
            if debug:
                print('--- ArticleTitle: ',ArticleTitle,'--- Article_Year: ',Article_Year,'--- Article_Journal: ',Article_Journal)
            print('Article Title :                ' +ArticleTitle)
            print('Authors:\n')
            #Open Authors In A While Loop:
            l=0
            while l<numberofAuthors:
                #Wait For Load Right Bar Elements:
                WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.CSS_SELECTOR,Authors_Of_Article_CSS)))
                time.sleep(sleep_time)
                authors=browser.find_elements(By.CSS_SELECTOR,Authors_Of_Article_CSS)
                author=authors[l]
                # Try To Get Emails If Exists:
                try:
                    Mail2=''
                    emailel=author.find_element('tag name','a')
                    email=emailel.get_attribute('href')[7:]
                    Mail2=email
                except Exception as error:
                    if debug:
                        print("doesn't have email.")
                # Anyway Do  This:
                finally:
                    AuthorName=author.find_element('tag name','button').text
                    print(AuthorName)
                    clickpoint=author.find_element('tag name','button')

                    #Try Ro Click On A Location Of Btn and If Not  Successfull Click on Another Location Of Btn:
                    try:
                        clickpoint.click()
                    except Exception as error:
                        if debug:
                            print("couldn't click on author. try again in anothor offset. error message: ", error)
                        action.move_to_element_with_offset(WebDriverWait(browser, request_time_out_seconds)
                                                .until(EC.element_to_be_clickable(clickpoint)),10,5).click().perform()
                    finally:
                        try:
                            xpath = "//a[.//span[contains(text(), 'View full profile')]]"
                            WebDriverWait(browser, request_time_out_seconds).until(
                                                EC.presence_of_element_located((By.XPATH, xpath))
                                            )
                            AuthorURL = browser.find_element(By.XPATH, xpath).get_attribute("href")
                        except Exception as error:
                            #if debug:
                            print('--- error 7 on get Author2UR. error message: ', error)
                            AuthorURL = "Wrong CSS for Author2UR"
                        try:
                            if debug:
                                print('try to click on Close_Detail_Btn_CSS')
                            author.find_element(By.CSS_SELECTOR,Close_Detail_Btn_CSS).click()
                            # browser.find_element(By.CSS_SELECTOR,Close_Detail_Btn_CSS).click()
                            time.sleep(sleep_time*5)
                        except Exception as error:
                            if debug:
                                print('--- error 7-2 on click on Close_Detail_Btn_CSS')
                    
                    # Save Outputs To Excel:
                    numrows=sheet.max_row

                    sheet.cell(numrows+1,1).value=AuthorName
                    sheet.cell(numrows+1,2).value='3'
                    sheet.cell(numrows+1,3).value=Mail2
                    sheet.cell(numrows+1,5).value=AuthorURL
                    sheet.cell(numrows+1,10).value=Article_Journal
                    sheet.cell(numrows+1,11).value=ArticleTitle
                    sheet.cell(numrows+1,12).value=Article_Year
                    sheet.cell(numrows+1,13).value=ArticleURL
                    salimi.append(AuthorURL)

                    BorderRange(sheet,[numrows+1,1], [sheet.max_row,13],thin_border)
                    workbook.save(OutPut_Filename)
                    l+=1
        except Exception as error:
            if debug:
                print('error on get url. error message: ', error)
            tryer1+=1
            if tryer1==TryNum:
                tryer1=0
                i+=1
        else:
            tryer1=0
            i+=1

    with open(root_path/('urls-authors.txt'), "w") as file:
        for item in salimi:
            file.write(item + "\n")

print("======================================================================================")
print('The Program Is Done! ')
print("======================================================================================")
# time.sleep(60*100)
browser.quit()