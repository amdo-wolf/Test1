import time
from selenium import webdriver
# from selenium.webdriver import ChromeOptions as Options
from pywinauto.application import Application
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
import math
import re
import openpyxl
from datetime import datetime
import os
import win32gui # pip install pywin32
from openpyxl.styles.borders import Border, Side
from openpyxl.styles import Font
from inputimeout import inputimeout, TimeoutOccurred
import json
import warnings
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


warnings.filterwarnings('ignore')
# print(root_path)
with open(root_path/'Config.json',encoding='utf-8') as json_file:
    Config=json.load(json_file)

#Proxy Options:
PROXY_HOST = Config["PROXY_HOST"]
PROXY_PORT = Config["PROXY_PORT"]
PROXY_USER = Config["PROXY_USER"]
PROXY_PASS = Config["PROXY_PASS"]
# should set automatic proxy server (scripted proxy) http://wpad.polimi.it/wpad.dat

# number_of_articles_to_scrap
number_of_articles_to_scrap=Config["number_of_articles_to_scrap"]

#Author Page CSS:
AuthorInfoBtn_CSS=Config["AuthorInfoBtn_CSS"]
author_information_close_CSS = Config["author_information_close_CSS"]
Articles_CSS=Config["Articles_CSS"]
Affiliation_CSS=Config["Affiliation_CSS"]
Documents_Citations_HIndex_CSS=Config["Documents_Citations_HIndex_CSS"]
Author_Name_CSS='#scopus-author-profile-page-control-microui__general-information-content > h1' #Config["Author_Name_CSS"] # 'h1.typography_30d40c.font-size-3xl_30d40c.header-color_30d40c.sans_30d40c'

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
BrowserTitleToHide = Config["BrowserTitleToHide"]
BrowserHide = Config["BrowserHide"]
URLTXT=root_path/Config["URLTXT"]
TimeOut=Config["TimeOut"]
TryNum=Config["TryNum"]
request_time_out_seconds = TimeOut
sleep_time = Config["sleep_time"]
debug = Config["debug"]
save_type2_on_first_file = False

def update_css_from_config():
    with open(root_path/'Config.json',encoding='utf-8') as json_file:
        Config=json.load(json_file)
    global BrowserTitleToHide, AuthorInfoBtn_CSS, author_information_close_CSS , Articles_CSS, Affiliation_CSS
    global Documents_Citations_HIndex_CSS, Author_Name_CSS, Author2URL_CSS, Authors_Of_Article_CSS, Next_CSS
    global ArticleTitle_CSS, Journal_CSS, PublishDate_CSS, Close_Detail_Btn_CSS, show_additional_authors_CSS
    global BrowserHide , TimeOut, TryNum, request_time_out_seconds , sleep_time , debug 

    #Author Page CSS:
    AuthorInfoBtn_CSS=Config["AuthorInfoBtn_CSS"]
    author_information_close_CSS = Config["author_information_close_CSS"]
    Articles_CSS=Config["Articles_CSS"]
    Affiliation_CSS=Config["Affiliation_CSS"]
    Documents_Citations_HIndex_CSS=Config["Documents_Citations_HIndex_CSS"]
    Author_Name_CSS=Config["Author_Name_CSS"]

    #Article Page CSS:
    Author2URL_CSS=Config["Author2URL_CSS"]
    Authors_Of_Article_CSS=Config["Authors_Of_Article_CSS"]
    Next_CSS=Config["Next_CSS"]
    ArticleTitle_CSS=Config["ArticleTitle_CSS"] 
    Journal_CSS=Config["Journal_CSS"]
    PublishDate_CSS=Config["PublishDate_CSS"]
    Close_Detail_Btn_CSS=Config["Close_Detail_Btn_CSS"]
    show_additional_authors_CSS = Config["show_additional_authors_CSS"]

    #Other Options
    BrowserTitleToHide = Config["BrowserTitleToHide"]
    BrowserHide = Config["BrowserHide"]
    TimeOut=Config["TimeOut"]
    TryNum=Config["TryNum"]
    request_time_out_seconds = TimeOut
    sleep_time = Config["sleep_time"]
    debug =Config["debug"]


try:
    os.makedirs(root_path/'export')
except Exception as error:
    if debug:
        print('error 1 on make export folder. error message is: --\n',error)
    pass

#Get Beginning Of Output Excel:
try:
    Filename = inputimeout(prompt='Please Insert Beginning Of Name Of OutPutFiles:     ', timeout=TimeOut)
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


thin_border = Border(left=Side(style='thin'),right=Side(style='thin'),bottom=Side(style='thin'))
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
chrome_options.add_argument("--disable-redirects")
browser = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
# browser = webdriver.Chrome(executable_path="C:\\Users\\Administrator\\Downloads\\chromedriver-win64\\chromedriver.exe", options=chrome_options)
action = webdriver.common.action_chains.ActionChains(browser)

tryer1=0
tryer2=0
if __name__ == "__main__" :
    #Open A Page Of Site:
    browser.get('https://www.scopus.com')
    #Set Proxy:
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
    sheet.cell(1,5).value='All Emails'
    sheet.cell(1,6).value='Author URL'
    sheet.cell(1,7).value='Affiliation History'
    sheet.cell(1,8).value='Documents'
    sheet.cell(1,9).value='Citations'
    sheet.cell(1,10).value='H-Index'
    sheet.cell(1,11).value='Article Journal'
    sheet.cell(1,12).value='Article Title'
    sheet.cell(1,13).value='Article Year'
    sheet.cell(1,14).value='Article URL'
    sheet.column_dimensions['A'].width=22
    sheet.column_dimensions['B'].width=8
    sheet.column_dimensions['C'].width=24
    sheet.column_dimensions['D'].width=24
    sheet.column_dimensions['E'].width=35
    sheet.column_dimensions['F'].width=77
    sheet.column_dimensions['G'].width=17
    sheet.column_dimensions['H'].width=11
    sheet.column_dimensions['I'].width=10
    sheet.column_dimensions['J'].width=10
    sheet.column_dimensions['K'].width=45
    sheet.column_dimensions['L'].width=96
    sheet.column_dimensions['M'].width=12
    sheet.column_dimensions['N'].width=40
    BorderRange(sheet,[1,1], [1,14],thick_border)
    SetFontBold(sheet,[1,1], [1,14])
    sheet.auto_filter.ref = "B:B"
    try:
        workbook.save(OutPut_Filename)
    except Exception as error:
        if debug:
            print('error 2 on save Excel file. save in default path. error message is: --\n',error)
        workbook.save(root_path/('export/'+str(now.year)+'-'+str(now.month)+'-'+str(now.day)+ '   '+('0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+'.xlsx'))

    EmailList=list()
    EmailDict=dict()

    #Get Urls As a List:

    urls = open(root_path/('urls-authors.txt')).read()
    URL_List = list(filter(None, urls.split("\n")))

    #Open Urls in While Loop:
    
    number_of_url=0
    screen_height = browser.execute_script("return window.screen.height;")  # get the screen height of the web
    while number_of_url < len(URL_List):
        update_css_from_config()
        url=URL_List[number_of_url]
        AuthorID=re.findall(r'authorId=(\d+)',url)[0].strip()
        print(str(datetime.now().time())[0:7])
        print("\n======================================================================================")
        print('Author Link Number %s : try %s'%(number_of_url+1,tryer1+1))
        print("======================================================================================")
        print("URL :")
        print(url)
        
        First_Article_Founded=True
        Article_Journal1='Not Found'
        ArticleTitle1='Not Found'
        Article_Year1='Not Found'
        ArticleURL1='Not Found'
        Affiliation_Hisory='Not Found'
        Documents='Not Found'
        Citations='Not Found'
        HIndex='Not Found'
        Author_Name = 'Not Found'
        
        try:
            #Try To Open And If Not Open Try Again:
            browser.get(url)
            try:
                #Wait For Load an Element
                WebDriverWait(browser, request_time_out_seconds).until(
                    EC.visibility_of_element_located((By.XPATH, '/html/body/div[1]/div/div[1]/div[2]/div/div[3]/div[10]/div[5]/form/micro-ui/scopus-author-profile-page-control-microui/div[1]/div/div[1]/div/h1')))
                time.sleep(sleep_time*3)
                
                Author_Name = browser.find_element(By.XPATH, '/html/body/div[1]/div/div[1]/div[2]/div/div[3]/div[10]/div[5]/form/micro-ui/scopus-author-profile-page-control-microui/div[1]/div/div[1]/div/h1').text
                # Get Elements' Texts:
                Documents_Citations_HIndex = browser.find_elements(By.XPATH, '/html/body/div[1]/div/div[1]/div[2]/div/div[3]/div[10]/div[5]/form/micro-ui/scopus-author-profile-page-control-microui/div[1]/div/div[1]/div/section/ul')
                Documents_Citations = Documents_Citations_HIndex[0].text
                Citations = re.findall(r'\d+', Documents_Citations)[0]
                Documents = re.findall(r'\d+', Documents_Citations)[2]
                HIndex = Documents_Citations_HIndex[0].text
                HIndex = re.findall(r"\d+", HIndex)[3]
                if debug:
                    print(f"Citations: {Citations}, Documents: {Documents}, HIndex: {HIndex}")

                # Click On Author Info Btn:
                browser.find_element(By.CSS_SELECTOR, AuthorInfoBtn_CSS).click()
                time.sleep(sleep_time*3)
                # Wait For Load an Element
                WebDriverWait(browser, request_time_out_seconds).until(
                    EC.visibility_of_all_elements_located((By.XPATH, '/html/body/div[1]/div/div[1]/div[2]/div/div[3]/div[10]/div[5]/form/micro-ui/scopus-author-profile-page-control-microui/div[1]/div/div[1]/div/div[2]/div/div/div/div/div/div[3]/div/div/ul/li[1]')))
                Affiliation_Hisory = browser.find_element(By.XPATH, '/html/body/div[1]/div/div[1]/div[2]/div/div[3]/div[10]/div[5]/form/micro-ui/scopus-author-profile-page-control-microui/div[1]/div/div[1]/div/div[2]/div/div/div/div/div/div[3]/div/div/ul/li[1]/span[2]/a/span[1]').text
                print(Affiliation_Hisory)
                # close Author Info Btn:
                clickpoint = browser.find_element(By.XPATH, '/html/body/div[1]/div/div[1]/div[2]/div/div[3]/div[10]/div[5]/form/micro-ui/scopus-author-profile-page-control-microui/div[1]/div/div[1]/div/div[2]/div/div/div/header/div/button')

                action.move_to_element(WebDriverWait(browser, request_time_out_seconds)
                                                .until(EC.element_to_be_clickable(clickpoint))).click().perform()
                # browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                time.sleep(2)
                if debug:
                    print('--- Author_Name:', Author_Name, 'Documents: ', Documents, 'Citations: ', Citations, 'HIndex: ', HIndex)
                    print('---Affiliation_Hisory: ', Affiliation_Hisory)

            except Exception as error:
                if debug:
                    print('--- error 3 on save elements texts. error message is: --\n',error)
            print('\nAuthor Name : %s\n' % Author_Name)
            #Get Number Of Pages To Scrape:
            Pages=math.ceil(number_of_articles_to_scrap/10)
            if debug:
                print(f"Next_CSS: {Next_CSS}")
            browser.execute_script("window.scrollTo(0, {new_screen_height});".format(new_screen_height=screen_height/2))
            browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(1)
            """PageBtns_count = len(browser.find_elements(By.CSS_SELECTOR, Next_CSS))-2 # mines 2 is for Previous and Next buttons
            if debug:
                print(f"pages: {Pages}, PageBtns_count: {PageBtns_count}")
            if PageBtns_count == -2:
                Pages = 1
            elif PageBtns_count < Pages:  # if actual pages (PageBtns_count) is smaller than Pages that we need (to reach number_of_articles_to_scrap), """
            Pages = 1 # PageBtns_count  # then loop should be around PageBtns_count
            #Set Email List Empty:
            EmailList=list()
            # Variable number_of_scrapping_article Check Number Of Scrapping Articles:
            number_of_scrapping_article=1
            #Try To Open Pages:
            for z in range(Pages):
                print('----- scrapping articles of author in page %i: -----'%(z+1))
                # scroll to end and Wait For Load Elements
                time.sleep(1)
                browser.execute_script("window.scrollTo(0, {new_screen_height});".format(new_screen_height=screen_height/2))
                time.sleep(1)
                if debug:
                    print(f"Articles_CSS: {Articles_CSS}")
                WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_all_elements_located((By.XPATH, '//*[@id="scopus-author-profile-page-control-microui__ScopusAuthorProfilePageControlMicroui"]/div/div[2]/div/div/div[1]')))
                time.sleep(sleep_time*5)
                #Article Elements List:
                # Articles=''
                
                Articles=browser.find_elements(By.XPATH, '//*[@id="scopus-author-profile-page-control-microui__ScopusAuthorProfilePageControlMicroui"]/div/div[2]/div/div/div[1]')
                if debug:
                    print(f"found {len(Articles)} Article.")
                    if len(Articles) > 1:
                        print(f"Article 1 in page {z+1}\n: ---{Articles[0].text}")
                    # for art in Articles:
                    #     print('--hole Articles: --',art.text)
                #Try To Scrape Articles:
                number_of_article_page=0
                tryer2=0
                # article = ''
                while number_of_article_page<len(Articles):
                    # browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                    if debug:
                        print('----- article number %i try %i: -----'%(number_of_article_page+1,tryer2+1))
                    #Wait For Load an Element
                    WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.XPATH, '//*[@id="scopus-author-profile-page-control-microui__ScopusAuthorProfilePageControlMicroui"]/div/div[2]/div/div/div[1]')))
                    # time.sleep(sleep_time)
                    # browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                    Articles=browser.find_elements(By.XPATH, '//*[@id="scopus-author-profile-page-control-microui__ScopusAuthorProfilePageControlMicroui"]/div/div[2]/div/div/div[1]')
                    article=browser.find_element(By.CSS_SELECTOR, f'li.ViewType-module__egPVa:nth-child({number_of_article_page+1}) > div:nth-child(1) > div:nth-child(1) > div:nth-child(1) > div:nth-child(2) > h4:nth-child(1) > a:nth-child(1)')
                    #Get Article Url:
                    ArticleURL=article.get_attribute('href')
                    if debug:
                        print('ArticleURL: ',ArticleURL)
                    try:
                        #Try To Open And If Not Open Try Again:
                        browser.get(ArticleURL)
                        #Wait For Load an Element
                        WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.CSS_SELECTOR,PublishDate_CSS)))  # Authors_Of_Article_CSS+" els-button"
                        time.sleep(sleep_time)
                        #Author Element List:
                        try:
                            clickpoint = browser.find_element(By.CSS_SELECTOR, show_additional_authors_CSS)
                            action.move_to_element(WebDriverWait(browser, request_time_out_seconds)
                                                            .until(EC.element_to_be_clickable(clickpoint))).click().perform()
                            time.sleep(sleep_time)
                        except Exception as error:
                            if debug:
                                print("--- dosn't have additional_authors. ---")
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
                            except Exception as error:
                                if debug:
                                    print('error 5.1 on find Article_Year, ... . error message is: --\n',error)
                        print('\nArticle Number %s:'%number_of_scrapping_article)
                        print(str(datetime.now().time())[0:7])
                        print('\nTitle :                ' +ArticleTitle)
                        print('\nCorresponding Authors:\n')
                        if debug:
                            print('--- ArticleTitle: ',ArticleTitle,'--- Article_Year: ',Article_Year,'--- Article_Journal: ',Article_Journal,'--- ArticleURL: ',ArticleURL)
                    
                        if debug:
                            print(f"Authors_Of_Article_CSS: "+Authors_Of_Article_CSS)
                        #Open Authors In A While Loop:
                        Authors=browser.find_elements(By.CSS_SELECTOR,Authors_Of_Article_CSS)
                        if debug:
                            print(f"number of found authors: {len(Authors)}")
                        for author in Authors:
                            #Wait For Load Right Bar Elements:
                            WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.CSS_SELECTOR,Authors_Of_Article_CSS)))
                            time.sleep(sleep_time)
                            # Try To Get Emails If Exists:
                            try:
                                emailel=author.find_element(By.TAG_NAME,'a')
                                email=emailel.get_attribute('href')[7:]
                                AuthorName=author.find_element(By.TAG_NAME,'button').text
                                clickpoint=author.find_element(By.TAG_NAME,'button')

                                #Try Ro Click On A Location Of Btn and If Not  Successfull Click on Another Location Of Btn:
                                try:
                                    if debug:
                                        print('try , click on author')
                                    clickpoint.click()
                                except Exception as error:
                                    if debug:
                                        print('--- error 6, error on click on author. error message is: --\n', error)
                                    action.move_to_element_with_offset(WebDriverWait(browser, request_time_out_seconds)
                                                           .until(EC.element_to_be_clickable(clickpoint)),10,5).click().perform()
                                    if debug:
                                        print('except finished')
                                finally:
                                    time.sleep(sleep_time)
                                    try:
                                        WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.CSS_SELECTOR,Author2URL_CSS)))                                    
                                        AuthorURL2=browser.find_element(By.CSS_SELECTOR,Author2URL_CSS).get_attribute('href')
                                    except Exception as error:
                                        if debug:
                                            print('--- error 7 on get Author2UR. error message is: --\n',error)
                                        AuthorURL2 = "Wrong CSS for Author2UR"
                                    try:
                                        if debug:
                                            print('try to click on Close_Detail_Btn_CSS')
                                        author.find_element(By.CSS_SELECTOR,Close_Detail_Btn_CSS).click()
                                        # browser.find_element(By.CSS_SELECTOR,Close_Detail_Btn_CSS).click()
                                        time.sleep(sleep_time)
                                    except Exception as error:
                                        if debug:
                                            print('--- error 7-2 on click on Close_Detail_Btn_CSS. error message is: --\n',error)

                                
                                    Author_ID=re.findall(r'authorid=(\d+)',AuthorURL2.lower())[0].strip()
                                
                                    # If Email Exists The Author Is Correspond and IF Its URL is equal to Scrapping Author Then Author is type1 Otherwise Type2:
                                    #if debug:
                                    print('--- AuthorName: ',AuthorName,'--- email: ',email,'--- ArticleURL: ',AuthorURL2,'--- Author_ID: ',Author_ID)
                                    if Author_ID==AuthorID:
                                        print('Type1')
                                    
                                        if not email.lower() in EmailList:
                                            EmailList.append(email.lower())
                                        if First_Article_Founded:
                                            Article_Year1=Article_Year
                                            Article_Journal1=Article_Journal
                                            ArticleTitle1=ArticleTitle
                                            ArticleURL1=ArticleURL
                                            First_Article_Founded=False
                                    elif Author_ID!=AuthorID:
                                        print('Type2')
                                        AuthorName2=AuthorName
                                        Mail2=email
                                        Article_Journal2=Article_Journal
                                        ArticleTitle2=ArticleTitle
                                        Article_Year2=Article_Year
                                        ArticleURL2=ArticleURL
                                        #Set Authors Type 2 in a Dictionary To save Them After The Program:
                                        if debug:
                                            print('----if Author_ID not in EmailDict.keys()', Author_ID not in EmailDict.keys())
                                        if Author_ID not in EmailDict.keys():
                                            EmailDict[Author_ID]=list()
                                            EmailDict[Author_ID].append(AuthorName2)
                                            EmailDict[Author_ID].append(AuthorURL2)
                                            EmailDict[Author_ID].append(Article_Journal2)
                                            EmailDict[Author_ID].append(ArticleTitle2)
                                            EmailDict[Author_ID].append(Article_Year2)
                                            EmailDict[Author_ID].append(ArticleURL2)
                                            EmailDict[Author_ID].append(Mail2.lower())
                                        elif Mail2.lower() not in EmailDict[Author_ID]:
                                            EmailDict[Author_ID].append(Mail2.lower())
                                        if debug:
                                            print('--len(EmailDict): ',len(EmailDict))
                                            # print('-- EmailDict: ', EmailDict)
                                        # Save Outputs To First Excel:
                                        numrows=sheet.max_row
                                        if debug:
                                            print('type2-Save Outputs To First Excel--','numrows: ',numrows)
                                        if save_type2_on_first_file:
                                            sheet.cell(numrows+1,1).value=AuthorName2
                                            sheet.cell(numrows+1,2).value='2'
                                            sheet.cell(numrows+1,3).value=Mail2
                                            sheet.cell(numrows+1,6).value=AuthorURL2
                                            sheet.cell(numrows+1,11).value=Article_Journal2
                                            sheet.cell(numrows+1,12).value=ArticleTitle2
                                            sheet.cell(numrows+1,13).value=Article_Year2
                                            sheet.cell(numrows+1,14).value=ArticleURL2
                                            BorderRange(sheet,[numrows+1,1], [sheet.max_row,14],thin_border)
                                            try:
                                                if debug:
                                                    print('type2-try save first excel')
                                                workbook.save(OutPut_Filename)
                                            except Exception as error:
                                                if debug:
                                                    print('--- error 8 type2-try save first excel. error message is: --\n',error)
                                                workbook.save(root_path/('export/'+str(now.year)+'-'+str(now.month)+'-'+str(now.day)+ '   '+('0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+'.xlsx'))
                            except Exception as error:
                                if debug:
                                    print("--- dosen't have author email.")
                                    # print("error message is: --\n",error)
                    except Exception as error:
                        if debug:
                            print('--- error 10: in get article url. error message is: --\n',error)
                        tryer2+=1
                        if tryer2==TryNum:
                            tryer2=0
                            number_of_article_page+=1
                    else:
                        tryer2=0
                        number_of_article_page+=1
                    finally:
                        browser.back()
                        time.sleep(sleep_time)
                        browser.execute_script("window.scrollTo(0, {new_screen_height});".format(new_screen_height=screen_height/2))
                        # browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                        WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.XPATH, '//*[@id="scopus-author-profile-page-control-microui__ScopusAuthorProfilePageControlMicroui"]/div/div[2]/div/div/div[1]')))                        

                    if number_of_scrapping_article==number_of_articles_to_scrap:
                        break
                    else:
                        number_of_scrapping_article+=1

                    """try:
                        browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                        #PageBtns=browser.find_elements(By.CSS_SELECTOR,Next_CSS)
                        if debug:
                            print('len(PageBtns): ',len(PageBtns))
                        for btn in PageBtns:
                            if btn.text.strip()==str(math.ceil((number_of_scrapping_article)/10)):
                                time.sleep(sleep_time*3)
                                try:
                                    btn.click()
                                except:
                                    if debug:
                                        print('--- error 11 on click on page %s. error message is: --\n'%btn.text.strip(), error)
                                    action.move_to_element_with_offset(btn, 2, 2).click().perform()
                                time.sleep(sleep_time*3)
                                WebDriverWait(browser, request_time_out_seconds).until(EC.visibility_of_element_located((By.CSS_SELECTOR,Articles_CSS)))
                                break
                    except Exception as error:
                        if debug:
                            print("--- error 12: couldn't go to next page. error message is: --\n", error)"""


            numrows=sheet.max_row
            sheet.cell(numrows+1,1).value=Author_Name
            sheet.cell(numrows+1,2).value='1'
            try:
                sheet.cell(numrows+1,3).value=EmailList[0]
            except:
                sheet.cell(numrows+1,3).value='Not Found'
            OtherEmails=''
            if len(EmailList) >1:
                for j in range(1,len(EmailList)):
                    OtherEmails+=EmailList[j]+','
            if debug:
                print('type1-Save Outputs To First Excel--','numrows: ',numrows)
            # Save Outputs To First Excel:
            sheet.cell(numrows+1,4).value=OtherEmails
            sheet.cell(numrows+1,5).value=sheet.cell(numrows+1,3).value+","+OtherEmails
            sheet.cell(numrows+1,6).value=url
            sheet.cell(numrows+1,7).value=Affiliation_Hisory
            sheet.cell(numrows+1,8).value=Documents
            sheet.cell(numrows+1,9).value=Citations
            sheet.cell(numrows+1,10).value=HIndex
            if Article_Journal1 == "Not Found":
                Article_Journal1 = Article_Journal
            sheet.cell(numrows+1,11).value=Article_Journal1
            if ArticleTitle1 == "Not Found":
                ArticleTitle1 = ArticleTitle
            sheet.cell(numrows+1,12).value=ArticleTitle1
            if Article_Year1 == "Not Found":
                Article_Year1 = Article_Year
            sheet.cell(numrows+1,13).value=Article_Year1
            sheet.cell(numrows+1,14).value=ArticleURL1
            BorderRange(sheet,[numrows+1,1], [sheet.max_row,14],thick_border)
            try:
                if debug:
                    print('type1-try-Save Outputs To First Excel')
                workbook.save(OutPut_Filename)
            except Exception as error:
                if debug:
                    print('--- error 13 on Save type1 Outputs To First Excel. error message is: --\n', error)
                workbook.save(root_path/('export/'+str(now.year)+'-'+str(now.month)+'-'+str(now.day)+ '   '+('0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+'.xlsx'))
            
        except Exception as error:
            # exc_type, exc_obj, exc_tb = sys.exc_info()
            # fname = os.path.split(exc_tb.tb_frame.f_code.co_filename)[1]
            # print(exc_type, fname, exc_tb.tb_lineno)
            if debug:
                print('--- error 14 on get URL. error message is: --\n',error)
            tryer1+=1
            if tryer1==TryNum:
                tryer1=0
                number_of_url+=1
                numrows=sheet.max_row
                sheet.cell(numrows+1,1).value='Can Not Open'
                sheet.cell(numrows+1,2).value='1'
                sheet.cell(numrows+1,4).value=''
                sheet.cell(numrows+1,5).value=url
                sheet.cell(numrows+1,6).value=''
                sheet.cell(numrows+1,7).value=''
                sheet.cell(numrows+1,8).value=''
                sheet.cell(numrows+1,9).value=''
                sheet.cell(numrows+1,10).value=''
                sheet.cell(numrows+1,11).value=''
                sheet.cell(numrows+1,12).value=''
                sheet.cell(numrows+1,13).value=''
        else:
            tryer1=0
            number_of_url+=1

now2=datetime.now()
OutPut_Filename2=root_path/('export/'+Filename+str(now2.year)+'-'+str(now2.month)+'-'+str(now2.day)+ '   '+ ('0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+' Type2'+'.xlsx')
workbook2 = openpyxl.Workbook()
sheet2 = workbook2.active
sheet2.cell(1,1).value='Author Name'
sheet2.cell(1,2).value='Type'
sheet2.cell(1,3).value='Email'
sheet2.cell(1,4).value='Other Emails'
sheet2.cell(1,5).value='All Emails'
sheet2.cell(1,6).value='Author URL'
sheet2.cell(1,7).value='Affiliation History'
sheet2.cell(1,8).value='Documents'
sheet2.cell(1,9).value='Citations'
sheet2.cell(1,10).value='H-Index'
sheet2.cell(1,11).value='Article Journal'
sheet2.cell(1,12).value='Article Title'
sheet2.cell(1,13).value='Article Year'
sheet2.cell(1,14).value='Article URL'
sheet2.column_dimensions['A'].width=22
sheet2.column_dimensions['B'].width=8
sheet2.column_dimensions['C'].width=24
sheet2.column_dimensions['D'].width=24
sheet2.column_dimensions['E'].width=35
sheet2.column_dimensions['F'].width=77
sheet2.column_dimensions['G'].width=17
sheet2.column_dimensions['H'].width=11
sheet2.column_dimensions['I'].width=10
sheet2.column_dimensions['J'].width=10
sheet2.column_dimensions['K'].width=45
sheet2.column_dimensions['L'].width=96
sheet2.column_dimensions['M'].width=12
sheet2.column_dimensions['N'].width=40

if debug:
    print('---len(EmailDict): ',len(EmailDict), 'EmailDict: ',EmailDict)
for ID in EmailDict.keys():
    Email=''
    try:
        Email=EmailDict[ID][6]
    except:
        pass
    OtherEmails=''
    if len(EmailDict[ID]) > 7:
        for j in range (7,len(EmailDict[ID])):
            OtherEmails+=EmailDict[ID][j]+','
    numrows2=sheet2.max_row
    sheet2.cell(numrows2+1,1).value=EmailDict[ID][0]
    sheet2.cell(numrows2+1,2).value='2'
    sheet2.cell(numrows2+1,3).value=Email
    sheet2.cell(numrows2+1,4).value=OtherEmails
    sheet2.cell(numrows2+1,5).value = Email+","+OtherEmails
    sheet2.cell(numrows2+1,6).value=EmailDict[ID][1]
    sheet2.cell(numrows2+1,11).value=EmailDict[ID][2]
    sheet2.cell(numrows2+1,12).value=EmailDict[ID][3]
    sheet2.cell(numrows2+1,13).value=EmailDict[ID][4]
    sheet2.cell(numrows2+1,14).value=EmailDict[ID][5]

BorderRange(sheet2,[2,1], [sheet2.max_row,14],thin_border)
BorderRange(sheet2,[1,1], [1,14],thick_border)
SetFontBold(sheet2,[1,1], [1,14])
try:
    workbook2.save(OutPut_Filename2)
except:
    workbook2.save(root_path/('export/'+str(now2.year)+'-'+str(now2.month)+'-'+str(now2.day)+ '   '+ ('0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+' Type2'+'.xlsx'))
print("======================================================================================")
print('The Program Is Done! ')
print("======================================================================================")
# time.sleep(60*100)
browser.quit()