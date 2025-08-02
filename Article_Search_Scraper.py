import time
from selenium import webdriver
# from selenium.webdriver import ChromeOptions as Options
from pywinauto.application import Application
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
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
import math
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager


# determine if application is a script file or frozen exe
if getattr(sys, 'frozen', False):
    root_path = Path(sys.executable).parent
elif __file__:
    root_path = Path(__file__).parent


with open(root_path/'Config.json', encoding='utf-8') as json_file:
    Config = json.load(json_file)

try:
    os.makedirs(root_path/'export')
except Exception as error:
    # print('error 1 on make export folder')
    pass

# Proxy Options:
PROXY_HOST = Config["PROXY_HOST"]
PROXY_PORT = Config["PROXY_PORT"]
PROXY_USER = Config["PROXY_USER"]
PROXY_PASS = Config["PROXY_PASS"]
# should set automatic proxy server (scripted proxy) http://wpad.polimi.it/wpad.dat

# number_of_articles_to_scrap
number_of_search_articles_to_scrap = Config["number_of_search_articles_to_scrap"]
Articles_search_CSS = Config["Articles_search_CSS"]
Articles_search_CSS2 = Config["Articles_search_CSS2"]
Articles_search_selectmenu_CSS = Config["Articles_search_selectmenu_CSS"]
Articles_search_page_item_show2 = Config["Articles_search_page_item_show2"]
Articles_search_selectmenu_CSS2 = Config["Articles_search_selectmenu_CSS2"]
new_version_button_CSS = Config["new_version_button"]
Articles_search_close_guide = Config["Articles_search_close_guide"]
Articles_search_page_item_CSS = Config["Articles_search_page_item"]

# Other Options
global BrowserTitleToHide
BrowserTitleToHide = Config["BrowserTitleToHide"]
BrowserHide = Config["BrowserHide"]
URLTXT = root_path/Config["URLTXT_search"]
TimeOut = Config["TimeOut"]
TryNum = Config["TryNum"]
request_time_out_seconds = TimeOut
sleep_time = Config["sleep_time"]
debug = Config["debug"]

# Get Beginning Of Output Excel:
try:
    Filename = inputimeout(
        prompt='Please Insert Beginning Of Name Of OutPutFile:     ', timeout=TimeOut)
except TimeoutOccurred:
    Filename = ''
Filename += ' '

now = datetime.now()
OutPut_Filename = root_path/('export/'+Filename+str(now.year)+'-'+str(now.month)+'-'+str(now.day) + '   '+(
    '0'+str(now.hour))[-2:]+'.'+('0'+str(now.minute))[-2:]+'.'+('0'+str(now.second))[-2:]+'.xlsx')

workbook = openpyxl.Workbook()
sheet = workbook.active


def enter_proxy_auth(driver, username, password):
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
    # className = win32gui.GetClassName(hwnd)
    if text.find(BrowserTitleToHide) != -1:
        windowList.append(hwnd)


thin_border = Border(left=Side(style='thin'), right=Side(
    style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
thick_border = Border(left=Side(style='thick'), right=Side(
    style='thick'), top=Side(style='thick'), bottom=Side(style='thick'))


def BorderRange(sheet, From, To, border):
    for i in range(From[0], To[0] + 1):
        for j in range(From[1], To[1] + 1):
            sheet.cell(row=i, column=j).border = border


def SetFontBold(sheet, From, To):
    fontStyle = Font(bold=True)
    for j in range(From[1], To[1] + 1):
        for i in range(From[0], To[0] + 1):
            sheet.cell(row=i, column=j).font = fontStyle


# Set Chrome Oprions:
prefs = {"profile.default_content_setting_values.notifications": 2, "permissions.default.image": 2,
         "permissions.default.script": 2, "permissions.default.stylesheet": 2, "permissions.default.subdocument": 2}
chrome_options = Options()
chrome_options.add_argument("--start-maximized")
chrome_options.add_experimental_option("prefs", prefs)
chrome_options.add_argument("--proxy-server=%s:%s" % (PROXY_HOST, PROXY_PORT))
# browser = webdriver.Chrome('chromedriver.exe', options=chrome_options)
browser = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
# browser = webdriver.Chrome(executable_path="C:\\Users\\Administrator\\Downloads\\chromedriver-win64\\chromedriver.exe", options=chrome_options)
action = webdriver.common.action_chains.ActionChains(browser)


if __name__ == "__main__":
    # Open A Page Of Site:
    browser.get('https://www.scopus.com')
    # Set Proxy:
    enter_proxy_auth(browser, PROXY_USER, PROXY_PASS)
    myWindows = []

    # Hide Browser
    if BrowserHide:
        win32gui.EnumWindows(enumWindowFunc, myWindows)
        for hwnd in myWindows:
            win32gui.ShowWindow(hwnd, False)

    # Set Titles Of Excel Columns And Save:
    sheet.cell(1, 1).value = 'Article Title'
    sheet.cell(1, 2).value = 'Article URL'
    sheet.column_dimensions['A'].width = 96
    sheet.column_dimensions['B'].width = 40
    BorderRange(sheet, [1, 1], [1, 2], thick_border)
    SetFontBold(sheet, [1, 1], [1, 2])
    workbook.save(OutPut_Filename)

    # Get Urls As a List:
    urls = open(root_path/('urls.txt')).read()
    URL_List = list(filter(None, urls.split("\n")))

    global article_in_page
    # just open first URL and find 'try new version' and 'close guide' buttons and close theme
    browser.get(URL_List[0])    
    try:
        WebDriverWait(browser, request_time_out_seconds).until(
            EC.visibility_of_element_located((By.CSS_SELECTOR, new_version_button_CSS)))
        browser.find_element(
            By.CSS_SELECTOR, new_version_button_CSS).click()
        # find 'close guide' button
        try:
            WebDriverWait(browser, request_time_out_seconds).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, Articles_search_close_guide)))
            browser.find_element(
                By.CSS_SELECTOR, Articles_search_close_guide).click()
        except Exception as error:
            # maby its didn't apear
            if debug:
                print("--- info 1: couldn't find 'Articles_search_close_guide'")
    except Exception as error:
        # its already new version of search
        if debug:
            print("--- info 2: couldn't find 'try new version' botton.")
        try:
            WebDriverWait(browser, request_time_out_seconds).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, Articles_search_close_guide)))
            browser.find_element(
                By.CSS_SELECTOR, Articles_search_close_guide).click()
        except Exception as error:
            # maby its didn't apear
            if debug:
                print("--- info 3: couldn't find 'Articles_search_close_guide'")
    # Open Urls in While Loop:
    salimi=[]
    url_index = 0
    tryer1 = 0
    while url_index < len(URL_List):
        search_url = URL_List[url_index]
        print("\n======================================================================================")
        print('Article in search url number %s try %s:' % (url_index+1,tryer1+1))
        print("======================================================================================")
        print("search URL :")
        print(search_url)
        try:
            # Try To Open And If Not Open Try Again:
            browser.get(search_url)
            # try to show maximum posible search result in one page. (pagination)
            try:
                WebDriverWait(browser, request_time_out_seconds).until(EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, Articles_search_selectmenu_CSS))).click()
                time.sleep(sleep_time)
                item = browser.find_elements(
                    By.CSS_SELECTOR, Articles_search_selectmenu_CSS+" option")[-1]
                item_text = item.text
                item.click()
                time.sleep(sleep_time)
                WebDriverWait(browser, request_time_out_seconds).until(EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, Articles_search_CSS)))
            except Exception as error:
                if debug:
                    print("--- info 4: couldn't click on pagination.: ", error)
            finally:
                article_in_page = int(item_text.split(' ')[0])
                if debug:
                    print('article_in_page: ', article_in_page)
                try:
                    time.sleep(sleep_time)
                    WebDriverWait(browser, request_time_out_seconds).until(
                        EC.visibility_of_element_located((By.CSS_SELECTOR, Articles_search_CSS)))
                    # determine number of loop to scrap 'number_of_search_articles_to_scrap'
                    if debug:
                        print(f"number_of_search_articles_to_scrap: {number_of_search_articles_to_scrap} - type: {type(number_of_search_articles_to_scrap)}")
                    page_count = math.ceil(
                        number_of_search_articles_to_scrap / article_in_page)
                    if debug:
                        print(f"page_count: {page_count}")
                        found_articles = browser.find_elements(By.CSS_SELECTOR, Articles_search_page_item_CSS)
                        print("found_articles type: ",type(found_articles))
                        print("len found articles: ",len(found_articles))
                    if len(browser.find_elements(By.CSS_SELECTOR, Articles_search_page_item_CSS)) > 3:
                        if debug:
                            print("inside actual_page_count")
                            print("item -2: ",browser.find_elements(
                            By.CSS_SELECTOR, Articles_search_page_item_CSS)[-2])
                            print("item -2 text: ",browser.find_elements(
                            By.CSS_SELECTOR, Articles_search_page_item_CSS)[-2].text)
                        actual_page_count = int(browser.find_elements(
                            By.CSS_SELECTOR, Articles_search_page_item_CSS)[-2].text)
                    else:
                        actual_page_count = 1
                    if debug:
                        print('--- article_in_page: ', article_in_page, 'number_of_search_articles_to_scrap: ',
                            number_of_search_articles_to_scrap, 'page_count: ', page_count)
                    num_scrapped = 1
                    for page_index in range(1, page_count+1):
                        try:
                            if debug:
                                print('-- page_index: ', page_index, 'actual_page_count: ', actual_page_count)
                            if page_index > actual_page_count:
                                print('there is no more result. stop scrapping')
                                break
                            elif num_scrapped % article_in_page == 1 and num_scrapped != 1:  #
                                browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                                pages = browser.find_elements(By.CSS_SELECTOR, Articles_search_page_item_CSS)
                                next_page = ''
                                for page in pages:
                                    if page.text.isnumeric() and int(page.text) == page_index:
                                        if debug:
                                            print('--- next_page.text: ',page.text)
                                        page.click()
                                        time.sleep(sleep_time)
                                        WebDriverWait(browser, request_time_out_seconds).until(
                                            EC.visibility_of_element_located((By.CSS_SELECTOR, Articles_search_CSS)))
                                        break
                                print('gone to page %i'%page_index)
                            Articles = browser.find_elements(
                                By.CSS_SELECTOR, Articles_search_CSS)
                            print('--- there is %i Article in page %i. ' %(len(Articles), page_index))
                            # print(Articles[-1].text)
                            # time.sleep(sleep_time)
                            Article_title = 'Not Found'
                            Article_url = 'Not Found'
                            # Get Articles Title and URL:
                            len_articles = len(Articles)
                            article_index = 0
                            for article in Articles:
                                if num_scrapped == number_of_search_articles_to_scrap+1:
                                    print('reached the "number_of_search_articles_to_scrap". stop scrapping')
                                    break
                                Article_title = article.text
                                Article_url = article.get_attribute('href')
                                # print('-------------\nArticle %i title: %s\nand Article URL is:\n%s' %
                                #       (num_scrapped, Article_title, Article_url))
                                # Save Outputs To Excel:
                                numrows = sheet.max_row
                                sheet.cell(numrows+1, 1).value = Article_title
                                sheet.cell(numrows+1, 2).value = Article_url
                                workbook.save(OutPut_Filename)
                                num_scrapped += 1
                                salimi.append(Article_url)
                        except Exception as error:
                            print("--- info 5: couldn't scrape articles in page %i"%page_index, error)
                except Exception as error:
                    print("--- info 6: couldn't scrape articles ", error)
        except Exception as error:
            tryer1 += 1
            if tryer1 == TryNum:
                tryer1 = 0
                url_index += 1
        else:
            tryer1 = 0
            url_index += 1

    with open(root_path/('urls-articles.txt'), "w") as file:
        for item in salimi:
            file.write(item + "\n")

print("======================================================================================")
print('The Program Is Done! ')
print("======================================================================================")
# time.sleep(60*100)
browser.quit()