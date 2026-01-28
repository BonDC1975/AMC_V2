import pandas as pds
import time
import os
import sys
import FreeSimpleGUI as sg
#from pynput.mouse import Controller
from selenium.webdriver import ActionChains
from tkinter import messagebox
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver import ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import WebDriverException
from selenium.webdriver import EdgeOptions
from selenium.webdriver.edge.service import Service as EdgeService
from subprocess import CREATE_NO_WINDOW
from selenium.common.exceptions import StaleElementReferenceException


def LoginCred():
    sg.theme("DarkTeal")
    layout = [[sg.Text('Please Enter LexisNexis Credentials.', text_color='White')],
                [sg.Text('Username: ', text_color='White'), sg.InputText(key="userName", size=(300,200))], 
                [sg.Text('Password: ', text_color='White'), sg.InputText(key="passWord", size=(300,200), password_char="*")],
                [sg.Button("OK", size=(10,10)), sg.Button("Cancel", size=(10,10))]]
    window = sg.Window('LexisNexis Credentials', layout, size=(350,120))

    while True:
        event, value = window.read()
        # if Cancel or Close is selected, the tool will stop/end
        if event == "Cancel" or event == sg.WIN_CLOSED:
            print("Cancel/Exit button was selected. Closing the tool ...")
            exit()
        elif event == "OK":
            user = value["userName"]
            passwrd = value["passWord"]
            break 
    window.close()
    return user, passwrd
    
def DateRange():

    sg.theme("DarkTeal")
    layout = [[sg.Text('Please Enter Date Range in DD/MM/YYYY Format.', text_color='White')],
                [sg.Text('Start Date: ', text_color='White'), sg.InputText(key="startDate", size=(300,200))], 
                [sg.Text('End Date: ', text_color='White'), sg.InputText(key="endDate", size=(250,200))],
                [sg.Button("OK", size=(10,10)), sg.Button("Cancel", size=(10,10))]]
    window = sg.Window('Date Range', layout, size=(350,120))

    while True:
        event, value = window.read()
        # if Cancel or Close is selected, the tool will stop/end
        if event == "Cancel" or event == sg.WIN_CLOSED:
            print("Cancel/Exit button was selected. Closing the tool ...")
            exit()
        elif event == "OK":
            SDate = value["startDate"]
            EDate = value["endDate"]
            break 
    window.close()
    return SDate, EDate

def WriteToExcel():

    DATA = {'DATE': Date, 'SEARCH RESULT NUMBER':SearchNum, 'EDITOR':Editor, 'LEXIS':LXCite, 'LINK': LXCiteLink, 'OVERVIEW':OVW, 'CASE CATEGORY':CaseCat}

    DT = pds.DataFrame(DATA)

    with pds.ExcelWriter(currentFileLocation + "\\output\\" + "AMC_Tool.xlsx") as writer:
        DT.to_excel(writer, sheet_name="RESULT", index=False)

    os.startfile(currentFileLocation + "\\output\\")

def InitializeLogin():
    try:
        WebDriverWait(driver, 80).until(EC.presence_of_element_located((By.XPATH, '//*[@id="userid"]')))
        driver.find_element(By.XPATH, '//*[@id="userid"]').send_keys(user, Keys.ENTER)
        WebDriverWait(driver, 80).until(EC.presence_of_element_located((By.XPATH, '//*[@id="password"]')))
        driver.find_element(By.XPATH, '//*[@id="password"]').send_keys(passwrd, Keys.ENTER)
    except Exception as I:
        sg.popup_error("Login Failed.", title="ERROR")

def InitRelevance():
    try:
        driver.implicitly_wait(20)
        # BtnDropdown = driver.find_element(By.CSS_SELECTOR, 'button > .spacing-wrapper')
        # driver.execute_script("arguments[0].click();", BtnDropdown)
        driver.execute_script("document.querySelector('button > .spacing-wrapper').click();")

        #  ///label[@innertext='Cases']
        driver.implicitly_wait(20)
        # BtnDropCase = driver.find_element(By.XPATH, "//contenttype-list/ul//label[.='Cases']")
        # driver.execute_script("arguments[0].click();", BtnDropCase)
        driver.execute_script("e=document.querySelector('li:nth-child(2)>button>label');e?.textContent.trim()==='Cases'&&e.click();")


        search_criteria = f"""
            ("sailor") or ("navigable") or ("waterway") or ("longshore") or ("harbor") or ("admiralty") or ("nautical") or ("vessel") or ("maritime") or ("waterfront") or ("port") or 
            ("docks") or ("steamship") or ("high seas") or ("shipping") or ("seafaring") or ("shoreline") or ("at sea") or ("shelf lands") or ("container service") or ("tug boat") or 
            ("tugboat") or ("deepwater") or ("cruise ship") or ("canal zone") or ("offshore") or ("tugs") or "marine" or "barges" or "seaman" or "seaworthy" or "unseaworthy" or "shipowner") 
            or ("jones act") or ("carmack") or ("dohsa") or ("high seas act") or ("46 U.S.C.") or ("46 USC") or ("46 U.S.C.A.") or ("46 USCA") or ("46 USCS") or ("46 U.S.C.S.") or ("limitation of liability act") 
            or ("longshore and harbor") or ("33 U.S.C.") or ("33 USC") or ("33 U.S.C.A.") or ("33 USCA") or ("33 U.S.C.S.") or ("33 USCS") or ("49 U.S.C") or ("49 U.S.C.S.") or ("49 USCS") or ("49 USC") or
            ("49 U.S.C.A.") or ("49 USCA") or ("harbors act")"""
        driver.implicitly_wait(20)
        driver.find_element(By.ID, "searchTerms").send_keys(search_criteria, Keys.ENTER)

        driver.implicitly_wait(50)
        driver.execute_script("window.scrollBy(0, 200);")
        #[aria-label='Enter to expand Timeline'] .la-TriangleDown
        driver.implicitly_wait(20)
        BtnTimeline = driver.find_element(By.CSS_SELECTOR, "[aria-label='Enter to expand Timeline'] .la-TriangleDown")
        driver.execute_script("arguments[0].click();", BtnTimeline)
        driver.implicitly_wait(20)
        driver.execute_script("window.scrollBy(0, 400);")
    except Exception as I:
        sg.popup_error(I, title="InitRelevance Error")

def DateSetRange():
    try:
        #StartDate
        driver.implicitly_wait(20)
        element = driver.find_elements(By.XPATH, "//div[@class='startDateInput']/input[@type='date']")
        if element:
            element[0].send_keys(SDate)
        else:
            messagebox.showerror("ERROR", "Start Date field not found.")
        #endDate
        driver.implicitly_wait(20)
        element = driver.find_elements(By.XPATH, "//div[@class='endDateInput']/input[@type='date']")
        if element:
            element[0].send_keys(EDate)
        else:
            messagebox.showerror("ERROR", "Start Date field not found.")

        driver.implicitly_wait(20)
        #btnOK
        time.sleep(0.5)
        driver.find_element(By.XPATH, "//div[@class='timelineWrapper']//button[@type='button']").click()
    except Exception as I:
        sg.popup_error(I, title="DateSetRange Error")

def SetResult():
    messagebox.showinfo("INFO", "Processing... Please wait...")
    driver.implicitly_wait(20)
    # driver.execute_script("window.scrollBy(0, 20000);")

    # time.sleep(20)
    # driver.find_element(By.CSS_SELECTOR, '.numResultsToggle').click()

    # WebDriverWait(driver, 80).until(EC.element_to_be_clickable((By.CSS_SELECTOR, '.numResultsToggle > div > button:nth-of-type(3)')))
    # driver.find_element(By.CSS_SELECTOR, '.numResultsToggle > div > button:nth-of-type(3)').click()

    # #driver.find_element(By.XPATH, "(//h2[contains(@class, 'caseCard')])[2]").send_keys(Keys.CONTROL + Keys.HOME)
    # time.sleep(25)
    # driver.find_element(By.CSS_SELECTOR, "button#btt").click()
    # time.sleep(5)

    # #button:nth-of-type(1) > .contentTypeCount
    # #WebDriverWait(driver, 120).until(EC.element_to_be_clickable((By.CSS_SELECTOR, 'button:nth-of-type(1) > .contentTypeCount')))
    element = driver.find_element(By.CSS_SELECTOR, 'button:nth-of-type(1) > .contentTypeCount')

    messagebox.showinfo("INFO", element.text + " cases found... This may take several minutes... Please wait...")

    driver.implicitly_wait(20)
    driver.find_element(By.CSS_SELECTOR, '.icon.la-ListFull').click()
    
    driver.implicitly_wait(5)

    

    while True:
        count_titles = 0
        try:
            Links = driver.find_elements(By.CSS_SELECTOR, ".caseCard:nth-of-type(1)")
            if Links:
                
                for index, Link in enumerate(Links):
                    try:
                        # Get LinkHref
                        LinkHref_elements = driver.find_elements(By.CSS_SELECTOR, ".titleLink[href]")
                        action = ActionChains(driver)
                        action.context_click(element).perform()  # Right-click on the element
                        if index < len(LinkHref_elements):
                            LinkHref = LinkHref_elements[index].get_attribute("href")
                            print(f"Link: {LinkHref}")
                        else:
                            print(f"No LinkHref found for result {index + 1}")

                        # Get LinkT
                        LinkT_elements = driver.find_elements(By.CSS_SELECTOR, "metadata-row > div > span:nth-child(3)")
                        if index < len(LinkT_elements):
                            LinkT = LinkT_elements[index].text
                            print(f"Link Title: {LinkT}")
                        else:
                            print(f"No LinkT found for result {index + 1}")

                        # Get Ovw_present
                        Ovw_elements = driver.find_elements(By.CSS_SELECTOR, ".min.overview")
                        if index < len(Ovw_elements):
                            Ovw_present = Ovw_elements[index].text
                            CaseT = "MARITIME" if Ovw_present else "NON-MARITIME"
                            print(f"Overview: {Ovw_present}\nCase Type: {CaseT}")
                        else:
                            Ovw_present = "No Overview"
                            CaseT = "NON-MARITIME"
                            print(f"Overview: {Ovw_present}\nCase Type: {CaseT}")
                        # Get SRNum
                        SRNum_elements = driver.find_elements(By.CSS_SELECTOR, "div > div.result-right.column > div > div > div.row > div > div.column.rowNum > div > div:nth-child(1) > div > span")
                        if index < len(SRNum_elements):
                            SRNum = SRNum_elements[index].text
                            print(f"SRNum: {SRNum}")
                        else:
                            print(f"No SRNum found for result {index + 1}")

                        # Append data to lists
                        Date.append("")
                        SearchNum.append(SRNum)
                        Editor.append("")
                        LXCite.append(LinkT)
                        OVW.append(Ovw_present)
                        CaseCat.append(CaseT)
                        LXCiteLink.append(LinkHref)

                    except Exception as e:
                        print(f'Error in processing result {count_titles}:\n{str(e)}')
                        count_titles += 1  # Increment even if failed, to avoid infinite retry on bad index

            else:
                messagebox.showinfo("DONE", "End of Result.")
                print("No more results.")
                print("Writing to Excel...")
                WriteToExcel()
                driver.quit()
                break

            # Scroll to load next batch
            driver.execute_script("window.scrollBy(0, 500);")

            # Wait and go to next page
            try:
                Btn_Next = WebDriverWait(driver, 10).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, "[aria-label='Next page']"))
                )
                time.sleep(0.5)
                if Btn_Next.is_enabled():
                    driver.execute_script("arguments[0].click();", Btn_Next)
                    time.sleep(12)

                    # time.sleep(8)
                else:
                    WriteToExcel()
                    sg.popup_notify("End of Result.", title="Done!")
                    driver.quit()
                    sys.exit()

            except Exception as L:
                WriteToExcel()
                sg.popup_notify("End of Result.", title="Done!")
                driver.quit()
                sys.exit()

        except Exception as e:
            sg.popup_error(e, title="Loop-Level Error")
    


#-------------------------Script---Starts---Here------------------------------------------------------------------------------------

LXCite = []  #lorenz.delcampo@reedelsevier.com    Content_01 04/01/2025  04/30/2025
OVW = []
Date = []
SearchNum = []
Editor = []
CaseCat = []
LXCiteLink = []

# if getattr(sys, 'frozen', False):
#     # If the application is run as a bundle, the PyInstaller bootloader
#     # extends the sys module by a flag frozen=True and sets the app 
#     # path into variable _MEIPASS'.
#     currentFileLocation = sys._MEIPASS
# else:
#     currentFileLocation = os.path.dirname(os.path.abspath(__file__))

#mouse = Controller()

currentFileLocation = os.getcwd()

chrome_service = ChromeService()
# chrome_service.creationflags = CREATE_NO_WINDOW
options = ChromeOptions()
# options.add_argument("--headless")
#options.add_argument("--window-position=-4000,-4000")
options.add_argument("--start-maximized")
options.add_argument("--disable-gpu")
options.add_argument("--force-device-scale-factor=0.65")
# options = EdgeOptions()
# options.add_argument("--start-maximized")
# #options.add_argument("--headless")
#driver = webdriver.Edge(service = EdgeService(), options=options)

user, passwrd = LoginCred()

driver = webdriver.Chrome(options=options)       
driver.get("https://plus.lexis.com/zhome/?crid=8c83a2cc-f354-40f0-800c-09a1b75e4cc3")
action = ActionChains(driver)

time.sleep(5)
InitializeLogin()
messagebox.showinfo("","Initializing login credentials. Please wait...")

try:
    # WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.XPATH, '//button[contains(@aria-label, "Content Type Panel")]')))
    # element = driver.find_elements(By.XPATH, '//button[contains(@aria-label, "Content Type Panel")]')

    # ElCount  = len(element)
    # if ElCount > 0:
    time.sleep(10)
    InitRelevance()
    SDate, EDate  = DateRange()
    time.sleep(15)
    DateSetRange()
    time.sleep(15)
    SetResult()
    # else:
    #     driver.close
except Exception as L:
    messagebox.showerror("ERROR", L)
    print(L)
    #driver.quit()
