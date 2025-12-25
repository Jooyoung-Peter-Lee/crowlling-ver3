from selenium import webdriver
from webdriver_manager.chrome import ChromeDriverManager
from seleniumbase import Driver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import TimeoutException, WebDriverException
import time
import openpyxl
import datetime
import requests
import os
import sys
from PyQt5.QtWidgets import QApplication, QWidget, QLabel, QLineEdit, QPushButton, QVBoxLayout
import re
from bs4 import BeautifulSoup

from PyInstaller.utils.hooks import collect_data_files

datas = collect_data_files('PyQt5')


class MyApp(QWidget):

    def __init__(self):
        super().__init__()
        self.initUI()

    def initUI(self):
        #self.lbl = QLabel(self)
        #self.lbl.move(60, 20)

        label1= QLabel('검색어 : ',self)
        label1.move(30, 52)

        self.qle1 = QLineEdit(self)
        self.qle1.move(120, 50)
        #self.qle1.textChanged[str].connect(self.onChanged)

        label2= QLabel('페이지 수 : ',self)
        label2.move(30, 102)

        self.qle2 = QLineEdit(self)
        self.qle2.move(120, 100)
        #self.qle2.textChanged[str].connect(self.onChanged)
        
        btn1 = QPushButton('검색', self)
        btn1.setCheckable(True)
        btn1.toggle()
        btn1.move(150,150)
        btn1.clicked.connect(self.onButtonClicked)


        vbox = QVBoxLayout()
        vbox.addWidget(btn1)



        self.setWindowTitle('MHmall웹크롤링')
        self.setGeometry(400, 400, 400, 200)
        self.show()


    """
    def onChanged(self, text):
        self.lbl.setText(text)
        self.lbl.adjustSize()
    """
    def onButtonClicked(self):
        text_from_lineedit1 = self.qle1.text()  # QLineEdit에서 텍스트 가져오기
        text_from_lineedit2 = self.qle2.text()  # QLineEdit에서 텍스트 가져오기
        print("버튼이 눌렸습니다! 입력된 텍스트:", text_from_lineedit1, text_from_lineedit2)
        self.getDatafromBrowser(text_from_lineedit1,text_from_lineedit2)
    
    def getDatafromBrowser(self,text1,text2):
        options=Options()
        options.add_argument("--start-maximized")
        folder_path='C:/검색리스트'
        if not os.path.exists(folder_path):
    # 폴더가 존재하지 않으면 새 폴더 생성
           os.makedirs(folder_path)
           print(f"{folder_path} 폴더가 생성되었습니다.")
        else:
            print(f"{folder_path} 폴더는 이미 존재합니다.")

        image_path = folder_path
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '호스팅주소리스트'
        
        ws['B1'] = '상품명'
        ws['C1'] = '코드'
        ws['D1'] = '정상가'
        ws['E1'] = '대표이미지'
        ws['F1'] = '추가이미지1'
        ws['G1'] = '추가이미지2'
        ws['H1'] = '상세페이지'



        word = text1
        page_path_num=int(text2)

        #dpath = 'C:\chromedriver.exe'
        #service=Service(dpath)
        #browser = webdriver.Chrome(service=service,options=options)
        
        # 타임아웃 설정을 포함한 Driver 생성
        browser = None
        max_retries = 3
        retry_count = 0
        
        while retry_count < max_retries:
            try:
                print(f"브라우저 초기화 시도 {retry_count + 1}/{max_retries}...")
                # seleniumbase Driver는 timeout 인자를 받지 않음
                browser = Driver(browser="chrome", headless=False)
                
                # 타임아웃 설정 (더 긴 시간으로 설정)
                # 페이지 로드 타임아웃: 180초
                browser.set_page_load_timeout(180)
                # 스크립트 타임아웃: 180초
                browser.set_script_timeout(180)
                # 요소 찾기 대기 시간: 15초
                browser.implicitly_wait(15)
                
                print("페이지 로드 시작...")
                browser.get('https://mhmall.co.kr/')
                print("페이지 로드 완료")
                break  # 성공하면 루프 탈출
                
            except TimeoutException as e:
                retry_count += 1
                print(f"페이지 로드 타임아웃 발생 (시도 {retry_count}/{max_retries}): {e}")
                if browser:
                    try:
                        browser.quit()
                    except:
                        pass
                if retry_count < max_retries:
                    print(f"{5 * retry_count}초 후 재시도...")
                    time.sleep(5 * retry_count)
                else:
                    print("최대 재시도 횟수 초과. 네트워크 연결을 확인하세요.")
                    raise
                    
            except WebDriverException as e:
                retry_count += 1
                print(f"WebDriver 오류 발생 (시도 {retry_count}/{max_retries}): {e}")
                if browser:
                    try:
                        browser.quit()
                    except:
                        pass
                if retry_count < max_retries:
                    print(f"{5 * retry_count}초 후 재시도...")
                    time.sleep(5 * retry_count)
                else:
                    print("최대 재시도 횟수 초과.")
                    raise
                    
            except Exception as e:
                retry_count += 1
                print(f"예상치 못한 오류 발생 (시도 {retry_count}/{max_retries}): {e}")
                if browser:
                    try:
                        browser.quit()
                    except:
                        pass
                if retry_count < max_retries:
                    print(f"{5 * retry_count}초 후 재시도...")
                    time.sleep(5 * retry_count)
                else:
                    raise
        
        if browser is None:
            raise Exception("브라우저 초기화에 실패했습니다.")
        try:
            click=browser.find_element(By.CSS_SELECTOR,'#grb-close-x > picture > img')
            click.click()
        except:
            pass

        search=browser.find_element(By.CSS_SELECTOR,'#header > div > div.headerTopArea > div > div.searchArea > div.search > form > fieldset > input')
        search.click()
        search.send_keys(word)

        time.sleep(2)

        path=browser.find_element(By.CSS_SELECTOR,'#header > div > div.headerTopArea > div > div.searchArea > div.search > form > fieldset > a')
        path.click()
        time.sleep(2)

        for_check = 0
        page=1
        
        
        
        while page < page_path_num+1 :
            a=2
            count_len=len(browser.find_elements(By.CLASS_NAME,"item-cont"))
            print("count_len is :",count_len)
            if count_len <6:
                count_len +=1
            
            if count_len > 6:
                count_len = 6
    
        
            while a < count_len+1: #17
                i=1
                while i < 5: #5
                    try :
                        url1 ='#searchWrap > div.page-body > div.item-wrap > div:nth-child('
                        url2= ') > dl:nth-child('
                        url3=') > dt > a > img'
                        


                        url=url1+str(a)+url2+str(i)+url3
                        print(url)
                        path=browser.find_element(By.CSS_SELECTOR,url)
                        path.click()
                        time.sleep(2)
                        print('i :',i)
                        time.sleep(2)
                    

                    

                        try:
                
                        
                            try :
                                browser.implicitly_wait(10)


                                try:
                                    # 첫 번째 요소들 찾기
                                    Title_image = browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.multiImgArea.swiper-container > ul > div > div > li.list.swiper-slide.slick-slide.slick-current.slick-active > span > img')
                                    sum_image1 = browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.multiImgInfoArea.slickInit.slick-initialized.slick-slider > div > div > li:nth-child(2) > span > img')
                                    sum_image2 = browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.multiImgInfoArea.slickInit.slick-initialized.slick-slider > div > div > li:nth-child(3) > span > img')
                                    
                                    # 이미지 URL 추출
                                    Title_image_url = Title_image.get_attribute('src')
                                    sum_image1_url = sum_image1.get_attribute('src')
                                    sume_image2_url = sum_image2.get_attribute('src')
                                except Exception as e:
                                    # 예외가 발생하면 대체 이미지 URL 설정
                                    print(f"Error occurred: {e}")  # 오류 출력 (디버그용)
                                    
                                    Title_image_url = None  # 기본 값 설정
                                    sum_image1_url = "없음"
                                    sume_image2_url = "없음"
                                    
                                    # 두 번째 방식으로 이미지 URL 찾기
                                    try:
                                        Title_image = browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.thumb > img')
                                        Title_image_url = Title_image.get_attribute('src')
                                    except Exception as e:
                                        print(f"Error occurred while fetching backup image: {e}")  # 두 번째 예외도 디버깅


                                
                                browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                                time.sleep(2)
                    
                                
                
                                name1_path= browser.find_element(By.CSS_SELECTOR, '#detailCommonInfo > div.commonInfoBox.delivery_cont > div:nth-child(1) > dl > dd')
                                name1=name1_path.text
                                print('파일명:', name1)
                                if name1=="상세페이지참조":
                                    name1_path= browser.find_element(By.XPATH, "//img[contains(@src,'_01.jpg')]")
                                    name1=name1_path.get_attribute('src')
                                    name1=name1[-16:-7]
                                    print('파일명:', name1)
                                else :
                                    print("파일생성")
                                    
                                folder_path= image_path + '/' + name1 
                                if not os.path.exists(folder_path):
                                # 폴더가 존재하지 않으면 새 폴더 생성
                                    os.makedirs(folder_path)
                                    print(f"{folder_path} 폴더가 생성되었습니다.")
                                else:
                                    print(f"{folder_path} 폴더는 이미 존재합니다.")



                                name=Title_image_url[-23:-16]
                                print(name)
                                save_name = folder_path +'/'+ name + '.jpg' #대표이미지 저장
                                print(save_name)

                                response = requests.get(Title_image_url)
                                if response.status_code == 200:
                                    with open(save_name, 'wb') as file:
                                        file.write(response.content)

                                
                                if sum_image1_url != "없음" and sume_image2_url != "없음":
                        
                                    name=sum_image1_url[-10:-4]
                                    save_name = folder_path +'/'+ name + '.jpg'  #sum이미지 저장
                                    print(save_name)

                                    response = requests.get(sum_image1_url)
                                    if response.status_code == 200:
                                        with open(save_name, 'wb') as file:
                                            file.write(response.content)
                                
                                    name= sume_image2_url[-10:-4]
                                    save_name = folder_path +'/'+ name + '.jpg'  #sum이미지 저장
                                    print(save_name)

                                    response = requests.get(sume_image2_url)
                                    if response.status_code == 200:
                                        with open(save_name, 'wb') as file:
                                            file.write(response.content)


                            

                                #Pre_detail=browser.find_element(By.ID, 'productDetail')
                                #print("2")

                                Details=browser.find_elements(By.XPATH,'//div[2]//div[5]//div[3]//img')
                                #Details=browser.find_elements(By.XPATH,"//img[@id='productDetail']")
                                #print("3")/html/body/div[1]/div[4]/div/div[2]/div/div[2]/div[5]/div[3]/img[4]

                        
                                Detail_url_info=[]
                                #print("Detail주소 받을 리스트 생성")

                                
                                
                                    
                                for Detail in Details :
                                    Detail_image_url=Detail.get_attribute('src')
                                    #print("Detail_image_url",Detail_image_url)
                                    check=Detail_image_url[-3:]
                                    print("check",check)
                                    name= Detail_image_url[-16:-4]

                                    try :
                                        name=re.sub('/','',name)
                                        #print("/ 제거")
                                    except :
                                        print("/제거할필요없음")

                                    if check=='jpg':
                                        save_name= folder_path +'/'+ name+'.jpg'
                                    elif check=='gif':
                                        save_name= folder_path +'/'+ name+'.gif'
                                    elif check=='png':
                                        save_name= folder_path +'/'+ name+'.png'
                                    

                                    print("저장경로:",save_name)

                                    """
                                    잘못 세이브 될 파일 제외하고 저장하기
                                    """

                                    if name == "ductnotice1" :
                                        print("패스")
                                    elif name == "ductnotice2" :
                                        print("패스")
                                    elif name == "anotice_cda":
                                        print("패스")
                                    elif name == "hnco19731122":
                                        print("패스")
                                    elif name == "modernhouse":
                                        print("패스")
                                    elif name == "gesneo_lock":
                                        print("패스")
                                    elif name == "genso":
                                        print("패스")
                                    elif name == "anotice_cda":
                                        print("패스")
                                    elif name == "notice_cca":
                                        pass
                                    else :                               

                                        response = requests.get(Detail_image_url)
                                        if response.status_code == 200:
                                            with open(save_name, 'wb') as file:
                                                file.write(response.content)
                                        print("저장 완료")
                                        Detail_url_info.append(Detail_image_url)
                                        print(Detail_url_info)
                                
                                


                        
                        
                            except Exception as e : 
                                name1= "오류"
                                Title_image_url = "오류"
                                Detail_image_url = "오류"
                                sum_image1_url = "오류"
                                sume_image2_url = "오류"
                                print(f"url오류 {e}")

                            

                                            




                            # 페이지 제일 위로 스크롤하는 자바스크립트 실행
                            browser.execute_script("window.scrollTo(0, 0);")
                            name_element = browser.find_element(By.CSS_SELECTOR,'#prdInfoArea > div > div.tit-prd > h3')
                            name = name_element.text
                            print("상품명",name)
                            price_element = browser.find_element(By.CSS_SELECTOR,'#prdInfoArea > div > div.table-opt > table > tbody > tr:nth-child(1) > td > div')
                            price_txt = price_element.text        
                            price_num=price_txt.replace('원','')
                            print("가격",price_num)
                            product_code = name1
                            print("코드",product_code)
                            
                            html = browser.page_source
                            soup = BeautifulSoup(html, 'html.parser')

                            item_infos = soup.select('.commonInfoBox.delivery_cont')

                            # 여러 item_infos 요소가 있을 수 있으므로 반복문을 사용
                            for item_info in item_infos:
                                dl_tags = item_info.select('dl')
                                for dl in dl_tags:
                                    dt_tag = dl.select_one('dt')  # <dt> 태그 찾기
                                    dd_tag = dl.select_one('dd')  # <dd> 태그 찾기
                                    if dt_tag and dd_tag:
                                        # '제조국'이란 값이 있을 때만 dd 값 출력    
                                        if dt_tag.text.strip() == '제조국' or dt_tag.text.strip() == '제조국 또는 원산지' or dt_tag.text.strip() == '수입자, 제조국 및 제조사':
                                            country=dd_tag.text.strip()
                                            print(dd_tag.text.strip()) 
                                        
                                        
                                        

                            data = name, product_code, price_num, Title_image_url, sum_image1_url, sume_image2_url, ','.join(Detail_url_info),country

                            row_number = for_check+2  # 채우고자 하는 행 번호
                            start_column = 2  # 채우기 시작할 열 번호
                            end_column = 9  # 채우기 종료할 열 번호
                            column_count = 0

                            for column in range(start_column, end_column + 1):
                                cell = ws.cell(row=row_number, column=column)
                                cell.value = data[column_count]
                                column_count += 1


                
                            for_check += 1
                            wb.save(f'리스트_{word}.xlsx')
                            i += 1
            

                            browser.back()
                        except Exception as e : 
                            i += 1
                            print(f"에러 {e}")
                            browser.back()

                    except Exception as e:
                        i += 1
                        print(f"페이지를 찾지 못했습니다. 에러:{e}")
                    
                           


                a += 1

                print('a :',a)
    
            try :
                page += 1
                
                if page ==3 :
                    page+=1
                    page_path_num+=1

                page_path1= '#searchWrap > div.page-body > div.item-wrap > div.paging > a:nth-child('
                page_path = page_path1 + str(page) + ')'  
                page_path_element = browser.find_element(By.CSS_SELECTOR,page_path) 
                page_path_element.click()
        
        
                print('page :',page)

            except :
                page += 1
                #page_path_num = page_path_num - 1
                print('page 패스, page : ',page)
   

        browser.quit()
        wb.save(f'리스트_{word}.xlsx')
        print("엑셀저장")
        
        


if __name__ == '__main__':
    os.environ['QT_QPA_PLATFORM_PLUGIN_PATH'] = os.path.join(
    os.path.dirname(sys.executable), 'platforms'
    )
    app = QApplication(sys.argv)
    ex = MyApp()
    sys.exit(app.exec_())