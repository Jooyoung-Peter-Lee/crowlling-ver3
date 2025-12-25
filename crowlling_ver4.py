from selenium import webdriver
from webdriver_manager.chrome import ChromeDriverManager
from seleniumbase import Driver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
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
        ws = wb.create_sheet('호스팅주소리스트')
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
        browser = Driver(browser="chrome")
        browser.get('https://mhmall.co.kr/')
        browser.implicitly_wait(8)  # 로딩이 완료될 때까지 8초간 대기
      #time.sleep(10)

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
    
        
            while a < 7: #17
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
            
                    
                        try :
                            browser.implicitly_wait(10)
                
                            Title_image= browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.multiImgArea.swiper-container > ul > div > div > li.list.swiper-slide.slick-slide.slick-current.slick-active > span > img')
                            sum_image1= browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.multiImgInfoArea.slickInit.slick-initialized.slick-slider > div > div > li:nth-child(2) > span > img')
                            sum_image2= browser.find_element(By.CSS_SELECTOR, '#productDetail > div.page-body > div.thumb-info > div > div.multiImgInfoArea.slickInit.slick-initialized.slick-slider > div > div > li:nth-child(3) > span > img')
                            #print("1")

                            browser.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                            time.sleep(2)

                            #Pre_detail=browser.find_element(By.ID, 'productDetail')
                            #print("2")

                            Details=browser.find_elements(By.XPATH,'//div[2]//div[5]//div[3]//img')
                            #Details=browser.find_elements(By.XPATH,"//img[@id='productDetail']")
                            #print("3")/html/body/div[1]/div[4]/div/div[2]/div/div[2]/div[5]/div[3]/img[4]
                
                            Title_image_url = Title_image.get_attribute('src')
                            sum_image1_url = sum_image1.get_attribute('src')
                            sume_image2_url = sum_image2.get_attribute('src')
            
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
                            
                            

                                

                    
                    
                        except : 
                            name1= "오류"
                            Title_image_url = "오류"
                            Detail_image_url = "오류"
                            sum_image1_url = "오류"
                            sume_image2_url = "오류"
                            print("url오류")

                        

                                        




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
                                    if dt_tag.text.strip() == '제조국' or dt_tag.text.strip() == '제조국 또는 원산지':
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
                        wb.save('리스트.xlsx')
                        i += 1
        

                        browser.back()
                    except : 
                        i += 1   
                           


                a += 1

                print('a :',a)
    
            try :
                page += 1
                
                if page ==3 :
                    page+=1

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
        wb.save('리스트.xlsx')
        print("엑셀저장")
        
        


if __name__ == '__main__':
    os.environ['QT_QPA_PLATFORM_PLUGIN_PATH'] = os.path.join(
    os.path.dirname(sys.executable), 'platforms'
    )
    app = QApplication(sys.argv)
    ex = MyApp()
    sys.exit(app.exec_())