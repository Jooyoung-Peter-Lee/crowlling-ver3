from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import os
import urllib.request
import pandas as pd
from mhmall_crawler import MHMallCrawler

class MyApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.crawler = MHMallCrawler()
        self.initUI()

    def startCrawling(self):
        search_keyword = self.search_input.text()
        page_count = self.page_input.text()

        if not search_keyword or not page_count:
            QMessageBox.warning(self, '경고', '검색어와 페이지 수를 입력하세요.')
            return

        try:
            result = self.crawler.getDatafromBrowser(search_keyword, page_count)
            if result:
                QMessageBox.information(self, '알림', '크롤링이 완료되었습니다.')
            else:
                QMessageBox.warning(self, '경고', '크롤링 중 오류가 발생했습니다.')
        except Exception as e:
            QMessageBox.warning(self, '경고', f'오류 발생: {str(e)}')

    def closeEvent(self, event):
        self.crawler.close()
        event.accept() 