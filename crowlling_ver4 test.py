from seleniumbase import Driver
from bs4 import BeautifulSoup
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

browser = Driver(browser="chrome")
browser.get('https://mhmall.co.kr/shop/shopdetail.html?branduid=11907566&search=%B9%D9%C0%CF%B7%B9&sort=viewcnt&xcode=007&mcode=001&scode=003&GfDT=bmt9W1k%3D')

# 특정 요소가 로드될 때까지 기다림
WebDriverWait(browser, 10).until(EC.presence_of_element_located((By.CSS_SELECTOR, '.commonInfoBox.delivery_cont')))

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
            if dt_tag.text.strip() == '제조국':
                print(dd_tag.text.strip())  # '중국' 출력

browser.quit()
