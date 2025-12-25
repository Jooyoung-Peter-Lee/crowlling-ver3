from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import time
import os
import urllib.request
import pandas as pd

class MHMallCrawler:
    def __init__(self):
        self.driver = None
        self.wait = None
        self.setup_browser()

    def setup_browser(self):
        options = webdriver.ChromeOptions()
        options.add_argument('--start-maximized')
        self.driver = webdriver.Chrome(options=options)
        self.wait = WebDriverWait(self.driver, 10)

    def getDatafromBrowser(self, search_keyword, page_count):
        try:
            self.driver.get('https://mhmall.co.kr/')
            time.sleep(2)

            # 검색어 입력
            search_box = self.driver.find_element(By.CSS_SELECTOR, '#header > div > div.headerTopArea > div > div.searchArea > div.search > form > fieldset > input')
            search_box.send_keys(search_keyword)
            search_box.send_keys(Keys.RETURN)
            time.sleep(2)

            # 데이터 저장을 위한 리스트
            product_names = []
            product_codes = []
            original_prices = []
            main_images = []
            add_images1 = []
            add_images2 = []
            detail_images = []

            # 페이지별 크롤링
            for page in range(int(page_count)):
                if page > 0:
                    self.driver.execute_script(f"movePage({page + 1})")
                    time.sleep(2)

                # 상품 목록 가져오기
                products = self.driver.find_elements(By.CSS_SELECTOR, '#contents > div > div > div.prdList > ul > li')
                
                for product in products:
                    # 상품 클릭
                    product.find_element(By.CSS_SELECTOR, 'div.thumbnail').click()
                    time.sleep(2)

                    # 새 탭으로 전환
                    self.driver.switch_to.window(self.driver.window_handles[-1])
                    time.sleep(2)

                    # 데이터 수집
                    name = self.driver.find_element(By.CSS_SELECTOR, '#contents > div > div > div.detailArea > div.infoArea > h2').text
                    code = self.driver.find_element(By.CSS_SELECTOR, '#contents > div > div > div.detailArea > div.infoArea > div.xans-element-.xans-product.xans-product-detaildesign > table > tbody > tr:nth-child(2) > td > span').text
                    price = self.driver.find_element(By.CSS_SELECTOR, '#contents > div > div > div.detailArea > div.infoArea > div.xans-element-.xans-product.xans-product-detaildesign > table > tbody > tr:nth-child(3) > td > span').text

                    # 이미지 URL 수집
                    main_img = self.driver.find_element(By.CSS_SELECTOR, '#contents > div > div > div.detailArea > div.xans-element-.xans-product.xans-product-image > div.keyImg > div > img').get_attribute('src')
                    
                    try:
                        add_img1 = self.driver.find_element(By.CSS_SELECTOR, '#contents > div > div > div.detailArea > div.xans-element-.xans-product.xans-product-image > div.listImg > ul > li:nth-child(2) > img').get_attribute('src')
                    except:
                        add_img1 = ""
                        
                    try:
                        add_img2 = self.driver.find_element(By.CSS_SELECTOR, '#contents > div > div > div.detailArea > div.xans-element-.xans-product.xans-product-image > div.listImg > ul > li:nth-child(3) > img').get_attribute('src')
                    except:
                        add_img2 = ""

                    # 상세 이미지 수집
                    detail_imgs = []
                    detail_elements = self.driver.find_elements(By.CSS_SELECTOR, '#prdDetail > div > p > img')
                    for img in detail_elements:
                        detail_imgs.append(img.get_attribute('src'))

                    # 데이터 저장
                    product_names.append(name)
                    product_codes.append(code)
                    original_prices.append(price)
                    main_images.append(main_img)
                    add_images1.append(add_img1)
                    add_images2.append(add_img2)
                    detail_images.append(detail_imgs)

                    # 이미지 다운로드
                    self.download_images(name, code, main_img, add_img1, add_img2, detail_imgs)

                    # 탭 닫고 원래 탭으로 복귀
                    self.driver.close()
                    self.driver.switch_to.window(self.driver.window_handles[0])
                    time.sleep(1)

            # 엑셀 파일 저장
            self.save_to_excel(product_names, product_codes, original_prices, 
                             main_images, add_images1, add_images2, detail_images)

            return True

        except Exception as e:
            print(f"에러 발생: {str(e)}")
            return False

    def download_images(self, name, code, main_img, add_img1, add_img2, detail_imgs):
        base_path = f"C:/검색리스트/{code}_{name}"
        os.makedirs(base_path, exist_ok=True)

        # 메인 이미지 저장
        if main_img:
            urllib.request.urlretrieve(main_img, f"{base_path}/main.jpg")

        # 추가 이미지 저장
        if add_img1:
            urllib.request.urlretrieve(add_img1, f"{base_path}/add1.jpg")
        if add_img2:
            urllib.request.urlretrieve(add_img2, f"{base_path}/add2.jpg")

        # 상세 이미지 저장
        for idx, img_url in enumerate(detail_imgs):
            urllib.request.urlretrieve(img_url, f"{base_path}/detail_{idx+1}.jpg")

    def save_to_excel(self, names, codes, prices, main_imgs, add_imgs1, add_imgs2, detail_imgs):
        df = pd.DataFrame({
            '상품명': names,
            '상품코드': codes,
            '정상가': prices,
            '대표이미지': main_imgs,
            '추가이미지1': add_imgs1,
            '추가이미지2': add_imgs2,
            '상세이미지': detail_imgs
        })
        df.to_excel('리스트.xlsx', index=False)

    def close(self):
        if self.driver:
            self.driver.quit()