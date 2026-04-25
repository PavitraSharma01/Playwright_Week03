import { test, expect } from '@playwright/test';
import excel from "exceljs"
import { count } from 'node:console';

test("", async({page,context})=>{
  test.slow()
  await page.goto("https://www.flipkart.in")
  await expect(page).toHaveTitle(/Online Shopping Site for Mobiles, Electronics, Furniture, Grocery, Lifestyle, Books & More. Best Offers!/)
  await page.waitForTimeout(5000)
  await page.keyboard.press("Escape")
  await page.locator('(//div[@class="css-g5y9jx"])[25]').click({force: true})
  await page.locator('//img[@src="https://rukminim2.flixcart.com/fk-p-flap/380/540/image/0a4cb0c0d40a1190.jpg?q=90"]').click()
  await page.locator('//div[text()="Price -- Low to High"]').click()
  await page.locator('//div[text()="4★ & above"]').click()

  await expect(page.locator('(//div[@class="RGLWAk"])')).toHaveCount(40)
  let product = await page.locator('(//div[@class="RGLWAk"])[5]')

  const [newPage] = await Promise.all([
    context.waitForEvent('page').catch(() => null),
    product.click()
  ])

  let activePage = newPage || page
  await activePage.waitForLoadState()
  await expect(activePage).toHaveURL(/flipkart/)

  await expect(activePage.locator('h1')).toBeVisible()
  let title = await activePage.locator('//h1[@class="v1zwn21l v1zwn26 _1psv1zeb9 _1psv1ze0"]').innerText()
  await expect(activePage.locator('h1')).toContainText(title)
  await expect(activePage.locator('h1')).toHaveText(title)
  let price = await activePage.locator('//div[@class="v1zwn21l v1zwn20 _1psv1zeb9 _1psv1ze0"]').allInnerTexts()

  let book = new excel.Workbook()
  await book.xlsx.readFile("C:/Users/Admin/OneDrive/Desktop/FlipKartPW/Doc/Price_Title.xlsx")

  let sheet = book.getWorksheet("Sheet1")

  sheet.getRow(1).getCell(1).value=title
  sheet.getRow(2).getCell(1).value=price

  await book.xlsx.writeFile("C:/Users/Admin/OneDrive/Desktop/FlipKartPW/Doc/Price_Title.xlsx")
  await expect(activePage.locator('text=Add to cart')).toContainClass("css-146c3p1 r-dnmrzs r-1udh08x r-1udbk01 r-3s2u2q r-1iln25a")
  await expect(activePage.locator('text=Add to cart')).toBeEnabled()

  await activePage.locator('//div[text()="Add to cart"]').click()
  
})
