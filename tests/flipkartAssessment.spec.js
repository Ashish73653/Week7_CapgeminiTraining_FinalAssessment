import { test, expect } from "@playwright/test";
import ExcelJS from "exceljs";

test("Assessment", async ({ page, context }) => {
  await page.goto("https://www.flipkart.com/");
  const book = new ExcelJS.Workbook();
  await book.xlsx.readFile("D:/FlipkartAssessment/DDT/data.xlsx");
  const sheet = book.getWorksheet("Sheet1");
  await expect(page).toHaveURL(/flipkart/);
  await expect(page).toHaveTitle(/Online/);
  await page.waitForTimeout(5000);
  await page.keyboard.press("Escape");
  await page
    .locator(
      '(//div[@class="css-g5y9jx r-1awozwy r-1xfd6ze r-1a8msfu r-1777fci r-xyw6el r-usgzl9 r-10ou38a"])[6]',
    )
    .click();

  await page
    .locator(
      "._3n8fna1co._3n8fna10j._3n8fnaod._3n8fna1._3n8fnac7._1i2djtb9._1i2djtk9._1i2djtir._1i2djtja",
    )
    .first()
    .click();

  await page.locator('//div[.="4★ & above"]').first().click();
  await page.locator('//div[.="Price -- Low to High"]').click();

  const [newPage] = await Promise.all([
    context.waitForEvent("page"),
    page.locator('(//div[@class="RGLWAk"])[5]').click(),
  ]);
  await expect(page).toHaveTitle(/Online/);
  await newPage.waitForLoadState();
  await newPage
    .locator('//div[@class="v1zwn21s v1zwn24 _1psv1zeb9 _1psv1ze0"]')
    .first()
    .click();
  await newPage.waitForTimeout(5000);
  let title = await newPage
    .locator('//h1[@class="v1zwn21l v1zwn26 _1psv1zeb9 _1psv1ze0"]')
    .textContent();
  await expect(title).not.toBe("");
  let price = await newPage
    .locator('//div[@class="v1zwn21l v1zwn20 _1psv1zeb9 _1psv1ze0"]')
    .textContent();
  await expect(price).not.toBe("");

  title = title?.trim() || "";
  price = price?.trim() || "";

  sheet.getRow(1).getCell(1).value = title;
  expect(sheet.getRow(1).getCell(1).value).toBe(title);
  sheet.getRow(2).getCell(1).value = price;
  expect(sheet.getRow(2).getCell(1).value).toBe(price);
  await book.xlsx.writeFile("D:/FlipkartAssessment/DDT/data.xlsx");

  console.log(`Title is: ${title}
      & Price is: ${price}`);
  await newPage.locator('(//div[.="Add to cart"])[1]').click();
});
