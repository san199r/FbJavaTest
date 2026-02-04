import io.github.bonigarcia.wdm.WebDriverManager;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.interactions.Actions;
import org.testng.annotations.Test;

import java.io.File;
import java.io.FileOutputStream;
import java.time.Duration;
import java.util.*;

public class FacebookDealMachineScraperBDD {

    WebDriver driver;
    JavascriptExecutor js;
    String mainWindow;
    static final String EXCEL = "facebook_dealmachine_results.xlsx";

    // ---------------- GIVEN ----------------
    public void givenUserLaunchesFacebookFollowersPage() {
        WebDriverManager.chromedriver().setup();

        ChromeOptions options = new ChromeOptions();
        options.addArguments("--disable-notifications", "--start-maximized");

        driver = new ChromeDriver(options);
        js = (JavascriptExecutor) driver;

        driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
        driver.get("https://www.facebook.com/dealmachineapp/followers/");
        mainWindow = driver.getWindowHandle();

        System.out.println("GIVEN Facebook followers page opened");
    }

    // ---------------- WHEN ----------------
    public void whenUserOpensFollowerProfilesAndScrapes() throws Exception {

        for (int scroll = 0; scroll < 5; scroll++) {

            List<WebElement> followers = driver.findElements(By.xpath(
                    "//div[@role='main']//a[@role='link' and .//span[@dir='auto']]"
            ));

            for (WebElement el : followers) {
                String name = el.getText();
                String url = el.getAttribute("href");

                if (name.isEmpty() || url == null) continue;

                openInNewTab(el);
                switchToNewTab();

                // ---- scrape minimal data (extendable) ----
                String email = extractByRegex("[A-Z0-9._%+-]+@[A-Z0-9.-]+\\.[A-Z]{2,}");
                String phone = extractByRegex("(\\+?\\d[\\d\\s().-]{6,}\\d)");

                saveToExcel(Arrays.asList(
                        name, url, "", phone, email, "", "", "", ""
                ));

                driver.close();
                driver.switchTo().window(mainWindow);
            }

            scrollDown();
        }
    }

    // ---------------- THEN ----------------
    public void thenDataShouldBeSavedIntoExcel() {
        System.out.println("THEN Scraping completed. Data saved to Excel.");
        driver.quit();
    }

    // ---------------- TEST ENTRY ----------------
    @Test
    public void runFacebookDealMachineScraperBDD() throws Exception {
        givenUserLaunchesFacebookFollowersPage();
        whenUserOpensFollowerProfilesAndScrapes();
        thenDataShouldBeSavedIntoExcel();
    }

    // ---------------- HELPERS ----------------
    private void openInNewTab(WebElement el) {
        new Actions(driver)
                .keyDown(Keys.CONTROL)
                .click(el)
                .keyUp(Keys.CONTROL)
                .perform();
        sleep(1500);
    }

    private void switchToNewTab() {
        for (String h : driver.getWindowHandles()) {
            driver.switchTo().window(h);
        }
    }

    private void scrollDown() {
        js.executeScript("window.scrollBy(0,1400)");
        sleep(2000);
    }

    private String extractByRegex(String pattern) {
        try {
            String src = driver.getPageSource();
            java.util.regex.Matcher m =
                    java.util.regex.Pattern.compile(pattern, java.util.regex.Pattern.CASE_INSENSITIVE)
                            .matcher(src);
            if (m.find()) return m.group();
        } catch (Exception ignored) {}
        return "";
    }

    private void saveToExcel(List<String> data) throws Exception {
        Workbook wb;
        Sheet sheet;
        File file = new File(EXCEL);

        if (file.exists()) {
            wb = WorkbookFactory.create(file);
            sheet = wb.getSheetAt(0);
        } else {
            wb = new XSSFWorkbook();
            sheet = wb.createSheet("Results");
        }

        Row row = sheet.createRow(sheet.getLastRowNum() + 1);
        for (int i = 0; i < data.size(); i++) {
            row.createCell(i).setCellValue(data.get(i));
        }

        FileOutputStream fos = new FileOutputStream(EXCEL);
        wb.write(fos);
        fos.close();
        wb.close();
    }

    private void sleep(long ms) {
        try { Thread.sleep(ms); } catch (Exception ignored) {}
    }
}
