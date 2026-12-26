import java.io.FileInputStream;
import java.io.IOException;
import java.time.Duration;

import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
//import org.openqa.selenium.firefox.FirefoxDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;
import org.testng.annotations.AfterMethod;
import org.testng.annotations.BeforeMethod;
import org.testng.annotations.Test;
import org.testng.asserts.SoftAssert;

public class Adactin 
{
    private WebDriver driver;

    @BeforeMethod
    public void setup() throws IOException, InterruptedException 
    {
        driver = new ChromeDriver();
		String FilePath = "C:\\Users\\P.AKHIL\\eclipse-workspace\\SeleniumPractice\\TestData.xlsx";
		//String FilePath = System.getProperty("user.dir") + "\\TestData.xlsx";

		FileInputStream fis = new FileInputStream(FilePath);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet = wb.getSheet("Adactin");
		
		String url = sheet.getRow(0).getCell(1).getStringCellValue();
		String usernameid = sheet.getRow(1).getCell(1).getStringCellValue();
		String passwordid = sheet.getRow(2).getCell(1).getStringCellValue();
		String loginid = sheet.getRow(3).getCell(1).getStringCellValue();
		String username = sheet.getRow(4).getCell(1).getStringCellValue();
		//String password = sheet.getRow(5).getCell(1).getStringCellValue();
		
		DataFormatter formatter = new DataFormatter();
		String password = sheet.getRow(5).getCell(1) == null ? "" : formatter.formatCellValue(sheet.getRow(5).getCell(1));
		driver.get(url);
		driver.manage().window().maximize();
	
		driver.findElement(By.id(usernameid)).sendKeys(username);
		driver.findElement(By.id(passwordid)).sendKeys(password);
		driver.findElement(By.id(loginid)).click();
    }

    @Test
    public void gettitle() throws IOException, InterruptedException 
    {
        /*SoftAssert softAssert = new SoftAssert();
        softAssert.assertTrue(!driver.findElements(By.xpath("//*[text()='logout']")).isEmpty(), "Logout button should exist after login.");*/
        driver.findElement(By.xpath("//*[text()='Logout']")).click();
        System.out.println("Title of the page: " + driver.getTitle());
        //softAssert.assertAll();
    }

    @Test
	public void book() throws IOException, InterruptedException 
	{
		String FilePath = "C:\\Users\\P.AKHIL\\eclipse-workspace\\SeleniumPractice\\TestData.xlsx";
		FileInputStream fis = new FileInputStream(FilePath);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet = wb.getSheet("Adactin");

		String locationid = sheet.getRow(6).getCell(1).getStringCellValue();
        //String locationId = sheet.getRow(6).getCell(1).getStringCellValue();
		//Assert.assertTrue(!driver.findElements(By.id(locationId)).isEmpty(), "Login failed: hotel search page was not displayed.");
		String hotels = sheet.getRow(7).getCell(1).getStringCellValue();
		String roomtype = sheet.getRow(8).getCell(1).getStringCellValue();
		String roomnos = sheet.getRow(9).getCell(1).getStringCellValue();
		String checkin = sheet.getRow(10).getCell(1).getStringCellValue();
		String checkout = sheet.getRow(11).getCell(1).getStringCellValue();
		String adultroom = sheet.getRow(12).getCell(1).getStringCellValue();
		String childrenroom = sheet.getRow(13).getCell(1).getStringCellValue();
		String search = sheet.getRow(14).getCell(1).getStringCellValue();
		String selecthotel = sheet.getRow(15).getCell(1).getStringCellValue();
		String continuebtn = sheet.getRow(16).getCell(1).getStringCellValue();

		String firstnameid = sheet.getRow(17).getCell(1).getStringCellValue();
		String lastnameid = sheet.getRow(18).getCell(1).getStringCellValue();
		String addressclass = sheet.getRow(19).getCell(1).getStringCellValue();
		String ccnumid = sheet.getRow(20).getCell(1).getStringCellValue();
		String cctypeid = sheet.getRow(21).getCell(1).getStringCellValue();
		String expmonthid = sheet.getRow(22).getCell(1).getStringCellValue();
		String expyearid = sheet.getRow(23).getCell(1).getStringCellValue();
		String cvvid = sheet.getRow(24).getCell(1).getStringCellValue();
		String booknowid = sheet.getRow(25).getCell(1).getStringCellValue();
		String ordernoid = sheet.getRow(26).getCell(1).getStringCellValue();
		String logoutid = sheet.getRow(27).getCell(1).getStringCellValue();

		String location = sheet.getRow(29).getCell(1).getStringCellValue();
		String hotel = sheet.getRow(30).getCell(1).getStringCellValue();
		int roomtypevalue = (int) sheet.getRow(31).getCell(1).getNumericCellValue();
		String rooms = sheet.getRow(32).getCell(1).getStringCellValue();
		String checkindate = sheet.getRow(33).getCell(2).getStringCellValue();
		String checkoutdate = sheet.getRow(34).getCell(2).getStringCellValue();
		String adults = sheet.getRow(35).getCell(1).getStringCellValue();
		String children = sheet.getRow(36).getCell(1).getStringCellValue();

		String firstname = sheet.getRow(37).getCell(1).getStringCellValue();
		String lastname = sheet.getRow(38).getCell(1).getStringCellValue();
		String address = sheet.getRow(39).getCell(1).getStringCellValue();
		String ccnumber = String.valueOf((long) sheet.getRow(40).getCell(1).getNumericCellValue());
		String cardtype = sheet.getRow(41).getCell(1).getStringCellValue();
		String expmonth = sheet.getRow(42).getCell(1).getStringCellValue();
		String expyear = String.valueOf((int) sheet.getRow(43).getCell(1).getNumericCellValue());
		String cvv = String.valueOf((int) sheet.getRow(44).getCell(1).getNumericCellValue());
		
		WebElement el = driver.findElement(By.id(locationid));
		Select location1 = new Select(el);
		location1.selectByValue(location);
		
		WebElement el1 = driver.findElement(By.cssSelector(hotels));
		Select hotelname = new Select(el1);
		hotelname.selectByValue(hotel);
		
		WebElement el2 = driver.findElement(By.xpath(roomtype));
		Select room = new Select(el2);
		room.selectByIndex(roomtypevalue);
		
		WebElement el3 = driver.findElement(By.cssSelector(roomnos));
		Select roomno = new Select(el3);
		roomno.selectByVisibleText(rooms);
		
		driver.findElement(By.cssSelector(checkin)).clear();
		driver.findElement(By.cssSelector(checkin)).sendKeys(checkindate);
		
		driver.findElement(By.cssSelector(checkout)).clear();
		driver.findElement(By.cssSelector(checkout)).sendKeys(checkoutdate);
		
		WebElement el4 = driver.findElement(By.cssSelector(adultroom));
		Select adultno = new Select(el4);
		adultno.selectByVisibleText(adults);
		
		WebElement el5 = driver.findElement(By.xpath(childrenroom));
		Select childrenno = new Select(el5);
		childrenno.selectByVisibleText(children);
		
		driver.findElement(By.xpath(search)).click();
		driver.findElement(By.xpath(selecthotel)).click();
		driver.findElement(By.xpath(continuebtn)).click();
		
		driver.findElement(By.id(firstnameid)).sendKeys(firstname);
		driver.findElement(By.id(lastnameid)).sendKeys(lastname);
		driver.findElement(By.className(addressclass)).sendKeys(address);
		driver.findElement(By.id(ccnumid)).sendKeys(ccnumber);
		driver.findElement(By.id(cctypeid)).sendKeys(cardtype);
		driver.findElement(By.id(expmonthid)).sendKeys(expmonth);
		driver.findElement(By.id(expyearid)).sendKeys(expyear);
		driver.findElement(By.id(cvvid)).sendKeys(cvv);
		
		driver.findElement(By.id(booknowid)).click();
		//Thread.sleep(8000);
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
		WebElement order = wait.until(
			    ExpectedConditions.visibilityOfElementLocated(By.id(ordernoid))
			);
		String ordernumber = order.getAttribute("value");
		System.out.println("Order Number: " + ordernumber);
		driver.findElement(By.id(logoutid)).click();
	}

    @AfterMethod
    public void teardown()
    {
	        driver.quit();
		//wb.close();
	}
}
