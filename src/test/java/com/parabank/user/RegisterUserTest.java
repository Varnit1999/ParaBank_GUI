package com.parabank.user;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.util.Properties;
import java.util.Random;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.edge.EdgeDriver;
import org.openqa.selenium.firefox.FirefoxDriver;
import org.testng.annotations.Test;

public class RegisterUserTest {

	@Test
	public void registerUser() throws Exception {
		FileInputStream fis = new FileInputStream("./configAppData/parabank.properties");
		Properties pobj = new Properties();
		pobj.load(fis);
		String url = pobj.getProperty("url");
		String browser = pobj.getProperty("browser");
		System.out.println(url + " : " + browser);

		WebDriver driver = null;

		if (browser.equals("chrome")) {
			driver = new ChromeDriver();
		} else if (browser.equals("firefox")) {
			driver = new FirefoxDriver();
		} else if (browser.equals("edge")) {
			driver = new EdgeDriver();
		} else {
			driver = new ChromeDriver();
		}

		driver.get(url);
		driver.findElement(By.xpath("//a[text()='Register']")).click();
		FileInputStream fis1 = new FileInputStream("./testdata/parabankTestData.xlsx");
		Workbook wb = WorkbookFactory.create(fis1);
		String firstName = wb.getSheet("registration").getRow(1).getCell(0).getStringCellValue();
		String lastName = wb.getSheet("registration").getRow(1).getCell(1).getStringCellValue();
		String address = wb.getSheet("registration").getRow(1).getCell(2).getStringCellValue();
		String city = wb.getSheet("registration").getRow(1).getCell(3).getStringCellValue();
		String state = wb.getSheet("registration").getRow(1).getCell(4).getStringCellValue();
		String zip = wb.getSheet("registration").getRow(1).getCell(5).getStringCellValue();
		String phone = wb.getSheet("registration").getRow(1).getCell(6).getStringCellValue();
		String ssn = wb.getSheet("registration").getRow(1).getCell(7).getStringCellValue();
		String username = wb.getSheet("registration").getRow(1).getCell(8).getStringCellValue()
				+ new Random().nextInt(1000);
		String password = wb.getSheet("registration").getRow(1).getCell(9).getStringCellValue();
		String cnfPwd = wb.getSheet("registration").getRow(1).getCell(10).getStringCellValue();
		driver.findElement(By.xpath("//input[@id='customer.firstName']")).sendKeys(firstName);
		driver.findElement(By.xpath("//input[@id='customer.lastName']")).sendKeys(lastName);
		driver.findElement(By.xpath("//input[@id='customer.address.street']")).sendKeys(address);
		driver.findElement(By.xpath("//input[@id='customer.address.city']")).sendKeys(city);
		driver.findElement(By.xpath("//input[@id='customer.address.state']")).sendKeys(state);
		driver.findElement(By.xpath("//input[@id='customer.address.zipCode']")).sendKeys(zip);
		driver.findElement(By.xpath("//input[@id='customer.phoneNumber']")).sendKeys(phone);
		driver.findElement(By.xpath("//input[@id='customer.ssn']")).sendKeys(ssn);
		driver.findElement(By.xpath("//input[@id='customer.username']")).sendKeys(username);
		driver.findElement(By.xpath("//input[@id='customer.password']")).sendKeys(password);
		driver.findElement(By.xpath("//input[@id='repeatedPassword']")).sendKeys(cnfPwd);
		driver.findElement(By.xpath("//input[@value='Register']")).click();

		String cnfTxt = driver.findElement(By.xpath("//h1[@class='title']")).getText();
		String createdUN = cnfTxt.split(" ")[1];
		System.out.println(createdUN);
		wb.close();
		
		//writing username & password back to excel
		FileInputStream fis2 = new FileInputStream("./parabankTestData.xlsx");
		Workbook wb1 = WorkbookFactory.create(fis2);
		wb1.getSheet("login").getRow(1).createCell(0).setCellValue(createdUN);
//		driver.quit();

	}

}
