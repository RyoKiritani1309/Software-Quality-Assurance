using Microsoft.VisualStudio.TestTools.UnitTesting;
using OpenQA.Selenium;
using OpenQA.Selenium.Chrome;
using OpenQA.Selenium.Support.UI;
using System;
using System.IO;
using NPOI.XSSF.UserModel;
using NPOI.SS.UserModel;

namespace Orange_Test
{
    [TestClass]
    public class PIM_Tests
    {
        private IWebDriver dr;
        private WebDriverWait wait;

        private string excelFilePath = @"D:\The_Real_Homeworks\CLPM_LT\TestCase_Nhom14.xlsx";

        [TestInitialize]
        public void Setup()
        {
            ChromeOptions options = new ChromeOptions();
            options.AddArgument("--lang=en-US");

            dr = new ChromeDriver(options);
            dr.Manage().Window.Maximize();

            dr.Manage().Timeouts().ImplicitWait = TimeSpan.FromSeconds(10);
            wait = new WebDriverWait(dr, TimeSpan.FromSeconds(15));

            dr.Navigate().GoToUrl("http://localhost/orangehrm-5.6/web/index.php/auth/login");

            IWebElement txtUsername = wait.Until(d => d.FindElement(By.Name("username")));
            txtUsername.SendKeys("Admin");

            IWebElement txtPassword = dr.FindElement(By.Name("password"));
            txtPassword.SendKeys("Tan@01693032770");

            dr.FindElement(By.CssSelector("button[type='submit']")).Click();

            wait.Until(d => d.Url.Contains("dashboard") || d.FindElements(By.ClassName("oxd-topbar-header-breadcrumb")).Count > 0);
        }

        [TestCleanup]
        public void TearDown()
        {
            if (dr != null)
            {
                dr.Quit();
            }
        }

        [TestMethod]
        public void PIM_TC_01_AddEmployee()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");

            DataFormatter formatter = new DataFormatter();

            IRow rowH5 = sheet.GetRow(4) ?? sheet.CreateRow(4);
            string firstName = formatter.FormatCellValue(rowH5.GetCell(7));

            IRow rowH6 = sheet.GetRow(5) ?? sheet.CreateRow(5);
            string lastName = formatter.FormatCellValue(rowH6.GetCell(7));

            IRow mainRow = sheet.GetRow(3) ?? sheet.CreateRow(3);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(firstName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(lastName);

            IWebElement btnSave = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text;

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout: Không tìm thấy thông báo";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg, "Lỗi: Kết quả thực tế không khớp với Expected Result trong Excel!");
        }

        [TestMethod]
        public void PIM_TC_02_AddEmployee_WithLogin()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow rowH8 = sheet.GetRow(7) ?? sheet.CreateRow(7);
            string firstName = formatter.FormatCellValue(rowH8.GetCell(7));

            IRow rowH9 = sheet.GetRow(8) ?? sheet.CreateRow(8);
            string lastName = formatter.FormatCellValue(rowH9.GetCell(7));

            IRow rowH11 = sheet.GetRow(10) ?? sheet.CreateRow(10);
            string userName = formatter.FormatCellValue(rowH11.GetCell(7)) + new Random().Next(1000, 9999);

            IRow rowH13 = sheet.GetRow(12) ?? sheet.CreateRow(12);
            string password = formatter.FormatCellValue(rowH13.GetCell(7));

            IRow mainRow = sheet.GetRow(7) ?? sheet.CreateRow(7);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(firstName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(lastName);

            IWebElement toggleLogin = dr.FindElement(By.ClassName("oxd-switch-input"));
            toggleLogin.Click();

            IWebElement txtUsername = wait.Until(d => d.FindElement(By.XPath("//label[text()='Username']/../following-sibling::div//input")));
            txtUsername.SendKeys(userName);

            IWebElement txtPassword = dr.FindElement(By.XPath("//label[text()='Password']/../following-sibling::div//input"));
            txtPassword.SendKeys(password);

            IWebElement txtConfirmPassword = dr.FindElement(By.XPath("//label[text()='Confirm Password']/../following-sibling::div//input"));
            txtConfirmPassword.SendKeys(password);

            IWebElement btnSave = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text;

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_03_AddEmployee_EmptyFirstName()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow rowH16 = sheet.GetRow(15) ?? sheet.CreateRow(15);
            string lastName = formatter.FormatCellValue(rowH16.GetCell(7));

            IRow mainRow = sheet.GetRow(14) ?? sheet.CreateRow(14);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(Keys.Control + "a");
            txtFirstName.SendKeys(Keys.Delete);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(lastName);

            IWebElement btnSave = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoRequiredMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_04_AddEmployee_EmptyLastName()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(17) ?? sheet.CreateRow(17);
            string firstName = formatter.FormatCellValue(mainRow.GetCell(7));
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(firstName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(Keys.Control + "a");
            txtLastName.SendKeys(Keys.Delete);

            IWebElement btnSave = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoRequiredMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_05_AddEmployee_DuplicateID()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow rowH21 = sheet.GetRow(20) ?? sheet.CreateRow(20);
            string firstName = formatter.FormatCellValue(rowH21.GetCell(7));

            IRow rowH22 = sheet.GetRow(21) ?? sheet.CreateRow(21);
            string lastName = formatter.FormatCellValue(rowH22.GetCell(7));

            IRow rowH23 = sheet.GetRow(22) ?? sheet.CreateRow(22);
            string employeeId = formatter.FormatCellValue(rowH23.GetCell(7));

            IRow mainRow = sheet.GetRow(20) ?? sheet.CreateRow(20);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(firstName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(lastName);

            IWebElement txtEmployeeId = dr.FindElement(By.XPath("//label[text()='Employee Id']/../following-sibling::div//input"));
            txtEmployeeId.SendKeys(Keys.Control + "a");
            txtEmployeeId.SendKeys(Keys.Delete);
            txtEmployeeId.SendKeys(employeeId);

            IWebElement btnSave = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_06_SearchEmployee_ByName()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow dataRow = sheet.GetRow(25) ?? sheet.CreateRow(25);
            string searchName = formatter.FormatCellValue(dataRow.GetCell(7));

            IRow mainRow = sheet.GetRow(25) ?? sheet.CreateRow(25);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            IWebElement txtEmpName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employee Name']/../following-sibling::div//input")));
            txtEmpName.SendKeys(searchName);

            IWebElement btnSearch = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSearch.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement firstRow = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-body']//div[@role='row'])[1]")));
                string rowText = firstRow.Text;

                if (rowText.Contains(expectedMsg))
                {
                    actualMsg = expectedMsg;
                    status = "Passed";
                }
                else
                {
                    actualMsg = rowText.Replace("\r\n", " ").Replace("\n", " ");
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoDataFound";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_07_SearchEmployee_ById()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow dataRow = sheet.GetRow(28) ?? sheet.CreateRow(28);
            string searchId = formatter.FormatCellValue(dataRow.GetCell(7));

            IRow mainRow = sheet.GetRow(28) ?? sheet.CreateRow(28);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            IWebElement txtEmpId = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employee Id']/../following-sibling::div/input")));
            txtEmpId.SendKeys(searchId);

            IWebElement btnSearch = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSearch.Click();

            Thread.Sleep(1000);

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement firstRow = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-body']//div[@role='row'])[1]")));
                string rowText = firstRow.Text;

                if (rowText.Contains(expectedMsg))
                {
                    actualMsg = expectedMsg;
                    status = "Passed";
                }
                else
                {
                    actualMsg = rowText.Replace("\r\n", " ").Replace("\n", " ");
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoDataFound";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_08_SearchEmployee_NoResult()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow dataRow = sheet.GetRow(31) ?? sheet.CreateRow(31);
            string searchName = formatter.FormatCellValue(dataRow.GetCell(7));

            IRow mainRow = sheet.GetRow(31) ?? sheet.CreateRow(31);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            IWebElement txtEmpName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employee Name']/../following-sibling::div//input")));
            txtEmpName.SendKeys(searchName);

            IWebElement btnSearch = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSearch.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//span[text()='No Records Found']")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_RecordStillFound";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_09_DeleteEmployee_Single()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(35) ?? sheet.CreateRow(35);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(2000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-trash')]]")));
            btnTrash.Click();

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(@class, 'oxd-button--label-danger')]")));
            btnYesDelete.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_10_DeleteEmployee_Bulk()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(38) ?? sheet.CreateRow(38);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(2000);

            var safeCheckboxes = wait.Until(d => d.FindElements(By.XPath("//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//span[contains(@class, 'oxd-checkbox-input')]")));

            if (safeCheckboxes.Count >= 2)
            {
                safeCheckboxes[0].Click();
                safeCheckboxes[1].Click();
            }
            else if (safeCheckboxes.Count == 1)
            {
                safeCheckboxes[0].Click();
            }

            IWebElement btnDeleteSelected = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Delete Selected')]")));
            btnDeleteSelected.Click();

            Thread.Sleep(1000);

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Yes, Delete')]")));
            btnYesDelete.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_11_DeleteEmployee_Cancel()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(41) ?? sheet.CreateRow(41);

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(2000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-trash')]]")));
            btnTrash.Click();

            Thread.Sleep(1000);

            IWebElement btnNoCancel = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'No, Cancel')]")));
            btnNoCancel.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                wait.Until(d => d.FindElements(By.XPath("//button[contains(., 'Yes, Delete')]")).Count == 0);
                actualMsg = "Popup Closed";
                status = "Passed";
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Popup did not close";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual("Passed", status);
        }

        [TestMethod]
        public void PIM_TC_12_UpdatePersonalDetails()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(44) ?? sheet.CreateRow(44);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string nationality = formatter.FormatCellValue((sheet.GetRow(45) ?? sheet.CreateRow(45)).GetCell(7));
            string dob = formatter.FormatCellValue((sheet.GetRow(46) ?? sheet.CreateRow(46)).GetCell(7));
            string gender = formatter.FormatCellValue((sheet.GetRow(47) ?? sheet.CreateRow(47)).GetCell(7));
            string maritalStatus = formatter.FormatCellValue((sheet.GetRow(48) ?? sheet.CreateRow(48)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement natDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Nationality']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            natDropdown.Click();
            Thread.Sleep(1000);
            IWebElement natOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{nationality}']")));
            natOption.Click();

            IWebElement txtDob = wait.Until(d => d.FindElement(By.XPath("//label[text()='Date of Birth']/../following-sibling::div//input")));
            txtDob.SendKeys(Keys.Control + "a");
            txtDob.SendKeys(Keys.Delete);
            txtDob.SendKeys(dob);

            IWebElement genderRadio = wait.Until(d => d.FindElement(By.XPath($"//label[text()='{gender}']//span")));
            genderRadio.Click();

            IWebElement maritalDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Marital Status']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            maritalDropdown.Click();
            Thread.Sleep(1000);
            IWebElement maritalOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{maritalStatus}']")));
            maritalOption.Click();

            IWebElement btnSave = wait.Until(d => d.FindElement(By.XPath("(//button[@type='submit'])[1]")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_13_UpdateContactDetails()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(50) ?? sheet.CreateRow(50);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string street1 = formatter.FormatCellValue((sheet.GetRow(51) ?? sheet.CreateRow(51)).GetCell(7));
            string city = formatter.FormatCellValue((sheet.GetRow(52) ?? sheet.CreateRow(52)).GetCell(7));
            string mobile = formatter.FormatCellValue((sheet.GetRow(53) ?? sheet.CreateRow(53)).GetCell(7));
            string workEmail = formatter.FormatCellValue((sheet.GetRow(54) ?? sheet.CreateRow(54)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabContact = wait.Until(d => d.FindElement(By.XPath("//a[text()='Contact Details']")));
            tabContact.Click();

            Thread.Sleep(1000);

            IWebElement txtStreet = wait.Until(d => d.FindElement(By.XPath("//label[text()='Street 1']/../following-sibling::div//input")));
            txtStreet.SendKeys(Keys.Control + "a");
            txtStreet.SendKeys(Keys.Delete);
            txtStreet.SendKeys(street1);

            IWebElement txtCity = wait.Until(d => d.FindElement(By.XPath("//label[text()='City']/../following-sibling::div//input")));
            txtCity.SendKeys(Keys.Control + "a");
            txtCity.SendKeys(Keys.Delete);
            txtCity.SendKeys(city);

            IWebElement txtMobile = wait.Until(d => d.FindElement(By.XPath("//label[text()='Mobile']/../following-sibling::div//input")));
            txtMobile.SendKeys(Keys.Control + "a");
            txtMobile.SendKeys(Keys.Delete);
            txtMobile.SendKeys(mobile);

            IWebElement txtEmail = wait.Until(d => d.FindElement(By.XPath("//label[text()='Work Email']/../following-sibling::div//input")));
            txtEmail.SendKeys(Keys.Control + "a");
            txtEmail.SendKeys(Keys.Delete);
            txtEmail.SendKeys(workEmail);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_14_UpdateContactDetails_InvalidEmail()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(56) ?? sheet.CreateRow(56);
            string invalidEmail = formatter.FormatCellValue(mainRow.GetCell(7));
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabContact = wait.Until(d => d.FindElement(By.XPath("//a[text()='Contact Details']")));
            tabContact.Click();

            Thread.Sleep(1000);

            IWebElement txtEmail = wait.Until(d => d.FindElement(By.XPath("//label[text()='Work Email']/../following-sibling::div//input")));
            txtEmail.SendKeys(Keys.Control + "a");
            txtEmail.SendKeys(Keys.Delete);
            txtEmail.SendKeys(invalidEmail);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_15_AddEmergencyContact()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(58) ?? sheet.CreateRow(58);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string name = formatter.FormatCellValue((sheet.GetRow(59) ?? sheet.CreateRow(59)).GetCell(7));
            string relationship = formatter.FormatCellValue((sheet.GetRow(60) ?? sheet.CreateRow(60)).GetCell(7));
            string mobile = formatter.FormatCellValue((sheet.GetRow(61) ?? sheet.CreateRow(61)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabEmergency = wait.Until(d => d.FindElement(By.XPath("//a[text()='Emergency Contacts']")));
            tabEmergency.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Name']/../following-sibling::div//input")));
            txtName.SendKeys(name);

            IWebElement txtRelationship = wait.Until(d => d.FindElement(By.XPath("//label[text()='Relationship']/../following-sibling::div//input")));
            txtRelationship.SendKeys(relationship);

            IWebElement txtMobile = wait.Until(d => d.FindElement(By.XPath("//label[text()='Mobile']/../following-sibling::div//input")));
            txtMobile.SendKeys(mobile);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_16_DeleteEmergencyContact()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(63) ?? sheet.CreateRow(63);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabEmergency = wait.Until(d => d.FindElement(By.XPath("//a[text()='Emergency Contacts']")));
            tabEmergency.Click();

            Thread.Sleep(1000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("(//div[@class='orangehrm-edit-employee-content']//div[@class='oxd-table-card']//button[.//i[contains(@class, 'bi-trash')]])[1]")));
            btnTrash.Click();

            Thread.Sleep(1000);

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Yes, Delete')]")));
            btnYesDelete.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_17_EmergencyContact_EmptyName()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(66) ?? sheet.CreateRow(66);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabEmergency = wait.Until(d => d.FindElement(By.XPath("//a[text()='Emergency Contacts']")));
            tabEmergency.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Name']/../following-sibling::div//input")));
            txtName.SendKeys(Keys.Control + "a");
            txtName.SendKeys(Keys.Delete);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_18_AddDependent()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(69) ?? sheet.CreateRow(69);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string name = formatter.FormatCellValue((sheet.GetRow(70) ?? sheet.CreateRow(70)).GetCell(7));
            string relationship = formatter.FormatCellValue((sheet.GetRow(71) ?? sheet.CreateRow(71)).GetCell(7));
            string dob = formatter.FormatCellValue((sheet.GetRow(72) ?? sheet.CreateRow(72)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabDependents = wait.Until(d => d.FindElement(By.XPath("//a[text()='Dependents']")));
            tabDependents.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Name']/../following-sibling::div//input")));
            txtName.SendKeys(name);

            IWebElement relDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Relationship']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            relDropdown.Click();
            Thread.Sleep(1000);
            IWebElement relOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{relationship}']")));
            relOption.Click();

            IWebElement txtDob = wait.Until(d => d.FindElement(By.XPath("//label[text()='Date of Birth']/../following-sibling::div//input")));
            txtDob.SendKeys(Keys.Control + "a");
            txtDob.SendKeys(Keys.Delete);
            txtDob.SendKeys(dob);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_19_Dependent_EmptyName()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(74) ?? sheet.CreateRow(74);
            string relationship = formatter.FormatCellValue(mainRow.GetCell(7));
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabDependents = wait.Until(d => d.FindElement(By.XPath("//a[text()='Dependents']")));
            tabDependents.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Name']/../following-sibling::div//input")));
            txtName.SendKeys(Keys.Control + "a");
            txtName.SendKeys(Keys.Delete);

            IWebElement relDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Relationship']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            relDropdown.Click();
            Thread.Sleep(1000);
            IWebElement relOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{relationship}']")));
            relOption.Click();

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_20_AddImmigration()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(76) ?? sheet.CreateRow(76);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string docType = formatter.FormatCellValue((sheet.GetRow(77) ?? sheet.CreateRow(77)).GetCell(7));
            string docNumber = formatter.FormatCellValue((sheet.GetRow(78) ?? sheet.CreateRow(78)).GetCell(7));
            string issuedDate = formatter.FormatCellValue((sheet.GetRow(79) ?? sheet.CreateRow(79)).GetCell(7));
            string expiryDate = formatter.FormatCellValue((sheet.GetRow(80) ?? sheet.CreateRow(80)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabImmigration = wait.Until(d => d.FindElement(By.XPath("//a[text()='Immigration']")));
            tabImmigration.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement radioDocType = wait.Until(d => d.FindElement(By.XPath($"//label[contains(., '{docType}')]//span")));
            radioDocType.Click();

            IWebElement txtNumber = wait.Until(d => d.FindElement(By.XPath("//label[text()='Number']/../following-sibling::div//input")));
            txtNumber.SendKeys(docNumber);

            IWebElement txtIssuedDate = wait.Until(d => d.FindElement(By.XPath("//label[text()='Issued Date']/../following-sibling::div//input")));
            txtIssuedDate.SendKeys(Keys.Control + "a");
            txtIssuedDate.SendKeys(Keys.Delete);
            txtIssuedDate.SendKeys(issuedDate);

            IWebElement txtExpiryDate = wait.Until(d => d.FindElement(By.XPath("//label[text()='Expiry Date']/../following-sibling::div//input")));
            txtExpiryDate.SendKeys(Keys.Control + "a");
            txtExpiryDate.SendKeys(Keys.Delete);
            txtExpiryDate.SendKeys(expiryDate);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_21_DeleteDependent()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(82) ?? sheet.CreateRow(82);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabDependents = wait.Until(d => d.FindElement(By.XPath("//a[text()='Dependents']")));
            tabDependents.Click();

            Thread.Sleep(1000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("(//div[@class='orangehrm-edit-employee-content']//div[@class='oxd-table-card']//button[.//i[contains(@class, 'bi-trash')]])[1]")));
            btnTrash.Click();

            Thread.Sleep(1000);

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Yes, Delete')]")));
            btnYesDelete.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_22_UpdateJobDetails()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(86) ?? sheet.CreateRow(86);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string jobTitle = formatter.FormatCellValue((sheet.GetRow(87) ?? sheet.CreateRow(87)).GetCell(7));
            string empStatus = formatter.FormatCellValue((sheet.GetRow(88) ?? sheet.CreateRow(88)).GetCell(7));
            string jobCategory = formatter.FormatCellValue((sheet.GetRow(89) ?? sheet.CreateRow(89)).GetCell(7));
            string joinedDate = formatter.FormatCellValue((sheet.GetRow(90) ?? sheet.CreateRow(90)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabJob = wait.Until(d => d.FindElement(By.XPath("//a[text()='Job']")));
            tabJob.Click();

            Thread.Sleep(1000);

            IWebElement jobTitleDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Job Title']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            jobTitleDropdown.Click();
            Thread.Sleep(1000);
            IWebElement jobTitleOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{jobTitle}']")));
            jobTitleOption.Click();

            IWebElement empStatusDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employment Status']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            empStatusDropdown.Click();
            Thread.Sleep(1000);
            IWebElement empStatusOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{empStatus}']")));
            empStatusOption.Click();

            IWebElement jobCatDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Job Category']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            jobCatDropdown.Click();
            Thread.Sleep(1000);
            IWebElement jobCatOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{jobCategory}']")));
            jobCatOption.Click();

            IWebElement txtJoinedDate = wait.Until(d => d.FindElement(By.XPath("//label[text()='Joined Date']/../following-sibling::div//input")));
            txtJoinedDate.SendKeys(Keys.Control + "a");
            txtJoinedDate.SendKeys(Keys.Delete);
            txtJoinedDate.SendKeys(joinedDate);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_23_AddSalaryComponent()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(92) ?? sheet.CreateRow(92);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string component = formatter.FormatCellValue((sheet.GetRow(93) ?? sheet.CreateRow(93)).GetCell(7));
            string payGrade = formatter.FormatCellValue((sheet.GetRow(94) ?? sheet.CreateRow(94)).GetCell(7));
            string payFrequency = formatter.FormatCellValue((sheet.GetRow(95) ?? sheet.CreateRow(95)).GetCell(7));
            string currency = formatter.FormatCellValue((sheet.GetRow(96) ?? sheet.CreateRow(96)).GetCell(7));
            string amount = formatter.FormatCellValue((sheet.GetRow(97) ?? sheet.CreateRow(97)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabSalary = wait.Until(d => d.FindElement(By.XPath("//a[text()='Salary']")));
            tabSalary.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtComponent = wait.Until(d => d.FindElement(By.XPath("//label[text()='Salary Component']/../following-sibling::div//input")));
            txtComponent.SendKeys(component);

            IWebElement payGradeDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Pay Grade']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            payGradeDropdown.Click();
            Thread.Sleep(1000);
            IWebElement payGradeOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{payGrade}']")));
            payGradeOption.Click();

            IWebElement payFreqDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Pay Frequency']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            payFreqDropdown.Click();
            Thread.Sleep(1000);
            IWebElement payFreqOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{payFrequency}']")));
            payFreqOption.Click();

            IWebElement currencyDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Currency']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            currencyDropdown.Click();
            Thread.Sleep(1000);
            IWebElement currencyOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{currency}']")));
            currencyOption.Click();

            IWebElement txtAmount = wait.Until(d => d.FindElement(By.XPath("//label[text()='Amount']/../following-sibling::div//input")));
            txtAmount.SendKeys(amount);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_24_AddSupervisor()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(99) ?? sheet.CreateRow(99);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string supervisorName = formatter.FormatCellValue((sheet.GetRow(100) ?? sheet.CreateRow(100)).GetCell(7));
            string reportingMethod = formatter.FormatCellValue((sheet.GetRow(101) ?? sheet.CreateRow(101)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement tabReportTo = wait.Until(d => d.FindElement(By.XPath("//a[text()='Report-to']")));
            tabReportTo.Click();

            Thread.Sleep(1000);

            IWebElement btnAddSupervisor = wait.Until(d => d.FindElement(By.XPath("(//div[h6[text()='Assigned Supervisors']]//button[contains(., 'Add')])[1]")));
            btnAddSupervisor.Click();

            Thread.Sleep(1000);

            IWebElement txtName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Name']/../following-sibling::div//input")));
            txtName.SendKeys(supervisorName);

            Thread.Sleep(2000);

            IWebElement autocompleteOption = wait.Until(d => d.FindElement(By.XPath("//div[@role='listbox']//span")));
            autocompleteOption.Click();

            IWebElement reportingDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Reporting Method']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            reportingDropdown.Click();
            Thread.Sleep(1000);
            IWebElement reportingOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{reportingMethod}']")));
            reportingOption.Click();

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_25_DeleteSupervisor()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(103) ?? sheet.CreateRow(103);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(2000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[contains(@class, 'oxd-table-row')][not(.//div[text()='0001'])]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabReportTo = wait.Until(d => d.FindElement(By.XPath("//a[text()='Report-to']")));
            tabReportTo.Click();

            Thread.Sleep(1000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("(//h6[text()='Assigned Supervisors']/following::button[.//i[contains(@class, 'bi-trash')]])[1]")));
            btnTrash.Click();

            Thread.Sleep(1000);

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Yes, Delete')]")));
            btnYesDelete.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_26_AddSalaryEmptyAmount()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(106) ?? sheet.CreateRow(106);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(1000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[@class='oxd-table-card'][not(contains(., '0001')) and not(contains(., 'Tan Nguyen'))]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabSalary = wait.Until(d => d.FindElement(By.XPath("//a[text()='Salary']")));
            tabSalary.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtComponent = wait.Until(d => d.FindElement(By.XPath("//label[text()='Salary Component']/../following-sibling::div//input")));
            txtComponent.SendKeys("Test Component");

            IWebElement txtAmount = wait.Until(d => d.FindElement(By.XPath("//label[text()='Amount']/../following-sibling::div//input")));
            txtAmount.SendKeys(Keys.Control + "a");
            txtAmount.SendKeys(Keys.Delete);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_27_AddWorkExperience()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(109) ?? sheet.CreateRow(109);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string company = formatter.FormatCellValue((sheet.GetRow(110) ?? sheet.CreateRow(110)).GetCell(7));
            string jobTitle = formatter.FormatCellValue((sheet.GetRow(111) ?? sheet.CreateRow(111)).GetCell(7));
            string fromDate = formatter.FormatCellValue((sheet.GetRow(112) ?? sheet.CreateRow(112)).GetCell(7));
            string toDate = formatter.FormatCellValue((sheet.GetRow(113) ?? sheet.CreateRow(113)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(2000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[contains(@class, 'oxd-table-row')][not(.//div[text()='0001'])]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabQualifications = wait.Until(d => d.FindElement(By.XPath("//a[text()='Qualifications']")));
            tabQualifications.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//h6[text()='Work Experience']/following::button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtCompany = wait.Until(d => d.FindElement(By.XPath("//label[text()='Company']/../following-sibling::div//input")));
            txtCompany.SendKeys(company);

            IWebElement txtJobTitle = wait.Until(d => d.FindElement(By.XPath("//label[text()='Job Title']/../following-sibling::div//input")));
            txtJobTitle.SendKeys(jobTitle);

            IWebElement txtFromDate = wait.Until(d => d.FindElement(By.XPath("//label[text()='From']/../following-sibling::div//input")));
            txtFromDate.SendKeys(Keys.Control + "a");
            txtFromDate.SendKeys(Keys.Delete);
            txtFromDate.SendKeys(fromDate);

            IWebElement txtToDate = wait.Until(d => d.FindElement(By.XPath("//label[text()='To']/../following-sibling::div//input")));
            txtToDate.SendKeys(Keys.Control + "a");
            txtToDate.SendKeys(Keys.Delete);
            txtToDate.SendKeys(toDate);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_28_WorkExperience_EmptyCompany()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(115) ?? sheet.CreateRow(115);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();

            Thread.Sleep(2000);

            IWebElement btnEdit = wait.Until(d => d.FindElement(By.XPath("(//div[contains(@class, 'oxd-table-row')][not(.//div[text()='0001'])]//button[.//i[contains(@class, 'bi-pencil')]])[1]")));
            btnEdit.Click();

            Thread.Sleep(1000);

            IWebElement tabQualifications = wait.Until(d => d.FindElement(By.XPath("//a[text()='Qualifications']")));
            tabQualifications.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("(//h6[text()='Work Experience']/following::button[contains(., 'Add')])[1]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtCompany = wait.Until(d => d.FindElement(By.XPath("//label[text()='Company']/../following-sibling::div//input")));
            txtCompany.SendKeys(Keys.Control + "a");
            txtCompany.SendKeys(Keys.Delete);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_29_AddReport_Success()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(118) ?? sheet.CreateRow(118);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            string reportName = formatter.FormatCellValue((sheet.GetRow(119) ?? sheet.CreateRow(119)).GetCell(7));
            string criteria = formatter.FormatCellValue((sheet.GetRow(120) ?? sheet.CreateRow(120)).GetCell(7));
            string hint = formatter.FormatCellValue((sheet.GetRow(122) ?? sheet.CreateRow(122)).GetCell(7));
            string displayGroup = formatter.FormatCellValue((sheet.GetRow(123) ?? sheet.CreateRow(123)).GetCell(7));
            string displayField = formatter.FormatCellValue((sheet.GetRow(124) ?? sheet.CreateRow(124)).GetCell(7));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabReports = wait.Until(d => d.FindElement(By.XPath("//a[text()='Reports']")));
            tabReports.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Add')]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtReportName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Report Name']/../following-sibling::div//input")));
            txtReportName.SendKeys(reportName);

            IWebElement criteriaDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Selection Criteria']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            criteriaDropdown.Click();
            Thread.Sleep(1000);
            IWebElement criteriaOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{criteria}']")));
            criteriaOption.Click();

            IWebElement btnAddCriteria = wait.Until(d => d.FindElement(By.XPath("(//button[.//i[contains(@class, 'bi-plus')]])[1]")));
            btnAddCriteria.Click();

            Thread.Sleep(1000);

            IWebElement txtHint = wait.Until(d => d.FindElement(By.XPath("//input[@placeholder='Type for hints...']")));
            txtHint.SendKeys(hint);

            Thread.Sleep(2000);

            IWebElement hintOption = wait.Until(d => d.FindElement(By.XPath("//div[@role='listbox']//span")));
            hintOption.Click();

            Thread.Sleep(1000);

            IWebElement grpDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Select Display Field Group']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            grpDropdown.Click();
            Thread.Sleep(1000);
            IWebElement grpOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{displayGroup}']")));
            grpOption.Click();

            IWebElement fieldDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Select Display Field']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            fieldDropdown.Click();
            Thread.Sleep(1000);
            IWebElement fieldOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{displayField}']")));
            fieldOption.Click();

            IWebElement btnAddField = wait.Until(d => d.FindElement(By.XPath("(//button[.//i[contains(@class, 'bi-plus')]])[2]")));
            btnAddField.Click();

            Thread.Sleep(1000);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoToastMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_30_AddReport_EmptyName()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(127) ?? sheet.CreateRow(127);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabReports = wait.Until(d => d.FindElement(By.XPath("//a[text()='Reports']")));
            tabReports.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Add')]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtReportName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Report Name']/../following-sibling::div//input")));
            txtReportName.SendKeys(Keys.Control + "a");
            txtReportName.SendKeys(Keys.Delete);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement errorSpan = wait.Until(d => d.FindElement(By.CssSelector(".oxd-input-field-error-message")));
                actualMsg = errorSpan.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorSpan";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_TC_31_AddReport_NoDisplayField()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIM TCs");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(129) ?? sheet.CreateRow(129);
            string expectedMsg = formatter.FormatCellValue(mainRow.GetCell(8));
            string reportName = "Test Report Without Field";

            fsRead.Close();

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabReports = wait.Until(d => d.FindElement(By.XPath("//a[text()='Reports']")));
            tabReports.Click();

            Thread.Sleep(1000);

            IWebElement btnAdd = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Add')]")));
            btnAdd.Click();

            Thread.Sleep(1000);

            IWebElement txtReportName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Report Name']/../following-sibling::div//input")));
            txtReportName.SendKeys(reportName);

            IWebElement btnSave = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSave.Click();

            string actualMsg = "";
            string status = "Failed";

            try
            {
                IWebElement toastMsg = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')] | //span[contains(@class, 'oxd-input-field-error-message')]")));
                actualMsg = toastMsg.Text.Trim();

                if (actualMsg == expectedMsg)
                {
                    status = "Passed";
                }
            }
            catch (WebDriverTimeoutException)
            {
                actualMsg = "Timeout_NoErrorMessage";
            }

            Thread.Sleep(1000);

            var actualCell = mainRow.GetCell(9) ?? mainRow.CreateCell(9);
            actualCell.SetCellValue(actualMsg);

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(status);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual(expectedMsg, actualMsg);
        }

        [TestMethod]
        public void PIM_INT_TC_01_EndToEnd_Lifecycle()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIMIntegration");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(3) ?? sheet.CreateRow(3);

            IRow rowAdd = sheet.GetRow(4) ?? sheet.CreateRow(4);
            string empName = formatter.FormatCellValue(rowAdd.GetCell(7));
            string expAdd = formatter.FormatCellValue(rowAdd.GetCell(8));

            IRow rowNat = sheet.GetRow(6) ?? sheet.CreateRow(6);
            string nationality = formatter.FormatCellValue(rowNat.GetCell(7));
            string expNat = formatter.FormatCellValue(rowNat.GetCell(8));

            IRow rowJob = sheet.GetRow(7) ?? sheet.CreateRow(7);
            string jobTitle = formatter.FormatCellValue(rowJob.GetCell(7));
            string expJob = formatter.FormatCellValue(rowJob.GetCell(8));

            IRow rowSearchDelete = sheet.GetRow(8) ?? sheet.CreateRow(8);
            string searchName = formatter.FormatCellValue(rowSearchDelete.GetCell(7));
            string expDelete = formatter.FormatCellValue(rowSearchDelete.GetCell(8));

            IRow rowVerify = sheet.GetRow(10) ?? sheet.CreateRow(10);
            string verifyName = formatter.FormatCellValue(rowVerify.GetCell(7));
            string expVerify = formatter.FormatCellValue(rowVerify.GetCell(8));

            fsRead.Close();

            string overallStatus = "Passed";

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            Thread.Sleep(1000);

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(empName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(empName);

            IWebElement btnSaveAdd = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSaveAdd.Click();

            string actualAdd = "";
            try { actualAdd = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualAdd = "Timeout_Add"; }

            var cellActAdd = rowAdd.GetCell(9) ?? rowAdd.CreateCell(9);
            cellActAdd.SetCellValue(actualAdd);
            if (actualAdd != expAdd) overallStatus = "Failed";

            try
            {
                wait.Until(d => d.Url.Contains("viewPersonalDetails"));
            }
            catch (WebDriverTimeoutException)
            {
                dr.Navigate().Refresh();
                wait.Until(d => d.Url.Contains("viewPersonalDetails"));
            }

            Thread.Sleep(2000);

            IWebElement natDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Nationality']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            natDropdown.Click();
            Thread.Sleep(1000);
            IWebElement natOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{nationality}']")));
            natOption.Click();

            IWebElement btnSavePersonal = wait.Until(d => d.FindElement(By.XPath("(//button[@type='submit'])[1]")));
            btnSavePersonal.Click();

            string actualNat = "";
            try { actualNat = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualNat = "Timeout_Nat"; }

            var cellActNat = rowNat.GetCell(9) ?? rowNat.CreateCell(9);
            cellActNat.SetCellValue(actualNat);
            if (actualNat != expNat) overallStatus = "Failed";

            Thread.Sleep(2000);

            IWebElement tabJob = wait.Until(d => d.FindElement(By.XPath("//a[text()='Job']")));
            tabJob.Click();
            Thread.Sleep(1000);

            IWebElement jobDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Job Title']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            jobDropdown.Click();
            Thread.Sleep(1000);
            IWebElement jobOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{jobTitle}']")));
            jobOption.Click();

            IWebElement btnSaveJob = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSaveJob.Click();

            string actualJob = "";
            try { actualJob = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualJob = "Timeout_Job"; }

            var cellActJob = rowJob.GetCell(9) ?? rowJob.CreateCell(9);
            cellActJob.SetCellValue(actualJob);
            if (actualJob != expJob) overallStatus = "Failed";

            Thread.Sleep(2000);

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();
            Thread.Sleep(2000);

            IWebElement txtSearchName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employee Name']/../following-sibling::div//input")));
            txtSearchName.SendKeys(searchName);

            IWebElement btnSearch1 = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSearch1.Click();
            Thread.Sleep(2000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("//div[@class='oxd-table-card']//button[.//i[contains(@class, 'bi-trash')]]")));
            btnTrash.Click();
            Thread.Sleep(1000);

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Yes, Delete')]")));
            btnYesDelete.Click();

            string actualDelete = "";
            try { actualDelete = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualDelete = "Timeout_Delete"; }

            var cellActDelete = rowSearchDelete.GetCell(9) ?? rowSearchDelete.CreateCell(9);
            cellActDelete.SetCellValue(actualDelete);
            if (actualDelete != expDelete) overallStatus = "Failed";

            Thread.Sleep(2000);

            IWebElement btnReset = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Reset')]")));
            btnReset.Click();
            Thread.Sleep(1000);

            IWebElement txtSearchVerify = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employee Name']/../following-sibling::div//input")));
            txtSearchVerify.SendKeys(verifyName);

            IWebElement btnSearch2 = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSearch2.Click();
            Thread.Sleep(2000);

            string actualVerify = "";
            try { actualVerify = wait.Until(d => d.FindElement(By.XPath("//span[text()='No Records Found']"))).Text.Trim(); }
            catch { actualVerify = "Timeout_RecordFound"; }

            var cellActVerify = rowVerify.GetCell(9) ?? rowVerify.CreateCell(9);
            cellActVerify.SetCellValue(actualVerify);
            if (actualVerify != expVerify) overallStatus = "Failed";

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(overallStatus);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual("Passed", overallStatus, "Luồng Integration E2E đã bị lỗi ở một trong các bước. Hãy mở file Excel để kiểm tra bước nào (Actual Result != Expected Result)!");
        }

        [TestMethod]
        public void PIM_INT_TC_02_User_Access_Integration()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIMIntegration");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(12) ?? sheet.CreateRow(12);

            IRow rowName = sheet.GetRow(13) ?? sheet.CreateRow(13);
            string empName = formatter.FormatCellValue(rowName.GetCell(7));

            IRow rowUser = sheet.GetRow(15) ?? sheet.CreateRow(15);
            string baseUser = formatter.FormatCellValue(rowUser.GetCell(7));
            string uniqueUser = baseUser + new Random().Next(10000, 99999).ToString();

            IRow rowPass = sheet.GetRow(16) ?? sheet.CreateRow(16);
            string password = formatter.FormatCellValue(rowPass.GetCell(7));
            string expAdd = formatter.FormatCellValue(rowPass.GetCell(8));

            IRow rowDelete = sheet.GetRow(19) ?? sheet.CreateRow(19);
            string searchName = formatter.FormatCellValue(rowDelete.GetCell(7));
            string expDelete = formatter.FormatCellValue(rowDelete.GetCell(8));

            IRow rowInvalid = sheet.GetRow(20) ?? sheet.CreateRow(20);
            string expInvalid = formatter.FormatCellValue(rowInvalid.GetCell(8));

            fsRead.Close();

            string overallStatus = "Passed";

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            Thread.Sleep(1000);

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(empName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(empName);

            IWebElement toggleLogin = dr.FindElement(By.ClassName("oxd-switch-input"));
            toggleLogin.Click();

            IWebElement txtUsername = wait.Until(d => d.FindElement(By.XPath("//label[text()='Username']/../following-sibling::div//input")));
            txtUsername.SendKeys(uniqueUser);

            IWebElement txtPassword = dr.FindElement(By.XPath("//label[text()='Password']/../following-sibling::div//input"));
            txtPassword.SendKeys(password);

            IWebElement txtConfirmPassword = dr.FindElement(By.XPath("//label[text()='Confirm Password']/../following-sibling::div//input"));
            txtConfirmPassword.SendKeys(password);

            IWebElement btnSaveAdd = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSaveAdd.Click();

            string actualAdd = "";
            try { actualAdd = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualAdd = "Timeout_Add"; }

            var cellActAdd = rowPass.GetCell(9) ?? rowPass.CreateCell(9);
            cellActAdd.SetCellValue(actualAdd);
            if (actualAdd != expAdd) overallStatus = "Failed";

            try
            {
                wait.Until(d => d.Url.Contains("viewPersonalDetails"));
            }
            catch (WebDriverTimeoutException)
            {
                dr.Navigate().Refresh();
                wait.Until(d => d.Url.Contains("viewPersonalDetails"));
            }

            Thread.Sleep(2000);

            IWebElement userDropdown = wait.Until(d => d.FindElement(By.ClassName("oxd-userdropdown-tab")));
            userDropdown.Click();

            IWebElement logoutBtn = wait.Until(d => d.FindElement(By.XPath("//a[text()='Logout']")));
            logoutBtn.Click();

            wait.Until(d => d.Url.Contains("login"));
            Thread.Sleep(1000);

            IWebElement loginUsername = wait.Until(d => d.FindElement(By.Name("username")));
            loginUsername.SendKeys(uniqueUser);

            IWebElement loginPassword = dr.FindElement(By.Name("password"));
            loginPassword.SendKeys(password);

            IWebElement btnLogin = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnLogin.Click();

            wait.Until(d => d.Url.Contains("dashboard") || d.FindElements(By.ClassName("oxd-topbar-header-breadcrumb")).Count > 0);
            Thread.Sleep(2000);

            IWebElement userDropdown2 = wait.Until(d => d.FindElement(By.ClassName("oxd-userdropdown-tab")));
            userDropdown2.Click();

            IWebElement logoutBtn2 = wait.Until(d => d.FindElement(By.XPath("//a[text()='Logout']")));
            logoutBtn2.Click();

            wait.Until(d => d.Url.Contains("login"));
            Thread.Sleep(1000);

            IWebElement adminUsername = wait.Until(d => d.FindElement(By.Name("username")));
            adminUsername.SendKeys("Admin");

            IWebElement adminPassword = dr.FindElement(By.Name("password"));
            adminPassword.SendKeys("Tan@01693032770");

            IWebElement btnAdminLogin = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnAdminLogin.Click();

            wait.Until(d => d.Url.Contains("dashboard") || d.FindElements(By.ClassName("oxd-topbar-header-breadcrumb")).Count > 0);

            IWebElement menuPIM2 = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM2.Click();

            IWebElement tabEmployeeList = wait.Until(d => d.FindElement(By.XPath("//a[text()='Employee List']")));
            tabEmployeeList.Click();
            Thread.Sleep(2000);

            IWebElement txtSearchName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Employee Name']/../following-sibling::div//input")));
            txtSearchName.SendKeys(searchName);

            IWebElement btnSearch = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSearch.Click();
            Thread.Sleep(2000);

            IWebElement btnTrash = wait.Until(d => d.FindElement(By.XPath("//div[@class='oxd-table-card']//button[.//i[contains(@class, 'bi-trash')]]")));
            btnTrash.Click();
            Thread.Sleep(1000);

            IWebElement btnYesDelete = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Yes, Delete')]")));
            btnYesDelete.Click();

            string actualDelete = "";
            try { actualDelete = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualDelete = "Timeout_Delete"; }

            var cellActDelete = rowDelete.GetCell(9) ?? rowDelete.CreateCell(9);
            cellActDelete.SetCellValue(actualDelete);
            if (actualDelete != expDelete) overallStatus = "Failed";

            Thread.Sleep(2000);

            IWebElement userDropdown3 = wait.Until(d => d.FindElement(By.ClassName("oxd-userdropdown-tab")));
            userDropdown3.Click();

            IWebElement logoutBtn3 = wait.Until(d => d.FindElement(By.XPath("//a[text()='Logout']")));
            logoutBtn3.Click();

            wait.Until(d => d.Url.Contains("login"));
            Thread.Sleep(1000);

            IWebElement finalUsername = wait.Until(d => d.FindElement(By.Name("username")));
            finalUsername.SendKeys(uniqueUser);

            IWebElement finalPassword = dr.FindElement(By.Name("password"));
            finalPassword.SendKeys(password);

            IWebElement btnFinalLogin = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnFinalLogin.Click();

            string actualInvalid = "";
            try { actualInvalid = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-alert-content-text')]"))).Text.Trim(); }
            catch { actualInvalid = "Timeout_Invalid"; }

            var cellActInvalid = rowInvalid.GetCell(9) ?? rowInvalid.CreateCell(9);
            cellActInvalid.SetCellValue(actualInvalid);
            if (actualInvalid != expInvalid) overallStatus = "Failed";

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(overallStatus);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual("Passed", overallStatus, "Lỗi Integration Login/Logout.");
        }

        [TestMethod]
        public void PIM_INT_TC_03_Data_Aggregation_Updated()
        {
            FileStream fsRead = new FileStream(excelFilePath, FileMode.Open, FileAccess.Read);
            XSSFWorkbook workbook = new XSSFWorkbook(fsRead);
            ISheet sheet = workbook.GetSheet("PIMIntegration");
            DataFormatter formatter = new DataFormatter();

            IRow mainRow = sheet.GetRow(22) ?? sheet.CreateRow(22);

            IRow rowFirst = sheet.GetRow(23) ?? sheet.CreateRow(23);
            string firstName = formatter.FormatCellValue(rowFirst.GetCell(7));

            IRow rowLast = sheet.GetRow(24) ?? sheet.CreateRow(24);
            string lastName = formatter.FormatCellValue(rowLast.GetCell(7));

            IRow rowAddResult = sheet.GetRow(25) ?? sheet.CreateRow(25);
            string expAdd = formatter.FormatCellValue(rowAddResult.GetCell(8));

            IRow rowJob = sheet.GetRow(26) ?? sheet.CreateRow(26);
            string jobTitle = formatter.FormatCellValue(rowJob.GetCell(7));
            string expJob = formatter.FormatCellValue(rowJob.GetCell(8));

            IRow rowRepName = sheet.GetRow(27) ?? sheet.CreateRow(27);
            string reportName = formatter.FormatCellValue(rowRepName.GetCell(7));

            IRow rowCriteria = sheet.GetRow(28) ?? sheet.CreateRow(28);
            string criteria = formatter.FormatCellValue(rowCriteria.GetCell(7));

            IRow rowCriteriaValue = sheet.GetRow(29) ?? sheet.CreateRow(29);
            string criteriaValue = formatter.FormatCellValue(rowCriteriaValue.GetCell(7));

            IRow rowGroup = sheet.GetRow(30) ?? sheet.CreateRow(30);
            string displayGroup = formatter.FormatCellValue(rowGroup.GetCell(7));

            IRow rowField1 = sheet.GetRow(31) ?? sheet.CreateRow(31);
            string fieldName1 = formatter.FormatCellValue(rowField1.GetCell(7));

            IRow rowField2 = sheet.GetRow(32) ?? sheet.CreateRow(32);
            string fieldName2 = formatter.FormatCellValue(rowField2.GetCell(7));

            IRow rowVerify = sheet.GetRow(34) ?? sheet.CreateRow(34);
            string verifyFullExp = formatter.FormatCellValue(rowVerify.GetCell(7));
            string expVerifyStatus = formatter.FormatCellValue(rowVerify.GetCell(8));

            fsRead.Close();

            string overallStatus = "Passed";

            IWebElement menuPIM = wait.Until(d => d.FindElement(By.XPath("//span[text()='PIM']")));
            menuPIM.Click();

            IWebElement tabAddEmployee = wait.Until(d => d.FindElement(By.XPath("//a[text()='Add Employee']")));
            tabAddEmployee.Click();

            Thread.Sleep(1000);

            IWebElement txtFirstName = wait.Until(d => d.FindElement(By.Name("firstName")));
            txtFirstName.SendKeys(firstName);

            IWebElement txtLastName = dr.FindElement(By.Name("lastName"));
            txtLastName.SendKeys(lastName);

            IWebElement btnSaveAdd = dr.FindElement(By.CssSelector("button[type='submit']"));
            btnSaveAdd.Click();

            string actualAdd = "";
            try { actualAdd = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualAdd = "Timeout_Add"; }

            var cellActAdd = rowAddResult.GetCell(9) ?? rowAddResult.CreateCell(9);
            cellActAdd.SetCellValue(actualAdd);
            if (actualAdd != expAdd) overallStatus = "Failed";

            try { wait.Until(d => d.Url.Contains("viewPersonalDetails")); }
            catch { dr.Navigate().Refresh(); wait.Until(d => d.Url.Contains("viewPersonalDetails")); }

            Thread.Sleep(2000);

            IWebElement tabJob = wait.Until(d => d.FindElement(By.XPath("//a[text()='Job']")));
            wait.Until(d => tabJob.Displayed && tabJob.Enabled);
            tabJob.Click();

            Thread.Sleep(1500);

            IWebElement jobDropdown = wait.Until(d => d.FindElement(By.XPath("//label[text()='Job Title']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            jobDropdown.Click();
            Thread.Sleep(1000);
            IWebElement jobOption = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{jobTitle}']")));
            jobOption.Click();

            IWebElement btnSaveJob = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSaveJob.Click();

            string actualJob = "";
            try { actualJob = wait.Until(d => d.FindElement(By.XPath("//p[contains(@class, 'oxd-text--toast-message')]"))).Text.Trim(); }
            catch { actualJob = "Timeout_Job"; }

            var cellActJob = rowJob.GetCell(9) ?? rowJob.CreateCell(9);
            cellActJob.SetCellValue(actualJob);
            if (actualJob != expJob) overallStatus = "Failed";

            Thread.Sleep(2000);

            IWebElement tabReports = wait.Until(d => d.FindElement(By.XPath("//a[text()='Reports']")));
            tabReports.Click();
            Thread.Sleep(1000);

            IWebElement btnAddRep = wait.Until(d => d.FindElement(By.XPath("//button[contains(., 'Add')]")));
            btnAddRep.Click();
            Thread.Sleep(1000);

            IWebElement txtRepName = wait.Until(d => d.FindElement(By.XPath("//label[text()='Report Name']/../following-sibling::div//input")));
            txtRepName.SendKeys(reportName + " " + new Random().Next(100, 999).ToString());

            IWebElement critDrop = wait.Until(d => d.FindElement(By.XPath("//label[text()='Selection Criteria']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            critDrop.Click();
            Thread.Sleep(1000);
            IWebElement critOpt = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{criteria}']")));
            critOpt.Click();

            IWebElement btnAddCrit = wait.Until(d => d.FindElement(By.XPath("(//button[.//i[contains(@class, 'bi-plus')]])[1]")));
            btnAddCrit.Click();
            Thread.Sleep(1000);

            IWebElement valDrop = wait.Until(d => d.FindElement(By.XPath("//label[text()='Job Title']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            valDrop.Click();
            Thread.Sleep(1000);
            IWebElement valOpt = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{criteriaValue}']")));
            valOpt.Click();

            IWebElement grpDrop = wait.Until(d => d.FindElement(By.XPath("//label[text()='Select Display Field Group']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            grpDrop.Click();
            Thread.Sleep(1000);
            IWebElement grpOpt = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{displayGroup}']")));
            grpOpt.Click();

            IWebElement fldDrop = wait.Until(d => d.FindElement(By.XPath("//label[text()='Select Display Field']/../following-sibling::div//div[contains(@class, 'oxd-select-text')]")));
            fldDrop.Click();
            Thread.Sleep(1000);
            IWebElement fldOpt1 = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{fieldName1}']")));
            fldOpt1.Click();

            IWebElement btnAddFld1 = wait.Until(d => d.FindElement(By.XPath("(//button[.//i[contains(@class, 'bi-plus')]])[2]")));
            btnAddFld1.Click();
            Thread.Sleep(1000);

            fldDrop.Click();
            Thread.Sleep(1000);
            IWebElement fldOpt2 = wait.Until(d => d.FindElement(By.XPath($"//div[@role='listbox']//span[text()='{fieldName2}']")));
            fldOpt2.Click();

            IWebElement btnAddFld2 = wait.Until(d => d.FindElement(By.XPath("(//button[.//i[contains(@class, 'bi-plus')]])[2]")));
            btnAddFld2.Click();
            Thread.Sleep(1000);

            IWebElement btnSaveRep = wait.Until(d => d.FindElement(By.CssSelector("button[type='submit']")));
            btnSaveRep.Click();

            Thread.Sleep(3000);

            string actualVerify = "No Data";
            try
            {
                wait.Until(d => d.FindElements(By.XPath("//div[contains(@class, 'rgCell')]")).Count > 0);

                var firstNames = dr.FindElements(By.XPath("//div[contains(@class, 'rgCell') and @data-rgcol='0']"));
                var lastNames = dr.FindElements(By.XPath("//div[contains(@class, 'rgCell') and @data-rgcol='1']"));

                bool isFound = false;
                for (int i = 0; i < firstNames.Count; i++)
                {
                    string fName = firstNames[i].Text.Trim();
                    string lName = (i < lastNames.Count) ? lastNames[i].Text.Trim() : "";
                    string combinedName = fName + " " + lName;

                    if (combinedName.Equals(verifyFullExp, StringComparison.OrdinalIgnoreCase))
                    {
                        isFound = true;
                        break;
                    }
                }

                if (isFound)
                {
                    actualVerify = "Records Found";
                }
            }
            catch { actualVerify = "Timeout_Verification"; }

            var cellActVerify = rowVerify.GetCell(9) ?? rowVerify.CreateCell(9);
            cellActVerify.SetCellValue(actualVerify);
            if (actualVerify != expVerifyStatus) overallStatus = "Failed";

            var resultCell = mainRow.GetCell(11) ?? mainRow.CreateCell(11);
            resultCell.SetCellValue(overallStatus);

            using (FileStream fsWrite = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fsWrite);
            }

            Assert.AreEqual("Passed", overallStatus);
        }
    }
}