import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;

import java.io.*;
import java.util.*;
import java.util.concurrent.TimeUnit;

/**
 * UI自动化测试（用例来源于Excel）
 * 结果输出控制台
 */
public class SimpleUITestFromExcel {

    static class TestStep {
        String caseId;
        String action;
        String target;   // 定位表达式 或 URL
        String data;
        String expected;
    }

    private static By parseLocator(String target) {
        if (target == null || target.isEmpty()) return null;
        String[] parts = target.split("=", 2);
        if (parts.length != 2) throw new RuntimeException("定位表达式格式错误，应为 type=value，例如 id=kw");
        String type = parts[0].toLowerCase();
        String value = parts[1];
        switch (type) {
            case "id": return By.id(value);
            case "name": return By.name(value);
            case "xpath": return By.xpath(value);
            case "css": return By.cssSelector(value);
            case "class": return By.className(value);
            case "link": return By.linkText(value);
            case "partiallink": return By.partialLinkText(value);
            default: throw new RuntimeException("不支持的定位类型: " + type);
        }
    }

    private static List<TestStep> readSteps(String excelPath) throws IOException {
        List<TestStep> steps = new ArrayList<>();
        try (InputStream is = new FileInputStream(excelPath);
             Workbook wb = new XSSFWorkbook(is)) {
            Sheet sheet = wb.getSheetAt(0);
            Row header = sheet.getRow(0);
            Map<String, Integer> colIdx = new HashMap<>();
            for (Cell cell : header) {
                colIdx.put(cell.getStringCellValue(), cell.getColumnIndex());
            }
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;
                TestStep step = new TestStep();
                step.caseId = getCellString(row, colIdx.get("caseId"));
                step.action = getCellString(row, colIdx.get("action")).toLowerCase();
                step.target = getCellString(row, colIdx.get("target"));
                step.data = getCellString(row, colIdx.get("data"));
                step.expected = getCellString(row, colIdx.get("expected"));
                steps.add(step);
            }
        }
        return steps;
    }

    private static String getCellString(Row row, Integer col) {
        if (col == null) return "";
        Cell cell = row.getCell(col, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return "";
        switch (cell.getCellType()) {
            case STRING: return cell.getStringCellValue();
            case NUMERIC: return String.valueOf((long) cell.getNumericCellValue());
            case BOOLEAN: return String.valueOf(cell.getBooleanCellValue());
            default: return "";
        }
    }

    private static boolean executeStep(WebDriver driver, TestStep step) {
        System.out.println("  执行步骤: " + step.action + " [" + step.target + "]");
        try {
            switch (step.action) {
                case "open":
                    driver.get(step.target);
                    break;
                case "click":
                    By locator = parseLocator(step.target);
                    driver.findElement(locator).click();
                    break;
                case "sendkeys":
                    By inputLoc = parseLocator(step.target);
                    WebElement elem = driver.findElement(inputLoc);
                    elem.clear();
                    elem.sendKeys(step.data);
                    break;
                case "asserttitle":
                    String actualTitle = driver.getTitle();
                    if (step.expected == null || step.expected.isEmpty()) {
                        System.err.println("    [断言失败] assertTitle 缺少期望值");
                        return false;
                    }
                    // 改为包含判断，更灵活（用户可自行修改为 equals）
                    if (!actualTitle.contains(step.expected)) {
                        System.err.println("    [断言失败] 标题不包含期望文本，期望包含=" + step.expected + "，实际标题=" + actualTitle);
                        return false;
                    }
                    System.out.println("    [断言通过] 标题包含: " + step.expected);
                    break;
                case "asserttextpresent":
                    if (step.expected == null || step.expected.isEmpty()) {
                        System.err.println("    [断言失败] assertTextPresent 缺少期望文本");
                        return false;
                    }
                    String textToFind = step.expected;
                    boolean found;
                    if (step.target != null && !step.target.isEmpty()) {
                        // 使用 target 定位元素，检查元素文本
                        By elementLoc = parseLocator(step.target);
                        WebElement targetElem = driver.findElement(elementLoc);
                        String elemText = targetElem.getText();
                        found = elemText.contains(textToFind);
                        if (!found) {
                            System.err.println("    [断言失败] 元素文本中未找到期望文本: " + textToFind + "，实际文本=" + elemText);
                        } else {
                            System.out.println("    [断言通过] 元素文本包含: " + textToFind);
                        }
                    } else {
                        // 未指定 target，则检查整个页面源代码
                        String pageSource = driver.getPageSource();
                        found = pageSource.contains(textToFind);
                        if (!found) {
                            System.err.println("    [断言失败] 页面源代码中未找到期望文本: " + textToFind);
                        } else {
                            System.out.println("    [断言通过] 页面源代码包含: " + textToFind);
                        }
                    }
                    return found;
                case "wait":
                    // 等待固定毫秒数，data 存放等待时间（毫秒），例如 "2000"
                    long millis = 2000;
                    if (step.data != null && !step.data.isEmpty()) {
                        millis = Long.parseLong(step.data);
                    }
                    Thread.sleep(millis);
                    break;
                default:
                    System.err.println("    [警告] 未知操作: " + step.action);
            }
            return true;
        } catch (Exception e) {
            System.err.println("    [执行异常] " + e.getMessage());
            return false;
        }
    }

    public static void main(String[] args) {

        System.setProperty("webdriver.chrome.driver", "C:/chromedriver.exe");

        String excelPath = "UI测试用例.xls";
        List<TestStep> allSteps;
        try {
            allSteps = readSteps(excelPath);
        } catch (IOException e) {
            System.err.println("读取Excel失败: " + e.getMessage());
            return;
        }
        if (allSteps.isEmpty()) {
            System.out.println("无测试步骤，请检查Excel文件");
            return;
        }

        Map<String, List<TestStep>> caseMap = new LinkedHashMap<>();
        for (TestStep step : allSteps) {
            caseMap.computeIfAbsent(step.caseId, k -> new ArrayList<>()).add(step);
        }

        WebDriver driver = new ChromeDriver();
        driver.manage().window().maximize();
        driver.manage().timeouts().implicitlyWait(5, TimeUnit.SECONDS);

        int totalCases = caseMap.size();
        int passedCases = 0;

        System.out.println("========== UI自动化测试开始 ==========");
        for (Map.Entry<String, List<TestStep>> entry : caseMap.entrySet()) {
            String caseId = entry.getKey();
            List<TestStep> steps = entry.getValue();
            System.out.println("\n>>> 执行用例: " + caseId);
            boolean casePassed = true;
            for (TestStep step : steps) {
                if (!executeStep(driver, step)) {
                    casePassed = false;
                    // 断言失败不中断，继续执行后续步骤（可根据需要改为 break）
                }
            }
            if (casePassed) {
                System.out.println("[通过] 用例 " + caseId);
                passedCases++;
            } else {
                System.err.println("[失败] 用例 " + caseId);
            }
        }

        driver.quit();
        System.out.println("\n========== 测试完成 ==========");
        System.out.printf("总计用例: %d, 通过: %d, 失败: %d%n", totalCases, passedCases, totalCases - passedCases);
    }
}