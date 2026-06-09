
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.*;
import java.net.HttpURLConnection;
import java.net.URL;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.util.*;

/**
 * 接口自动化测试脚本
 * - 读取 Excel 用例
 * - 发送 HTTP 请求
 * - 断言状态码和响应体内容
 * - 结果输出到控制台
 */
public class InterfaceTest {

    // ---------- 用例数据模型 ----------
    static class TestCase {
        String id;
        String method;
        String url;
        Map<String, String> headers;
        String paramsOrBody;
        int expectedStatusCode;
        String expectedContains;
    }

    // ---------- 读取 Excel ----------
    private static List<TestCase> readTestCases(String excelPath) throws IOException {
        List<TestCase> list = new ArrayList<>();
        try (InputStream is = new FileInputStream(excelPath);
             Workbook wb = new XSSFWorkbook(is)) {   // 支持 .xlsx
            Sheet sheet = wb.getSheetAt(0);
            Row headerRow = sheet.getRow(0);
            // 获取列号
            int colId = -1, colMethod = -1, colUrl = -1, colHeaders = -1,
                    colParams = -1, colExpStatus = -1, colExpContains = -1;
            for (Cell cell : headerRow) {
                String val = cell.getStringCellValue();
                switch (val) {
                    case "caseId": colId = cell.getColumnIndex(); break;
                    case "method": colMethod = cell.getColumnIndex(); break;
                    case "url": colUrl = cell.getColumnIndex(); break;
                    case "headers": colHeaders = cell.getColumnIndex(); break;
                    case "paramsOrBody": colParams = cell.getColumnIndex(); break;
                    case "expectedStatusCode": colExpStatus = cell.getColumnIndex(); break;
                    case "expectedContains": colExpContains = cell.getColumnIndex(); break;
                }
            }
            // 逐行读取用例
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;
                TestCase tc = new TestCase();
                tc.id = getCellString(row, colId);
                tc.method = getCellString(row, colMethod).toUpperCase();
                tc.url = getCellString(row, colUrl);
                tc.headers = parseHeaders(getCellString(row, colHeaders));
                tc.paramsOrBody = getCellString(row, colParams);
                String statusStr = getCellString(row, colExpStatus);
                tc.expectedStatusCode = statusStr.isEmpty() ? -1 : Integer.parseInt(statusStr);
                tc.expectedContains = getCellString(row, colExpContains);
                list.add(tc);
            }
        }
        return list;
    }

    // 获取单元格字符串（兼容各种类型）
    private static String getCellString(Row row, int colIdx) {
        if (colIdx < 0) return "";
        Cell cell = row.getCell(colIdx, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
        if (cell == null) return "";
        switch (cell.getCellType()) {
            case STRING: return cell.getStringCellValue();
            case NUMERIC: return String.valueOf((long) cell.getNumericCellValue());
            case BOOLEAN: return String.valueOf(cell.getBooleanCellValue());
            default: return "";
        }
    }

    // 解析请求头字符串：格式 "Key: Value; Key2: Value2"
    private static Map<String, String> parseHeaders(String headerStr) {
        Map<String, String> headers = new HashMap<>();
        if (headerStr == null || headerStr.trim().isEmpty()) {
            // 默认加一个 Content-Type（可被覆盖）
            headers.put("Content-Type", "application/json");
            return headers;
        }
        String[] parts = headerStr.split(";");
        for (String part : parts) {
            part = part.trim();
            if (part.isEmpty()) continue;
            int colon = part.indexOf(':');
            if (colon > 0) {
                String key = part.substring(0, colon).trim();
                String val = part.substring(colon + 1).trim();
                headers.put(key, val);
            }
        }
        // 如果没有显式指定 Content-Type，给一个默认值
        if (!headers.containsKey("Content-Type")) {
            headers.put("Content-Type", "application/json");
        }
        return headers;
    }

    // ---------- 发送 HTTP 请求 ----------
    private static class HttpResponse {
        int statusCode;
        String body;
        HttpResponse(int code, String body) {
            this.statusCode = code;
            this.body = body;
        }
    }

    private static HttpResponse sendRequest(TestCase tc) throws IOException {
        String finalUrl = tc.url;
        // GET 请求：参数拼接到 URL 后面
        if ("GET".equals(tc.method) && tc.paramsOrBody != null && !tc.paramsOrBody.isEmpty()) {
            String separator = finalUrl.contains("?") ? "&" : "?";
            finalUrl = finalUrl + separator + tc.paramsOrBody;
        }

        URL urlObj = new URL(finalUrl);
        HttpURLConnection conn = (HttpURLConnection) urlObj.openConnection();
        conn.setRequestMethod(tc.method);
        conn.setConnectTimeout(5000);
        conn.setReadTimeout(5000);

        // 设置请求头
        for (Map.Entry<String, String> entry : tc.headers.entrySet()) {
            conn.setRequestProperty(entry.getKey(), entry.getValue());
        }

        // 非 GET 方法且有请求体：写入 Body
        if (!"GET".equals(tc.method) && tc.paramsOrBody != null && !tc.paramsOrBody.isEmpty()) {
            conn.setDoOutput(true);
            try (OutputStream os = conn.getOutputStream()) {
                os.write(tc.paramsOrBody.getBytes(StandardCharsets.UTF_8));
                os.flush();
            }
        }

        int code = conn.getResponseCode();
        // 读取响应体（无论成功或失败都尝试读取）
        InputStream is = (code >= 200 && code < 300) ? conn.getInputStream() : conn.getErrorStream();
        if (is == null) {
            is = new ByteArrayInputStream(new byte[0]);
        }
        StringBuilder sb = new StringBuilder();
        try (BufferedReader br = new BufferedReader(new InputStreamReader(is, StandardCharsets.UTF_8))) {
            String line;
            while ((line = br.readLine()) != null) {
                sb.append(line);
            }
        }
        conn.disconnect();
        return new HttpResponse(code, sb.toString());
    }

    // ---------- 断言 ----------
    private static boolean assertStatusCode(int actual, int expected, TestCase tc) {
        if (actual != expected) {
            System.err.printf("[失败] %s : 状态码不符，期望=%d, 实际=%d%n", tc.id, expected, actual);
            return false;
        }
        return true;
    }

    private static boolean assertBodyContains(String actualBody, String expected, TestCase tc) {
        if (expected == null || expected.isEmpty()) return true;
        if (!actualBody.contains(expected)) {
            System.err.printf("[失败] %s : 响应体不包含期望内容 '%s'%n实际响应: %s%n", tc.id, expected, actualBody);
            return false;
        }
        return true;
    }

    public static void main(String[] args) {
        String excelPath = "接口用例.xls";
        List<TestCase> testCases;
        try {
            testCases = readTestCases(excelPath);
        } catch (IOException e) {
            System.err.println("读取 Excel 文件失败: " + e.getMessage());
            return;
        }

        if (testCases.isEmpty()) {
            System.out.println("未读取到任何用例，请检查 Excel 内容。");
            return;
        }

        System.out.println("========== 接口自动化测试开始 ==========");
        int total = testCases.size();
        int passed = 0;

        for (TestCase tc : testCases) {
            System.out.println("\n>>> 执行用例: " + tc.id + " [" + tc.method + "] " + tc.url);
            try {
                HttpResponse resp = sendRequest(tc);
                boolean statusOk = assertStatusCode(resp.statusCode, tc.expectedStatusCode, tc);
                boolean bodyOk = assertBodyContains(resp.body, tc.expectedContains, tc);
                if (statusOk && bodyOk) {
                    System.out.println("[✓] 通过: " + tc.id);
                    passed++;
                } else {
                    System.err.println("[✗] 失败: " + tc.id);
                }
            } catch (Exception e) {
                System.err.println("[异常] " + tc.id + " : " + e.getMessage());
                e.printStackTrace();
            }
        }

        System.out.println("\n========== 测试完成 ==========");
        System.out.printf("总计: %d, 通过: %d, 失败: %d%n", total, passed, total - passed);
    }
}