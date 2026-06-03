import com.spire.xls.CellRange;
import com.spire.xls.Workbook;
import com.spire.xls.Worksheet;

import java.awt.*;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeFormatterBuilder;
import java.time.format.DateTimeParseException;

public class ExcelUtils {

    /**
     * 字符串是否为空
     *
     * @param str
     * @return
     */
    public static boolean isNull(String str) {
        if (null == str || "".equals(str)
                || "null".equalsIgnoreCase(str)
                || "-".equalsIgnoreCase(str)) {
            return true;
        }
        return false;
    }


    /**
     * 复制单个文件
     *
     * @param oldPath String 原文件路径 如：c:/fqf.txt
     * @param newPath String 复制后路径 如：f:/fqf.txt
     * @return boolean
     */
    public static void copyFile(String oldPath, String newPath) {
        try {
            int bytesum = 0;
            int byteread = 0;
            File oldfile = new File(oldPath);
            if (oldfile.exists()) { //文件存在时
                InputStream inStream = new FileInputStream(oldPath); //读入原文件
                FileOutputStream fs = new FileOutputStream(newPath);
                byte[] buffer = new byte[1444];
                int length;
                while ((byteread = inStream.read(buffer)) != -1) {
                    bytesum += byteread; //字节数 文件大小
                    fs.write(buffer, 0, byteread);
                }
                inStream.close();
            }
        } catch (Exception e) {
            System.out.println("复制单个文件操作出错");
            e.printStackTrace();
        }
    }

    /**
     * 获取文件后缀名
     * @param fileName
     * @return .xlsm
     */
    public static String getSuffixName(String fileName){
        if(ExcelUtils.isNull(fileName)){
            return "";
        }
        int lastIndexOf=fileName.lastIndexOf(".");
        if(lastIndexOf == -1){
            return "";
        }
        return fileName.substring(lastIndexOf);
    }

    /**
     * 是否文件名合要求
     * @param fileName
     * @return
     */
    public static boolean isFileNameVaild(String fileName){
        if(ExcelUtils.isNull(fileName)
                || fileName.startsWith(".")
                || fileName.startsWith("~$")){
            return false;
        }
        return true;
    }

    /**
     * 获取今天日期，格式：yyyyMMdd
     */
    public static String getTodayDate() {
        // 获取当前日期（不含时间）
        LocalDate now = LocalDate.now();
        // 定义格式化器
        DateTimeFormatter formatter = DateTimeFormatter.ofPattern("yyyyMMdd");
        // 格式化并返回
        return now.format(formatter);
    }

    /**
     * 根据表头名称获取列号
     */
    public static int getColumnIndexByHeader(Worksheet workSheet, String headerText) {
        // 类型列索引
        int index = -1;
        int column = 1;
        // 获取titleList和type、account的列索引
        while (true){
            // 获取第一行的title
            String title = workSheet.getCellRange(1,column).getDisplayedText().trim();
            if(ExcelUtils.isNull(title)){
                break;
            }
            // 取得accout和type的列索引
            if(title.equalsIgnoreCase(headerText)){
                index = column;
            }
            column++;
        }
        return index;
    }

    /**
     * 根据表头名称获取列号
     */
    public static int getRowIndexByHeader(Worksheet workSheet, String headerText) {
        // 类型列索引
        int index = -1;
        int row = 1;
        // 获取titleList和type、account的列索引
        while (true){
            // 获取第一行的title
            String title = workSheet.getCellRange(row,1).getDisplayedText();
            if(ExcelUtils.isNull(title)){
                break;
            }
            // 取得accout和type的列索引
            if(title.equalsIgnoreCase(headerText)){
                index = row;
            }
            row++;
        }
        return index;
    }

    /**
     * 判断输入日期是否为【当前时间的上一个自然月】
     * 格式：yyyy/MM/dd
     */
    public static boolean isLastMonth(String dateStr) {
        if(ExcelUtils.isNull(dateStr)){
            return false;
        }
        DateTimeFormatter formatter = DateTimeFormatter.ofPattern("yyyy/M/d");
        // 验证日期格式是否正确
        try {
            LocalDate.parse(dateStr, formatter);
        } catch (DateTimeParseException e) {
            return false;
        }
        // 解析输入日期
        LocalDate inputDate = LocalDate.parse(dateStr, formatter);

        // 当前日期
        LocalDate now = LocalDate.now();

        // 获取 输入日期的年月、当前日期的上一个月的年月
        int inputYear = inputDate.getYear();
        int inputMonth = inputDate.getMonthValue();

        int lastMonthYear = now.minusMonths(1).getYear();
        int lastMonthValue = now.minusMonths(1).getMonthValue();

        // 只要 年份+月份 完全一样，就是上一个自然月
        return inputYear == lastMonthYear && inputMonth == lastMonthValue;
    }

    private static final DateTimeFormatter DATE_FORMATTER =
            new DateTimeFormatterBuilder()
                    .appendOptional(DateTimeFormatter.ofPattern("yyyy/M/d"))   // 2025/4/1
                    .appendOptional(DateTimeFormatter.ofPattern("yyyy-MM-dd")) // 2025-04-01
                    .appendOptional(DateTimeFormatter.ofPattern("yyyy.M.d"))   // 2025.4.1
                    .appendOptional(DateTimeFormatter.ofPattern("yyyyMMdd"))   // 20250401
                    .appendOptional(DateTimeFormatter.ofPattern("M/d/yyyy"))
                    .appendOptional(DateTimeFormatter.ofPattern("MM/dd/yyyy"))
                    .toFormatter();
    /**
     * 获取月份
     * @param dateStr
     * @return
     */
    public static int getMonthValue(String dateStr) {
        if(ExcelUtils.isNull(dateStr)){
            return 0;
        }
        // 验证日期格式是否正确
        try {
            LocalDate.parse(dateStr, DATE_FORMATTER);
        } catch (DateTimeParseException e) {
            return 0;
        }
        // 解析输入日期
        LocalDate inputDate = LocalDate.parse(dateStr, DATE_FORMATTER);
        int month = inputDate.getMonthValue();
        return month;
    }

    public static int toInt(String str) {
        if(isNull(str)){
            return 0;
        }
        str = str.replace(",","");
        if(isNull(str)){
            return 0;
        }
        return (Float.valueOf(str)).intValue();
    }

    public static float str2Float(String str) {
        if(isNull(str)){
            return 0.0f;
        }
        str = str.replace(",","");
        if(isNull(str)){
            return 0.0f;
        }
        return Float.valueOf(str);
    }

    public static File getFile(String strInputFolder,String fileName){
        File inputFolder = new File(strInputFolder);
        for (File f : inputFolder.listFiles()) {
            // 文件头为.的不参与执行
            if(!ExcelUtils.isFileNameVaild(f.getName())){
                continue;
            }
            if(f.getName().toLowerCase().contains(fileName.toLowerCase())){
                return f;
            }
        }
        return null;
    }

    public static Workbook getWorkBookByFile(File file) {
        Workbook wb = new Workbook();
        try {
            wb.loadFromFile(file.getAbsolutePath());
        }catch (Exception e){
            e.printStackTrace();
        }
        return wb;
    }

    // 默认保留 10 位小数（可自行修改）
    private static final int DEFAULT_SCALE = 10;
    private static final RoundingMode DEFAULT_ROUNDING = RoundingMode.HALF_UP;

    /**
     * 百分比字符串转小数（最常用）
     * @param percentStr 带%的字符串，例如 "45%"、"100%"、"0.5%"、"123.45%"
     * @return 小数，例如 0.45、1.0、0.005、1.2345
     */
    public static BigDecimal toDecimal(String percentStr) {
        if (percentStr == null || percentStr.isBlank()) {
            return BigDecimal.ZERO;
        }
        percentStr = percentStr.replace(",","");
        // 去掉百分号
        String numberStr = percentStr.replace("%", "").trim();

        try {
            // 转数字后除以 100
            BigDecimal number = new BigDecimal(numberStr);
            return number.divide(new BigDecimal("100"), DEFAULT_SCALE, DEFAULT_ROUNDING);
        } catch (NumberFormatException e) {
            throw new IllegalArgumentException("不是有效的百分比格式: " + percentStr);
        }
    }

    // ------------------- 便捷方法 -------------------
    public static double toDouble(String percentStr) {
        return toDecimal(percentStr).doubleValue();
    }

    public static float toFloat(String percentStr) {
        return toDecimal(percentStr).floatValue();
    }

    /**
     * 设置标题单元格（带背景色）
     */
    public static CellRange setTitleCell(Worksheet sheet, int row, int col, String text, Color bgColor) {
        sheet.setCellValue(row, col, text+"");
        CellRange range = sheet.getCellRange(row, col);
        range.getStyle().setColor(bgColor);
        range.getStyle().getFont().setColor(Color.BLACK);
        return range;
    }
}
