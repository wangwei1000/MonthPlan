/**
 * 月度计划
 * 1.读取timeTable.xls
 *     col:Account Group & Account
 *          RSO Submission 、
 */
public class Main {
    public static void main(String[] args) {
        // 创建output excel文件夹
        Controller.createOutputFolder();
        Controller.dealMonthPlan(args);
    }
}