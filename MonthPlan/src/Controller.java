import com.spire.xls.Workbook;
import com.spire.xls.Worksheet;

import java.awt.*;
import java.io.File;
import java.util.*;
import java.util.List;

public class Controller {

    // 当前文件夹路径
    static String currentPath = System.getProperty("user.dir");
    static String strInputFolder = currentPath+ File.separator+Const.FileName.INPUT;
    static String strOutputFolder = currentPath+File.separator+Const.FileName.OUTPUT;


    public static void createOutputFolder() {
        File outputFolder = new File(strOutputFolder);
        if(!outputFolder.exists() && !outputFolder.isDirectory()){
            outputFolder.mkdirs();
        }
    }

    /**
     * 处理SBP计划
     */
    public static void dealMonthPlan() {
        File timetableFile = ExcelUtils.getFile(strInputFolder,Const.FileName.TIME_TABLE);
        Workbook timetableWorkbook = ExcelUtils.getWorkBookByFile(timetableFile);
        // 第一个sheet
        Worksheet timetableSheet = timetableWorkbook.getWorksheets().get(0);

        File actualCreateFile = ExcelUtils.getFile(strInputFolder,Const.FileName.ACTUAL_CREATE);
        Workbook actualCreateWorkbook = ExcelUtils.getWorkBookByFile(actualCreateFile);
        // 第一个sheet
        Worksheet actualCreateSheet = actualCreateWorkbook.getWorksheets().get(0);
        TimeTableEntity timeTableEntity = getTimeTableEntity(timetableSheet);
        ActualCreateEntity actualCreateEntity = getActualCreateEntity(actualCreateSheet);
        System.out.println("开始抽取数据");
        generateOutputExcel(timeTableEntity,actualCreateEntity);
    }

    public static ActualCreateEntity getActualCreateEntity(Worksheet sheet){
        int divisionCol = ExcelUtils.getColumnIndexByHeader(sheet,"DIVISION");
        int subChannelCol = ExcelUtils.getColumnIndexByHeader(sheet,"SUB_CHANNEL");
        int qtyCol = ExcelUtils.getColumnIndexByHeader(sheet,"CNFRMDQTY");
        ActualCreateEntity actualCreateEntity = new ActualCreateEntity();
        int row = 2;
        int ftw_pousheng = 0,ftw_rpoc = 0,ftw_ya = 0,ftw_topsports = 0;
        int app_pousheng = 0,app_rpoc = 0,app_ya = 0,app_topsports = 0;
        int eqp_pousheng = 0,eqp_rpoc = 0,eqp_ya = 0,eqp_topsports = 0;
        while (true){
            String subChannel = sheet.getCellRange(row,subChannelCol).getDisplayedText();
            // 鞋服配
            String division = sheet.getCellRange(row,divisionCol).getDisplayedText();
            String strCell = sheet.getCellRange(row,qtyCol).getDisplayedText();
            int iQty = ExcelUtils.toInt(strCell);
            if(ExcelUtils.isNull(subChannel)){
                break;
            }
            if(Const.POUSHENG.equalsIgnoreCase(subChannel)){
                if(Const.FTW.equalsIgnoreCase(division)){
                    ftw_pousheng += iQty;
                }else if(Const.APP.equalsIgnoreCase(division)){
                    app_pousheng += iQty;
                }else if(Const.EQP.equalsIgnoreCase(division)){
                    eqp_pousheng += iQty;
                }
            }else if(Const.TOPSPORTS.equalsIgnoreCase(subChannel)){
                if(Const.FTW.equalsIgnoreCase(division)){
                    ftw_topsports += iQty;
                }else if(Const.APP.equalsIgnoreCase(division)){
                    app_topsports += iQty;
                }else if(Const.EQP.equalsIgnoreCase(division)){
                    eqp_topsports += iQty;
                }
            } else if (Const.KIDS_GB.equalsIgnoreCase(subChannel) || Const.KIDS_OTHERS.equalsIgnoreCase(subChannel)) {
                // YA
                if(Const.FTW.equalsIgnoreCase(division)){
                    ftw_ya += iQty;
                }else if(Const.APP.equalsIgnoreCase(division)){
                    app_ya += iQty;
                }else if(Const.EQP.equalsIgnoreCase(division)){
                    eqp_ya += iQty;
                }
            }else{// RPOC
                if(Const.FTW.equalsIgnoreCase(division)){
                    ftw_rpoc += iQty;
                }else if(Const.APP.equalsIgnoreCase(division)){
                    app_rpoc += iQty;
                }else if(Const.EQP.equalsIgnoreCase(division)){
                    eqp_rpoc += iQty;
                }
            }
            row++;
        }
        actualCreateEntity.ftw.poushengQty = ftw_pousheng;
        actualCreateEntity.ftw.rpocQty = ftw_rpoc;
        actualCreateEntity.ftw.yaQty = ftw_ya;
        actualCreateEntity.ftw.topsportQty = ftw_topsports;
        actualCreateEntity.app.poushengQty = app_pousheng;
        actualCreateEntity.app.rpocQty = app_rpoc;
        actualCreateEntity.app.yaQty = app_ya;
        actualCreateEntity.app.topsportQty = app_topsports;
        actualCreateEntity.eqp.poushengQty = eqp_pousheng;
        actualCreateEntity.eqp.rpocQty = eqp_rpoc;
        actualCreateEntity.eqp.yaQty = eqp_ya;
        actualCreateEntity.eqp.topsportQty = eqp_topsports;
        return actualCreateEntity;
    }

    public static TimeTableEntity getTimeTableEntity(Worksheet sheet){
        // create
        int createCol = ExcelUtils.getColumnIndexByHeader(sheet,"RSO Submission");
        int receiveCol = ExcelUtils.getColumnIndexByHeader(sheet,"Receiving Complete");
        int tiiCol = ExcelUtils.getColumnIndexByHeader(sheet,"Billing");
        int accountCol = ExcelUtils.getColumnIndexByHeader(sheet,"Account");

        TimeTableEntity timeTableEntity = new TimeTableEntity();
        int col[] = new int[]{createCol,receiveCol,tiiCol};
        for(int i=0;i<col.length;i++){
            String topsportsDate = sheet.getCellRange(2,col[i]).getDisplayedText();
            String rpocDate = sheet.getCellRange(3,col[i]).getDisplayedText();
            String yaQdbcDate = sheet.getCellRange(4,col[i]).getDisplayedText();
            String yaGoodbabyDate = sheet.getCellRange(5,col[i]).getDisplayedText();
            String yaHaddadDate = sheet.getCellRange(6,col[i]).getDisplayedText();
            String poushengDate = sheet.getCellRange(7,col[i]).getDisplayedText();
            timeTableEntity.getFlowArray()[i].pousheng.add(ExcelUtils.getMonthValue(poushengDate));
            timeTableEntity.getFlowArray()[i].rpoc.add(ExcelUtils.getMonthValue(rpocDate));
            timeTableEntity.getFlowArray()[i].ya.add(ExcelUtils.getMonthValue(yaQdbcDate));
            timeTableEntity.getFlowArray()[i].ya.add(ExcelUtils.getMonthValue(yaGoodbabyDate));
            timeTableEntity.getFlowArray()[i].ya.add(ExcelUtils.getMonthValue(yaHaddadDate));
            timeTableEntity.getFlowArray()[i].topSport.add(ExcelUtils.getMonthValue(topsportsDate));
        }
        return timeTableEntity;
    }

    public static void generateOutputExcel(TimeTableEntity timeTableEntity,ActualCreateEntity actualCreateEntity) {
        System.out.println("generateExcel");
        // 新建excel
        Workbook excel = new Workbook();
        excel.saveToFile(strOutputFolder+File.separator+"NSP return monthly plan-"+ExcelUtils.getTodayDate()+".xlsm");
        Worksheet sheet = excel.getWorksheets().get(0);
        String[] bomArray = new String[]{Const.FTW,Const.APP,Const.EQP};
        String[] peArray = new String[]{Const.TOPSPORTS,Const.YA,Const.POUSHENG,Const.RPOC};
        Set<Integer> monthSet = new HashSet<>();
        for(int i=0;i<timeTableEntity.getFlowArray().length;i++){
            TimeTableEntity.FlowPoint flowPoint = timeTableEntity.getFlowArray()[i];
            for(int j=0;j<flowPoint.getPeArray().length;j++){
                monthSet.addAll(flowPoint.getPeArray()[j]);
            }
        }
        // 月份已排序的列表
        List<Integer> monthList = new ArrayList<>(monthSet);
        Collections.sort(monthList);

        int row = 1;
        int col;
        // 表头月份
        for(int i = 0;i<monthList.size();i++){
            sheet.setCellValue(row,i+2,monthList.get(i)+"");
        }
        row += 3;

        // create、receive、tii循环
        for(int i=0;i<timeTableEntity.getFlowArray().length;i++){

            // FTW、APP、EQP
            for(int bomIndex=0;bomIndex<bomArray.length;bomIndex++){
                ExcelUtils.setTitleCell(sheet, row, 1, bomArray[bomIndex], Color.GRAY);
                row++;
                // topsports、ya、pousheng、rpoc
                for(int peIndex=0;peIndex<peArray.length;peIndex++){
                    sheet.setCellValue(row, 1, peArray[peIndex]);
                    col = 2;
                    for(int m=0;m<monthList.size();m++){
                        // 设置数量
                        TimeTableEntity.FlowPoint flowPoint = timeTableEntity.getFlowArray()[i];
                        int month = monthList.get(m);
                        if(flowPoint.getPeArray()[peIndex].contains(month)){
                            // 设置最小单元格,四舍五入
                            int cellVaule = actualCreateEntity.getDivisionArray()[bomIndex]
                                    .getDivisionQty()[peIndex];
                            if(cellVaule != 0){// 不显示0
                                sheet.setCellValue(row, col, cellVaule+"");
                            }
                        }
                        col++;
                    }
                    row++;
                }
            }
            ExcelUtils.setTitleCell(sheet, row, 1, Const.TTL, Color.LIGHT_GRAY);
            row += 2;
        }

        // 计算total的行
        int totalRow[] = new int[]{4,9,14,21,26,31,38,43,48};
        for(int rowIndex=0;rowIndex<totalRow.length;rowIndex++){
            row = totalRow[rowIndex];
            for(int j=0;j<monthList.size();j++){
                int total = 0;
                for(int k=0;k<4;k++){
                    String cellValue = sheet.getCellRange(row+k+1,j+2).getDisplayedText();
                    int value = ExcelUtils.toInt(cellValue);
                    total += value;
                }
                if(total != 0){
                    ExcelUtils.setTitleCell(sheet, row, j+2, total+"", Color.GRAY);
                }else{
                    ExcelUtils.setTitleCell(sheet, row, j+2, "", Color.GRAY);
                }
            }
        }
        // 计算TTL的数量
        int ttlRow[] = new int[]{19,36,53};
        for(int rowIndex=0;rowIndex<ttlRow.length;rowIndex++){
            row = ttlRow[rowIndex];
            for(int j=0;j<monthList.size();j++){
                int ftwValue = ExcelUtils.toInt(sheet.getCellRange(row-15,j+2).getDisplayedText());
                int appValue = ExcelUtils.toInt(sheet.getCellRange(row-10,j+2).getDisplayedText());
                int eqpValue = ExcelUtils.toInt(sheet.getCellRange(row-5,j+2).getDisplayedText());
                int total = ftwValue+appValue+eqpValue;
                if(total != 0){
                    ExcelUtils.setTitleCell(sheet, row, j+2, total+"", Color.LIGHT_GRAY);
                }else {
                    ExcelUtils.setTitleCell(sheet, row, j+2, "", Color.LIGHT_GRAY);
                }
            }
        }

        excel.save();
        excel.dispose();
    }

}
