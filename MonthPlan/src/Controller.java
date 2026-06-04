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
    public static void dealMonthPlan(String[] args) {
        File timetableFile = ExcelUtils.getFile(strInputFolder,Const.FileName.TIME_TABLE);
        Workbook timetableWorkbook = ExcelUtils.getWorkBookByFile(timetableFile);
        // 第一个sheet
        Worksheet timetableSheet = timetableWorkbook.getWorksheets().get(0);

        File actualCreateFile = ExcelUtils.getFile(strInputFolder,Const.FileName.ACTUAL_CREATE);
        Workbook actualCreateWorkbook = ExcelUtils.getWorkBookByFile(actualCreateFile);
        // 第一个sheet
        Worksheet actualCreateSheet = actualCreateWorkbook.getWorksheets().get(0);
        TimeTableEntity timeTableEntity = getTimeTableEntity(timetableSheet);
        ActualCreateEntity actualCreateEntity = null;
        ActualCreateEntity mlFolderEntity = null;
        ActualCreateEntity proposalEntity = null;
        if(args == null){
            System.out.println("缺少参数！");
            return;
        }
        if(args[0].equalsIgnoreCase("1")){
            actualCreateEntity = getActualCreateEntity(actualCreateSheet,timeTableEntity);
        }else if(args[0].equalsIgnoreCase("2")){
            mlFolderEntity = getMLFolderEntity();
        } else if (args[0].equalsIgnoreCase("3")) {
            proposalEntity = getProposalFolderEntity();
        }

        System.out.println("开始抽取数据");
        generateOutputExcel(timeTableEntity,actualCreateEntity,mlFolderEntity,proposalEntity,args);
    }

    public static ActualCreateEntity getProposalFolderEntity(){
        ActualCreateEntity entity = new ActualCreateEntity();
        File mlFolder = new File(strInputFolder+ File.separator+Const.FileName.PROPOSAL);
        Map<String,Integer> ftwQtyMap = new HashMap<>();
        Map<String,Integer> appQtyMap = new HashMap<>();
        Map<String,Integer> eqpQtyMap = new HashMap<>();
        for (File file : mlFolder.listFiles()) {
            // 文件头为.的不参与执行
            if (!ExcelUtils.isFileNameVaild(file.getName())) {
                continue;
            }
            // 打开文件
            Workbook workbook = ExcelUtils.getWorkBookByFile(file);
            Worksheet sheet = workbook.getWorksheets().get(0);
            int row = 2;
            // 两种取法
            int peCol = ExcelUtils.getColumnIndexByHeader(sheet, Const.COL_DIVDESC);
            if(peCol < 0){
                peCol = ExcelUtils.getColumnIndexByHeader(sheet, Const.COL_PE);
            }
            String subChannel = "";
            if(file.getName().contains(Const.POUSHENG)){
                subChannel = Const.POUSHENG;
            }else if(file.getName().contains(Const.RPOC)){
                subChannel = Const.RPOC;
            }else if(file.getName().contains(Const.GOODBABY)){
                subChannel = Const.GOODBABY;
            }else if(file.getName().contains(Const.HADDAD)){
                subChannel = Const.HADDAD;
            }else if(file.getName().contains(Const.TOPSPORTS)){
                subChannel = Const.TOPSPORTS;
            }
            int qtyCol = ExcelUtils.getColumnIndexByHeader(sheet, Const.COL_RTV_QTY);
            int ftwQty = 0;
            int appQty = 0;
            int eqpQty = 0;
            while (true) {
                // 鞋服配
                String buCell = sheet.getCellRange(row, peCol).getDisplayedText();
                String strQty = sheet.getCellRange(row, qtyCol).getDisplayedText();
                int iQty = ExcelUtils.toInt(strQty);
                if (ExcelUtils.isNull(buCell)) {
                    break;
                }
                if (buCell.contains(Const.FOOTWEAR) || buCell.equalsIgnoreCase(Const.FTW)) {
                    if(ftwQtyMap.containsKey(subChannel)){
                        iQty += ftwQtyMap.get(subChannel);
                    }
                    ftwQtyMap.put(subChannel,iQty);
                } else if (buCell.contains(Const.APPAREL) || buCell.equalsIgnoreCase(Const.APP)) {
                    if(appQtyMap.containsKey(subChannel)){
                        iQty += appQtyMap.get(subChannel);
                    }
                    appQtyMap.put(subChannel,iQty);
                } else if (buCell.contains(Const.EQUIPMENT) || buCell.equalsIgnoreCase(Const.EQP)) {
                    if(eqpQtyMap.containsKey(subChannel)){
                        iQty += eqpQtyMap.get(subChannel);
                    }
                    eqpQtyMap.put(subChannel,iQty);
                }
                row++;
            }
        }
        entity.ftwQtyMap = ftwQtyMap;
        entity.appQtyMap = appQtyMap;
        entity.eqpQtyMap = eqpQtyMap;
        return entity;
    }

    public static ActualCreateEntity getMLFolderEntity(){
        ActualCreateEntity entity = new ActualCreateEntity();
        File mlFolder = new File(strInputFolder+ File.separator+Const.FileName.ML);
        for (File file : mlFolder.listFiles()) {
            // 文件头为.的不参与执行
            if(!ExcelUtils.isFileNameVaild(file.getName())){
                continue;
            }
            // 打开文件
            Workbook workbook = ExcelUtils.getWorkBookByFile(file);
            Worksheet sheet = workbook.getWorksheets().get(0);
            int row = 2;
            int buCol = ExcelUtils.getColumnIndexByHeader(sheet,Const.COL_BU);
            int qtyCol = ExcelUtils.getColumnIndexByHeader(sheet,Const.COL_QTY);
            int ftwQty = 0;
            int appQty = 0;
            int eqpQty = 0;
            while (true){
                // 鞋服配
                String buCell = sheet.getCellRange(row,buCol).getDisplayedText();
                String strQty = sheet.getCellRange(row,qtyCol).getDisplayedText();
                int iQty = ExcelUtils.toInt(strQty);
                if(ExcelUtils.isNull(buCell)){
                    break;
                }
                if(buCell.contains(Const.FOOTWEAR)){
                    ftwQty += iQty;
                }else if(buCell.contains(Const.APPAREL)){
                    appQty += iQty;
                }else if(buCell.contains(Const.EQUIPMENT)){
                    eqpQty += iQty;
                }
                row++;
            }
            // pousheng
            if(file.getName().startsWith(Const.FileName.PS)){
                putAccountQty(entity.ftwQtyMap,Const.POUSHENG,ftwQty);
                putAccountQty(entity.appQtyMap,Const.POUSHENG,appQty);
                putAccountQty(entity.eqpQtyMap,Const.POUSHENG,eqpQty);
            }else if(file.getName().startsWith(Const.FileName.RPOC)){
                putAccountQty(entity.ftwQtyMap,Const.RPOC,ftwQty);
                putAccountQty(entity.appQtyMap,Const.RPOC,appQty);
                putAccountQty(entity.eqpQtyMap,Const.RPOC,eqpQty);
            }else if(file.getName().startsWith(Const.FileName.YA)){
                putAccountQty(entity.ftwQtyMap,Const.YA,ftwQty);
                putAccountQty(entity.appQtyMap,Const.YA,appQty);
                putAccountQty(entity.eqpQtyMap,Const.YA,eqpQty);
            }else if(file.getName().startsWith(Const.FileName.TPS)){
                putAccountQty(entity.ftwQtyMap,Const.TOPSPORTS,ftwQty);
                putAccountQty(entity.appQtyMap,Const.TOPSPORTS,appQty);
                putAccountQty(entity.eqpQtyMap,Const.TOPSPORTS,eqpQty);
            }
        }
        return entity;
    }

    /**
     * 累加的map
     */
    private static void putAccountQty(Map<String,Integer> map,String account,int qty){
        if(map.containsKey(account)){
            qty += map.getOrDefault(account,0);
        }
        map.put(account,qty);
    }

    public static ActualCreateEntity getActualCreateEntity(Worksheet sheet
            ,TimeTableEntity timeTableEntity){
        int divisionCol = ExcelUtils.getColumnIndexByHeader(sheet,"DIVISION");
        int subChannelCol = ExcelUtils.getColumnIndexByHeader(sheet,"SUB_CHANNEL");
        int qtyCol = ExcelUtils.getColumnIndexByHeader(sheet,"CNFRMDQTY");
        ActualCreateEntity actualCreateEntity = new ActualCreateEntity();
        int row = 2;
        Map<String,Integer> ftwQtyMap = new HashMap<>();
        Map<String,Integer> appQtyMap = new HashMap<>();
        Map<String,Integer> eqpQtyMap = new HashMap<>();
        while (true){
            String subChannel = sheet.getCellRange(row,subChannelCol).getDisplayedText();
            // 鞋服配
            String division = sheet.getCellRange(row,divisionCol).getDisplayedText();
            String strCell = sheet.getCellRange(row,qtyCol).getDisplayedText();
            int iQty = ExcelUtils.toInt(strCell);
            if(ExcelUtils.isNull(subChannel)){
                break;
            }
            if(Const.FTW.equalsIgnoreCase(division)){
                if(ftwQtyMap.containsKey(subChannel)){
                    iQty += ftwQtyMap.get(subChannel);
                }
                ftwQtyMap.put(subChannel,iQty);
            }else if(Const.APP.equalsIgnoreCase(division)){
                if(appQtyMap.containsKey(subChannel)){
                    iQty += appQtyMap.get(subChannel);
                }
                appQtyMap.put(subChannel,iQty);
            }else if(Const.EQP.equalsIgnoreCase(division)){
                if(eqpQtyMap.containsKey(subChannel)){
                    iQty += eqpQtyMap.get(subChannel);
                }
                eqpQtyMap.put(subChannel,iQty);
            }
            row++;
        }
        actualCreateEntity.ftwQtyMap = ftwQtyMap;
        actualCreateEntity.appQtyMap = appQtyMap;
        actualCreateEntity.eqpQtyMap = eqpQtyMap;
        return actualCreateEntity;
    }

    public static TimeTableEntity getTimeTableEntity(Worksheet sheet){
        // create
        int createCol = ExcelUtils.getColumnIndexByHeader(sheet,"RSO Submission");
        int receiveCol = ExcelUtils.getColumnIndexByHeader(sheet,"Receiving Complete");
        int tiiCol = ExcelUtils.getColumnIndexByHeader(sheet,"Billing");
        int accountCol = ExcelUtils.getColumnIndexByHeader(sheet,"Account");
        int accountGroupCol = ExcelUtils.getColumnIndexByHeader(sheet,"Account Group");

        TimeTableEntity timeTableEntity = new TimeTableEntity();
        int col[] = new int[]{createCol,receiveCol,tiiCol};
        for(int i=0;i<col.length;i++){
            int row = 2;
            while (true){
                // Topsports、rpoc、ya、pousheng
                String strAccountGroup = sheet.getCellRange(row,accountGroupCol).getDisplayedText();
                // 子account
                String strAccount = sheet.getCellRange(row,accountCol).getDisplayedText();
                if(ExcelUtils.isNull(strAccount)){
                    break;
                }
                String strMonth = sheet.getCellRange(row,col[i]).getDisplayedText();
                if(Const.TOPSPORTS.equalsIgnoreCase(strAccountGroup)){
                    timeTableEntity.getFlowArray()[i].topSport.put(strAccount,ExcelUtils.getMonthValue(strMonth));
                }else if (Const.RPOC.equalsIgnoreCase(strAccountGroup)) {
                    timeTableEntity.getFlowArray()[i].rpoc.put(strAccount,ExcelUtils.getMonthValue(strMonth));
                }else if (Const.YA.equalsIgnoreCase(strAccountGroup)) {
                    timeTableEntity.getFlowArray()[i].ya.put(strAccount,ExcelUtils.getMonthValue(strMonth));
                }else if (Const.POUSHENG.equalsIgnoreCase(strAccountGroup)) {
                    timeTableEntity.getFlowArray()[i].pousheng.put(strAccount,ExcelUtils.getMonthValue(strMonth));
                }
                row++;
            }
        }
        return timeTableEntity;
    }

    public static void generateOutputExcel(TimeTableEntity timeTableEntity,ActualCreateEntity actualCreateEntity
        ,ActualCreateEntity mlFolderEntity,ActualCreateEntity proposalEntity,String[] args) {
        System.out.println("generateExcel");
        // 新建excel
        Workbook excel = new Workbook();
        excel.saveToFile(strOutputFolder+File.separator+"NSP return monthly plan-"
                +ExcelUtils.getTodayDate()+"-"+args[0]+".xlsm");
        if(actualCreateEntity != null){
            addSheetsByName(excel,timeTableEntity,actualCreateEntity,mlFolderEntity,proposalEntity,Const.SHEET_NDF);
        }
        if(mlFolderEntity != null){
            addSheetsByName(excel,timeTableEntity,actualCreateEntity,mlFolderEntity,proposalEntity,Const.SHEET_ML);
        }
        if(proposalEntity != null){
            addSheetsByName(excel,timeTableEntity,actualCreateEntity,mlFolderEntity,proposalEntity,Const.SHEET_PROPOSAL);
        }
        // 删除默认的sheet页
        String[] sheetArr =new String[]{"Sheet1","Sheet2","Sheet3"};
        for(int i=0;i<sheetArr.length;i++){
            excel.getWorksheets().remove(sheetArr[i]);
        }
        excel.save();
        excel.dispose();
    }

    private static void addSheetsByName(Workbook excel, TimeTableEntity timeTableEntity, ActualCreateEntity actualCreateEntity
        ,ActualCreateEntity mlFolderEntity,ActualCreateEntity proposalEntity,String sheetName){
        Worksheet sheet = excel.createEmptySheet(sheetName);
        String[] bomArray = new String[]{Const.FTW,Const.APP,Const.EQP};
        String[] peArray = new String[]{Const.TOPSPORTS,Const.YA,Const.POUSHENG,Const.RPOC};
        Set<Integer> monthSet = new HashSet<>();
        for(int i=0;i<timeTableEntity.getFlowArray().length;i++){
            TimeTableEntity.FlowPoint flowPoint = timeTableEntity.getFlowArray()[i];
            for(int j=0;j<flowPoint.getPeArray().length;j++){
                monthSet.addAll(flowPoint.getPeArray()[j].values());
            }
        }
        if(monthSet.contains(0)){
            monthSet.remove(0);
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
                        if(flowPoint.getPeArray()[peIndex].values().contains(month)){
                            // FTW、APP、EQP
                            // <subChannel,数量>
                            int cellVaule = 0;
                            if(sheetName.equalsIgnoreCase(Const.SHEET_NDF)){
                                Map<String,Integer> subQtyMap = actualCreateEntity.getDivisionArray()[bomIndex];
                                cellVaule = getMonthQtyMap(subQtyMap,flowPoint.getPeArray()[peIndex]).get(month);
                            }else if(sheetName.equalsIgnoreCase(Const.SHEET_ML)){
                                // <YA，数量>
                                Map<String,Integer> accountQtyMap = mlFolderEntity.getDivisionArray()[bomIndex];
                                // 月份列表
                                List<Integer> mList = flowPoint.getPeMonthsListArray()[peIndex];
                                if(mList.contains(month)){
                                    cellVaule = accountQtyMap.get(peArray[peIndex]);
                                }
                            }else if(sheetName.equalsIgnoreCase(Const.SHEET_PROPOSAL)){
                                // <YA，数量>
                                Map<String,Integer> subQtyMap = proposalEntity.getDivisionArray()[bomIndex];
                                // 月份列表
                                cellVaule = getMonthQtyMap(subQtyMap,flowPoint.getPeArray()[peIndex]).get(month);
                                // 月份列表
//                                List<Integer> mList = flowPoint.getPeMonthsListArray()[peIndex];
//                                if(mList.contains(month)){
//                                    cellVaule = accountQtyMap.get(peArray[peIndex]);
//                                }
                            }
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
    }



    public static Map<Integer, Integer> getMonthQtyMap(
            Map<String, Integer> subQtyMap,
            Map<String, Integer> bigBrandMap
    ) {
        Map<Integer, Integer> monthQtyMap = new HashMap<>();

        for (Map.Entry<String, Integer> entry : bigBrandMap.entrySet()) {
            String subChannel = entry.getKey();
            int month = entry.getValue();
            int qty = subQtyMap.getOrDefault(subChannel, 0);

            monthQtyMap.put(month, monthQtyMap.getOrDefault(month, 0) + qty);
        }
        return monthQtyMap;
    }

}
