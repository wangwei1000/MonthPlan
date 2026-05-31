import com.spire.xls.Workbook;
import com.spire.xls.Worksheet;

import java.awt.*;
import java.io.File;
import java.util.ArrayList;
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


}
