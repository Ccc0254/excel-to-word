package org.example.service;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.springframework.stereotype.Service;

import java.io.*;
import java.math.BigInteger;
import java.text.DecimalFormat;
import java.util.*;

@Service
public class ExcelToWordService {

    // Excel 列索引 (0-based)
    private static final int COL_STATION    = 0;  // 厂站
    private static final int COL_VOLTAGE    = 1;  // 电压等级
    private static final int COL_POINT_NAME = 2;  // 测点名称
    private static final int COL_MAX_VALUE  = 3;  // 最大值
    private static final int COL_LOAD_RATIO = 5;  // 载容比
    private static final int COL_MAX_TIME   = 6;  // 最大值出现时间
    private static final int COL_REGION     = 13; // 地区

    // Excel 数据起始行 (0-based)，跳过表头行；如需从第3行开始读取，改为 2
    private static final int DATA_START_ROW = 2;

    static class TransformerData {
        int seq;
        String region;
        String voltageLevel;
        String deviceName;
        double maxValue;
        double loadRatio;
        String maxTime;
        boolean highlightRed;
    }

    // ========== 本地测试入口（保持不变）==========
    public static void main(String[] args) throws Exception {
        String inputPath  = args.length >= 1 ? args[0] : "C:/Users/HUAWEI/Desktop/2025-07-15主变负荷报表下载 (1).xls";
        String outputPath = args.length >= 2 ? args[1] : "C:/Users/HUAWEI/Desktop/主变负荷报表.docx";

        ExcelToWordService service = new ExcelToWordService();
        List<TransformerData> list = service.readExcel(new FileInputStream(inputPath));
        service.sortData(list);
        try (FileOutputStream fos = new FileOutputStream(outputPath)) {
            service.generateWord(list, fos);
        }
        System.out.println("Word文档生成完成: " + outputPath);
    }

    // ========== Web 调用入口（新增）==========
    public ByteArrayOutputStream convert(InputStream excelInput) throws Exception {
        List<TransformerData> list = readExcel(excelInput);
        sortData(list);
        return generateWord(list);
    }

    List<TransformerData> readExcel(InputStream input) throws Exception {
        List<TransformerData> list = new ArrayList<>();
        try (Workbook wb = new HSSFWorkbook(input)) {
            Sheet sheet = wb.getSheetAt(0);
            FormulaEvaluator ev = wb.getCreationHelper().createFormulaEvaluator();

            for (int i = DATA_START_ROW; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;

                String station   = getStr(row, COL_STATION, ev);
                String voltage   = getStr(row, COL_VOLTAGE, ev);
                String pointName = getStr(row, COL_POINT_NAME, ev);
                String region    = getStr(row, COL_REGION, ev);
                double maxVal    = getDbl(row, COL_MAX_VALUE, ev);
                double loadRatio = getDbl(row, COL_LOAD_RATIO, ev);
                String maxTime   = getStr(row, COL_MAX_TIME, ev);

                if (station.isEmpty() && voltage.isEmpty()) continue;

                TransformerData td = new TransformerData();
                td.region       = parseRegion(region);
                td.voltageLevel = voltage.trim();
                td.deviceName   = parseDeviceName(station, pointName);
                td.maxValue     = maxVal;
                td.loadRatio    = loadRatio;
                td.maxTime      = maxTime.trim();
                td.highlightRed = isDaytime(maxTime);
                list.add(td);
            }
        }
        return list;
    }

    static String parseRegion(String raw) {
        if (raw == null) return "市区";
        raw = raw.trim();
        if (raw.isEmpty()) return "市区";
        if (raw.equals("邓州市")) return "邓州";
        if (raw.endsWith("县") && raw.length() > 1) return raw.substring(0, raw.length() - 1);
        return "市区";
    }

    static String parseDeviceName(String station, String pointName) {
        String stationPart = station.trim();
        int lastDot = stationPart.lastIndexOf('.');
        if (lastDot >= 0) stationPart = stationPart.substring(lastDot + 1);
        stationPart = stationPart.replace("站", "变");

        String pointPart = extractFromPointName(pointName);
        return stationPart + pointPart;
    }

    static String extractFromPointName(String pointName) {
        if (pointName == null) return "";
        String text = pointName.trim();
        int idx = text.indexOf("主变");
        if (idx < 0) return "";

        int start = Math.max(0, idx - 3);
        int end = Math.min(start + 5, text.length());
        String extracted = text.substring(start, end);

        extracted = extracted.replace("1#", "#1").replace("1＃", "#1");
        extracted = extracted.replace("2#", "#2").replace("2＃", "#2");
        extracted = extracted.replace("3#", "#3").replace("3＃", "#3");
        extracted = extracted.replace("-", "");
        return extracted;
    }

    static boolean isDaytime(String timeStr) {
        if (timeStr == null || timeStr.isEmpty()) return false;
        try {
            int hour = Integer.parseInt(timeStr.trim().split(":")[0]);
            return hour >= 8 && hour < 20;
        } catch (Exception e) { return false; }
    }

    void sortData(List<TransformerData> list) {
        list.sort((a, b) -> {
            int va = extractVoltageNum(a.voltageLevel);
            int vb = extractVoltageNum(b.voltageLevel);
            if (va != vb) return Integer.compare(vb, va);
            return Double.compare(b.loadRatio, a.loadRatio);
        });
    }

    static int extractVoltageNum(String voltage) {
        if (voltage == null) return 0;
        try {
            return Integer.parseInt(voltage.replaceAll("[^0-9]", ""));
        } catch (NumberFormatException e) { return 0; }
    }

    // ===================== Word 生成（兼容Web）=====================
    ByteArrayOutputStream generateWord(List<TransformerData> dataList) throws Exception {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        generateWord(dataList, out);
        return out;
    }

    // 原方法保留，改为接受 OutputStream
    void generateWord(List<TransformerData> dataList, OutputStream outputStream) throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            setPageSize(doc);

            // 第1行：标题
            XWPFParagraph titlePara = doc.createParagraph();
            titlePara.setAlignment(ParagraphAlignment.CENTER);
            titlePara.setSpacingAfter(200);
            XWPFRun titleRun = titlePara.createRun();
            titleRun.setFontFamily("黑体");
            titleRun.setFontSize(14);
            titleRun.setBold(true);
            titleRun.setText("附表1：全区35千伏及以上主变重过载情况");

            // 第2行：空行（间隔）
            XWPFParagraph emptyPara = doc.createParagraph();
            emptyPara.setSpacingAfter(100);

            // 第3行开始：表格
            XWPFTable table = doc.createTable(dataList.size() + 1, 7);
            table.setWidth("100%");
            setTableBorders(table);

            // 列宽配置
            int[] colWidths = {800, 1200, 1200, 2000, 1200, 1200, 1200};
            for (int c = 0; c < 7; c++) {
                setColumnWidth(table, c, colWidths[c]);
            }

            // 表头
            String[] headers = {"序号", "区域", "电压等级", "设备名称", "最大值(MW)", "负载率", "最大值出现时间"};
            XWPFTableRow headerRow = table.getRow(0);
            headerRow.setHeight(500);
            for (int c = 0; c < 7; c++) {
                XWPFTableCell cell = headerRow.getCell(c);
                setCellStyle(cell, headers[c], true, true, "000000", "FFFFFF");
            }

            // 数据行
            DecimalFormat maxFmt = new DecimalFormat("0.000");
            DecimalFormat ratFmt = new DecimalFormat("0.00");

            for (int i = 0; i < dataList.size(); i++) {
                TransformerData td = dataList.get(i);
                td.seq = i + 1;
                XWPFTableRow row = table.getRow(i + 1);
                row.setHeight(400);

                setCellStyle(row.getCell(0), String.valueOf(td.seq), false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
                setCellStyle(row.getCell(1), td.region, false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
                setCellStyle(row.getCell(2), td.voltageLevel, false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
                setCellStyle(row.getCell(3), td.deviceName, false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
                setCellStyle(row.getCell(4), maxFmt.format(td.maxValue), false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
                setCellStyle(row.getCell(5), ratFmt.format(td.loadRatio * 100) + "%", false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
                setCellStyle(row.getCell(6), td.maxTime, false, true,
                        td.highlightRed ? "FF0000" : "000000", "FFFFFF");
            }

            // 汇总文字
            generateSummary(doc, dataList);

            doc.write(outputStream);
        }
    }

    static void setTableBorders(XWPFTable table) {
        CTTblPr tblPr = table.getCTTbl().getTblPr();
        if (tblPr == null) tblPr = table.getCTTbl().addNewTblPr();

        CTTblBorders borders = tblPr.isSetTblBorders() ? tblPr.getTblBorders() : tblPr.addNewTblBorders();

        // 上边框
        CTBorder top = borders.isSetTop() ? borders.getTop() : borders.addNewTop();
        top.setVal(STBorder.SINGLE);
        top.setSz(BigInteger.valueOf(4));
        top.setColor("000000");

        // 下边框
        CTBorder bottom = borders.isSetBottom() ? borders.getBottom() : borders.addNewBottom();
        bottom.setVal(STBorder.SINGLE);
        bottom.setSz(BigInteger.valueOf(4));
        bottom.setColor("000000");

        // 左边框
        CTBorder left = borders.isSetLeft() ? borders.getLeft() : borders.addNewLeft();
        left.setVal(STBorder.SINGLE);
        left.setSz(BigInteger.valueOf(4));
        left.setColor("000000");

        // 右边框
        CTBorder right = borders.isSetRight() ? borders.getRight() : borders.addNewRight();
        right.setVal(STBorder.SINGLE);
        right.setSz(BigInteger.valueOf(4));
        right.setColor("000000");

        // 内部横线
        CTBorder insideH = borders.isSetInsideH() ? borders.getInsideH() : borders.addNewInsideH();
        insideH.setVal(STBorder.SINGLE);
        insideH.setSz(BigInteger.valueOf(4));
        insideH.setColor("000000");

        // 内部竖线
        CTBorder insideV = borders.isSetInsideV() ? borders.getInsideV() : borders.addNewInsideV();
        insideV.setVal(STBorder.SINGLE);
        insideV.setSz(BigInteger.valueOf(4));
        insideV.setColor("000000");
    }

    static void setColumnWidth(XWPFTable table, int colIndex, int width) {
        for (int r = 0; r < table.getNumberOfRows(); r++) {
            XWPFTableRow row = table.getRow(r);
            if (row != null && colIndex < row.getTableCells().size()) {
                XWPFTableCell cell = row.getCell(colIndex);
                setCellWidth(cell, width);
            }
        }
    }

    static void setCellStyle(XWPFTableCell cell, String text, boolean bold, boolean center,
                             String textColor, String bgColor) {
        // 清空默认段落
        while (cell.getParagraphs().size() > 0) {
            cell.removeParagraph(0);
        }

        XWPFParagraph para = cell.addParagraph();
        para.setAlignment(center ? ParagraphAlignment.CENTER : ParagraphAlignment.LEFT);
        para.setSpacingBefore(0);
        para.setSpacingAfter(0);

        XWPFRun run = para.createRun();
        run.setFontFamily("宋体");
        run.setFontSize(10);
        run.setBold(bold);
        run.setColor(textColor);
        run.setText(text != null ? text : "");

        cell.setVerticalAlignment(XWPFTableCell.XWPFVertAlign.CENTER);

        // 设置单元格背景色
        CTTcPr tcPr = cell.getCTTc().getTcPr();
        if (tcPr == null) tcPr = cell.getCTTc().addNewTcPr();
        CTShd shd = tcPr.isSetShd() ? tcPr.getShd() : tcPr.addNewShd();
        shd.setFill(bgColor);
        shd.setVal(STShd.CLEAR);
    }

    static void setCellWidth(XWPFTableCell cell, int width) {
        CTTcPr tcPr = cell.getCTTc().getTcPr();
        if (tcPr == null) tcPr = cell.getCTTc().addNewTcPr();
        CTTblWidth tw = tcPr.isSetTcW() ? tcPr.getTcW() : tcPr.addNewTcW();
        tw.setW(BigInteger.valueOf(width));
        tw.setType(STTblWidth.DXA);
    }

    static void generateSummary(XWPFDocument doc, List<TransformerData> dataList) {
        Map<String, Integer> heavyMap = new LinkedHashMap<>();
        Set<String> allVoltages = new LinkedHashSet<>();
        for (TransformerData td : dataList) {
            allVoltages.add(td.voltageLevel);
            if (td.loadRatio > 0.8) heavyMap.merge(td.voltageLevel, 1, Integer::sum);
        }

        List<String> sorted = new ArrayList<>(allVoltages);
        sorted.sort((a, b) -> Integer.compare(extractVoltageNum(b), extractVoltageNum(a)));

        StringBuilder sb = new StringBuilder();
        for (String v : sorted) {
            int num = extractVoltageNum(v);
            if (sb.length() > 0) sb.append("，");
            Integer count = heavyMap.get(v);
            if (count != null && count > 0) {
                sb.append(num).append("千伏主变重载").append(count).append("台");
            } else {
                sb.append(num).append("千伏主变无重载");
            }
        }
        sb.append("。");

        XWPFParagraph para = doc.createParagraph();
        para.setAlignment(ParagraphAlignment.LEFT);
        para.setSpacingBefore(200);
        XWPFRun run = para.createRun();
        run.setFontFamily("宋体");
        run.setFontSize(12);
        run.setText(sb.toString());
    }

    // ===================== Excel 辅助方法 =====================
    static String getStr(Row row, int col, FormulaEvaluator ev) {
        Cell cell = row.getCell(col);
        if (cell == null) return "";
        try {
            CellType type = cell.getCellType();
            if (type == CellType.FORMULA) type = ev.evaluateFormulaCell(cell);
            switch (type) {
                case STRING:  return cell.getStringCellValue().trim();
                case NUMERIC: return String.valueOf(cell.getNumericCellValue());
                case BOOLEAN: return String.valueOf(cell.getBooleanCellValue());
                default:      return "";
            }
        } catch (Exception e) { return ""; }
    }

    static double getDbl(Row row, int col, FormulaEvaluator ev) {
        Cell cell = row.getCell(col);
        if (cell == null) return 0;
        try {
            CellType type = cell.getCellType();
            if (type == CellType.FORMULA) type = ev.evaluateFormulaCell(cell);
            if (type == CellType.NUMERIC) return cell.getNumericCellValue();
            if (type == CellType.STRING)  return Double.parseDouble(cell.getStringCellValue().trim());
        } catch (Exception e) { }
        return 0;
    }

    static void setPageSize(XWPFDocument doc) {
        CTDocument1 document = doc.getDocument();
        CTBody body = document.getBody();
        if (!body.isSetSectPr()) body.addNewSectPr();
        CTSectPr sectPr = body.getSectPr();
        CTPageSz pageSz = sectPr.isSetPgSz() ? sectPr.getPgSz() : sectPr.addNewPgSz();
        pageSz.setW(BigInteger.valueOf(16840));
        pageSz.setH(BigInteger.valueOf(11900));
        pageSz.setOrient(STPageOrientation.LANDSCAPE);
    }
}
