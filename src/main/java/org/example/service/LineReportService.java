package org.example.service;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xwpf.usermodel.*;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.springframework.stereotype.Service;

import java.io.*;
import java.math.BigDecimal;
import java.math.BigInteger;
import java.math.RoundingMode;
import java.util.*;

@Service
public class LineReportService {

    // ========== 本地测试入口（保持不变）==========
    public static void main(String[] args) throws Exception {
        String excelPath = "C:\\Users\\HUAWEI\\Desktop\\2025-07-15线路负荷报表下载-all.xls";
        String outputPath = "C:\\Users\\HUAWEI\\Desktop\\测试1.docx";

        LineReportService service = new LineReportService();
        try (FileInputStream fis = new FileInputStream(excelPath);
             FileOutputStream fos = new FileOutputStream(outputPath)) {
            service.generate(fis, fos);
        }
        System.out.println("Word文档已生成: " + outputPath);
    }

    // ========== Web 调用入口（新增）==========
    public ByteArrayOutputStream convert(InputStream excelInput) throws Exception {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        generate(excelInput, out);
        return out;
    }

    public void generate(InputStream excelInput, OutputStream outputStream) throws Exception {
        // 1. 读取Excel数据
        List<LineData> dataList = readExcel(excelInput);
        System.out.println("共读取 " + dataList.size() + " 条线路数据");

        // 按电压等级和负载率排序
        sortDataList(dataList);

        // 2. 生成Word文档
        try (XWPFDocument doc = new XWPFDocument()) {
            // 添加标题
            addTitle(doc);

            // 添加表格
            XWPFTable table = createTable(doc, dataList);

            // 添加空行
            doc.createParagraph();

            // 添加过载描述
            addOverloadDescription(doc, dataList);

            // 保存文档
            doc.write(outputStream);
        }
    }

    /**
     * 排序：先按电压等级（220kV > 110kV > 35kV > 10kV），再按负载率由大到小
     */
    private void sortDataList(List<LineData> dataList) {
        List<String> voltageOrder = Arrays.asList("220kV", "110kV", "35kV", "10kV");
        dataList.sort((a, b) -> {
            int idxA = voltageOrder.indexOf(a.voltage);
            int idxB = voltageOrder.indexOf(b.voltage);
            if (idxA == -1) idxA = 99;
            if (idxB == -1) idxB = 99;
            if (idxA != idxB) return Integer.compare(idxA, idxB);
            // 同电压等级按负载率由大到小
            double rateA = parseLoadRate(a.loadRate);
            double rateB = parseLoadRate(b.loadRate);
            return Double.compare(rateB, rateA);
        });
    }

    /**
     * 读取Excel数据
     */
    private List<LineData> readExcel(InputStream input) throws Exception {
        List<LineData> list = new ArrayList<>();
        try (HSSFWorkbook wb = new HSSFWorkbook(input)) {

            Sheet sheet = wb.getSheetAt(0);
            // 跳过标题行(第1行)和表头行(第2行)，从第3行开始读数据
            for (int r = 2; r <= sheet.getLastRowNum(); r++) {
                Row row = sheet.getRow(r);
                if (row == null) continue;

                String region = getCellString(row, 13);   // 地区
                String lineName = getCellString(row, 1);   // 线路名称
                String voltage = getCellString(row, 2);    // 线路电压等级
                double maxCurrent = getCellDouble(row, 3); // 最大负荷电流
                String loadRate = getCellString(row, 6);   // 载容比
                String time = getCellString(row, 7);        // 最大负荷出现时间
                double overloadMinutes = getCellDouble(row, 10); // 过载时长(分钟)

                if (region.isEmpty() && lineName.isEmpty()) continue;

                LineData data = new LineData();
                data.region = transformRegion(region);
                data.lineName = transformLineName(lineName);
                data.voltage = voltage;
                data.maxCurrent = maxCurrent;
                data.loadRate = loadRate;
                data.time = time;
                data.overloadMinutes = overloadMinutes;

                list.add(data);
            }
        }
        return list;
    }

    /**
     * 区域转换：
     * - 各县（XX县）和邓州市：去掉"县"/"市"只取名称
     * - 宛城、卧龙、南阳及其他非县非邓州市的：统一按"南阳"处理
     */
    private String transformRegion(String region) {
        if (region == null || region.trim().isEmpty()) {
            return "市区";
        }
        region = region.trim();

        // 如果是邓州市，去掉"市"
        if (region.equals("邓州市")) {
            return "邓州";
        }

        // 如果以"县"结尾，去掉"县"
        if (region.endsWith("县")) {
            return region.substring(0, region.length() - 1);
        }

        // 宛城、卧龙、南阳或其他 → 南阳
        return "市区";
    }

    /**
     * 线路名称转换：
     * - 只取"XX线"部分，多余字样删除
     * - 没有"线"的加上"线"
     */
    private String transformLineName(String name) {
        if (name == null || name.trim().isEmpty()) {
            return "";
        }
        name = name.trim();

        // 如果包含"线"，截取到"线"为止（包含"线"）
        int lineIdx = name.indexOf("线");
        if (lineIdx >= 0) {
            return name.substring(0, lineIdx + 1);
        }

        // 不包含"线"，加上"线"
        return name + "线";
    }

    /**
     * 添加标题
     */
    private void addTitle(XWPFDocument doc) {
        XWPFParagraph titlePara = doc.createParagraph();
        titlePara.setAlignment(ParagraphAlignment.CENTER);
        titlePara.setSpacingAfter(200);

        XWPFRun titleRun = titlePara.createRun();
        titleRun.setText("附表 2：全区 10 千伏及以上线路重过载情况");
        titleRun.setBold(true);
        titleRun.setFontSize(16);
        titleRun.setFontFamily("黑体");
    }

    /**
     * 创建表格
     */
    private XWPFTable createTable(XWPFDocument doc, List<LineData> dataList) {
        // 表头
        String[] headers = {"序号", "区域", "线路名称", "电压等级", "最大值(A)", "负载率", "最大值出现时间"};

        XWPFTable table = doc.createTable(dataList.size() + 1, headers.length);

        // 设置表格总宽度为固定值（约9600 twips，适合A4纸）
        CTTblPr tblPr = table.getCTTbl().getTblPr();
        if (tblPr == null) tblPr = table.getCTTbl().addNewTblPr();
        CTTblWidth tblWidth = tblPr.isSetTblW() ? tblPr.getTblW() : tblPr.addNewTblW();
        tblWidth.setW(BigInteger.valueOf(9600));
        tblWidth.setType(STTblWidth.DXA);

        // 设置列宽网格（通过CTTblGrid正确设置整列宽度）
        int[] widths = {800, 1200, 1800, 1200, 1600, 1400, 1600};
        CTTblGrid tblGrid = table.getCTTbl().addNewTblGrid();
        for (int w : widths) {
            CTTblGridCol gridCol = tblGrid.addNewGridCol();
            gridCol.setW(BigInteger.valueOf(w));
        }

        // 设置表格边框
        setTableBorders(table);

        // 填充表头
        XWPFTableRow headerRow = table.getRow(0);
        headerRow.setHeight(450);
        for (int i = 0; i < headers.length; i++) {
            XWPFTableCell cell = headerRow.getCell(i);
            setCellText(cell, headers[i], true, 10, "000000", false);
            setCellVerticalCenter(cell);
            setCellNoWrap(cell);
        }

        // 填充数据行
        for (int i = 0; i < dataList.size(); i++) {
            LineData data = dataList.get(i);
            XWPFTableRow row = table.getRow(i + 1);
            row.setHeight(400);

            // 判断时间是否在8:00-20:00之间
            boolean isPeakTime = isPeakTime(data.time);

            // 序号
            setCellText(row.getCell(0), String.valueOf(i + 1), false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(0));
            // 区域
            setCellText(row.getCell(1), data.region, false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(1));
            // 线路名称
            setCellText(row.getCell(2), data.lineName, false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(2));
            // 电压等级
            setCellText(row.getCell(3), data.voltage, false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(3));
            // 最大值(A) - 保留3位小数
            setCellText(row.getCell(4), formatDouble(data.maxCurrent, 3), false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(4));
            // 负载率
            setCellText(row.getCell(5), data.loadRate, false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(5));
            // 最大值出现时间
            setCellText(row.getCell(6), data.time, false, 10, isPeakTime ? "FF0000" : "000000", false);
            setCellNoWrap(row.getCell(6));
        }

        return table;
    }

    /**
     * 判断时间是否在8:00-20:00之间（含8:00，含20:00）
     */
    private boolean isPeakTime(String time) {
        if (time == null || time.trim().isEmpty()) return false;
        try {
            String[] parts = time.trim().split(":");
            int hour = Integer.parseInt(parts[0]);
            int minute = Integer.parseInt(parts[1]);
            int totalMinutes = hour * 60 + minute;
            // 8:00 (480分钟) <= time <= 20:00 (1200分钟)
            return totalMinutes >= 480 && totalMinutes <= 1200;
        } catch (Exception e) {
            return false;
        }
    }

    /**
     * 添加过载描述（按图片格式：按电压等级分类，过载列出详情，重载只统计数量，同地区放在一起）
     */
    private void addOverloadDescription(XWPFDocument doc, List<LineData> dataList) {
        // 按电压等级分组统计
        Map<String, List<LineData>> byVoltage = new LinkedHashMap<>();
        for (LineData data : dataList) {
            byVoltage.computeIfAbsent(data.voltage, k -> new ArrayList<>()).add(data);
        }

        // 电压等级排序：220kV, 110kV, 35kV, 10kV
        List<String> voltageOrder = Arrays.asList("220kV", "110kV", "35kV", "10kV");

        // 添加"重过载设备情况"标题
        XWPFParagraph titlePara = doc.createParagraph();
        titlePara.setAlignment(ParagraphAlignment.LEFT);
        XWPFRun titleRun = titlePara.createRun();
        titleRun.setText("重过载设备情况");
        titleRun.setBold(true);
        titleRun.setFontSize(14);
        titleRun.setFontFamily("黑体");

        // 构建描述文本
        StringBuilder sb = new StringBuilder();

        for (int vi = 0; vi < voltageOrder.size(); vi++) {
            String voltage = voltageOrder.get(vi);
            List<LineData> lines = byVoltage.get(voltage);
            if (lines == null) {
                lines = Collections.emptyList();
            }

            // 分类：过载(>100%)、重载(80%-100%)、正常(<80%)
            List<LineData> overloadList = new ArrayList<>();
            List<LineData> heavyList = new ArrayList<>();
            for (LineData d : lines) {
                double rate = parseLoadRate(d.loadRate);
                if (rate > 100.0) {
                    overloadList.add(d);
                } else if (rate >= 80.0) {
                    heavyList.add(d);
                }
            }

            // 过载线路按地区分组
            Map<String, List<LineData>> overloadByRegion = new LinkedHashMap<>();
            for (LineData d : overloadList) {
                overloadByRegion.computeIfAbsent(d.region, k -> new ArrayList<>()).add(d);
            }

            // 电压等级中文转换
            String voltageCn = voltage.replace("kV", "千伏");

            if (overloadList.isEmpty() && heavyList.isEmpty()) {
                // 无重载也无过载
                sb.append(voltageCn).append("线路无重载");
            } else {
                // 过载部分
                if (overloadList.isEmpty()) {
                    sb.append(voltageCn).append("线路无过载，");
                } else {
                    sb.append(voltageCn).append("线路过载").append(overloadList.size()).append("条（");

                    // 按地区输出，同地区放在一起
                    int regionCount = 0;
                    for (Map.Entry<String, List<LineData>> entry : overloadByRegion.entrySet()) {
                        String region = entry.getKey();
                        List<LineData> regionLines = entry.getValue();

                        if (regionCount > 0) {
                            sb.append("；");
                        }

                        for (int li = 0; li < regionLines.size(); li++) {
                            LineData d = regionLines.get(li);
                            if (li == 0) {
                                // 每个地区第一条带地区名
                                sb.append(region);
                            } else {
                                // 同地区后续用顿号连接
                                sb.append("、");
                            }
                            sb.append(d.lineName)
                              .append("负载率为").append(d.loadRate)
                              .append("，过载时长").append(formatDouble(d.overloadMinutes, 0)).append("分钟");
                        }
                        regionCount++;
                    }
                    sb.append("）");
                }

                // 重载部分
                if (!heavyList.isEmpty()) {
                    if (!overloadList.isEmpty()) {
                        sb.append("，");
                    }
                    sb.append("重载").append(heavyList.size()).append("条");
                }
            }

            // 分隔符：最后一个用句号，其他用分号
            if (vi < voltageOrder.size() - 1) {
                sb.append("；");
            } else {
                sb.append("。");
            }
        }

        XWPFParagraph para = doc.createParagraph();
        para.setFirstLineIndent(480); // 首行缩进
        XWPFRun run = para.createRun();
        run.setText(sb.toString());
        run.setFontSize(12);
        run.setFontFamily("仿宋");
    }

    /**
     * 解析负载率百分比
     */
    private double parseLoadRate(String rate) {
        if (rate == null || rate.trim().isEmpty()) return 0;
        String s = rate.trim().replace("%", "");
        try {
            return Double.parseDouble(s);
        } catch (NumberFormatException e) {
            return 0;
        }
    }

    // ========== 工具方法 ==========

    private String getCellString(Row row, int col) {
        Cell cell = row.getCell(col);
        if (cell == null) return "";
        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue().trim();
            case NUMERIC:
                double val = cell.getNumericCellValue();
                if (val == Math.floor(val) && !Double.isInfinite(val)) {
                    return String.valueOf((long) val);
                }
                return String.valueOf(val);
            case BOOLEAN:
                return String.valueOf(cell.getBooleanCellValue());
            default:
                return "";
        }
    }

    private double getCellDouble(Row row, int col) {
        Cell cell = row.getCell(col);
        if (cell == null) return 0;
        try {
            return cell.getNumericCellValue();
        } catch (Exception e) {
            return 0;
        }
    }

    private String formatDouble(double val, int decimals) {
        if (decimals == 0) {
            return String.valueOf(Math.round(val));
        }
        return new BigDecimal(val).setScale(decimals, RoundingMode.HALF_UP).toString();
    }

    private void setCellText(XWPFTableCell cell, String text, boolean bold, int fontSize, String color, boolean center) {
        // 清除默认段落
        for (int i = cell.getParagraphs().size() - 1; i >= 0; i--) {
            cell.removeParagraph(i);
        }
        XWPFParagraph para = cell.addParagraph();
        para.setAlignment(ParagraphAlignment.CENTER);
        para.setSpacingBefore(0);
        para.setSpacingAfter(0);

        XWPFRun run = para.createRun();
        run.setText(text != null ? text : "");
        run.setBold(bold);
        run.setFontSize(fontSize);
        run.setFontFamily("仿宋");
        run.setColor(color);
    }

    private void setCellNoWrap(XWPFTableCell cell) {
        CTTcPr tcPr = cell.getCTTc().getTcPr();
        if (tcPr == null) {
            tcPr = cell.getCTTc().addNewTcPr();
        }
        if (!tcPr.isSetNoWrap()) {
            tcPr.addNewNoWrap();
        }
    }

    private void setCellVerticalCenter(XWPFTableCell cell) {
        CTTcPr tcPr = cell.getCTTc().getTcPr();
        if (tcPr == null) {
            tcPr = cell.getCTTc().addNewTcPr();
        }
        CTVerticalJc vAlign = tcPr.isSetVAlign() ? tcPr.getVAlign() : tcPr.addNewVAlign();
        vAlign.setVal(STVerticalJc.CENTER);
    }

    private void setTableBorders(XWPFTable table) {
        CTTblBorders borders = table.getCTTbl().getTblPr().addNewTblBorders();
        // 外边框粗线
        setBorder(borders.addNewTop(), 12, "000000");
        setBorder(borders.addNewBottom(), 12, "000000");
        setBorder(borders.addNewLeft(), 12, "000000");
        setBorder(borders.addNewRight(), 12, "000000");
        // 内边框细线
        setBorder(borders.addNewInsideH(), 4, "000000");
        setBorder(borders.addNewInsideV(), 4, "000000");
    }

    private void setBorder(CTBorder border, int sz, String color) {
        border.setVal(STBorder.SINGLE);
        border.setSz(BigInteger.valueOf(sz));
        border.setColor(color);
    }

    // ========== 数据类 ==========

    static class LineData {
        String region;        // 区域
        String lineName;      // 线路名称
        String voltage;       // 电压等级
        double maxCurrent;    // 最大负荷电流(A)
        String loadRate;      // 载容比/负载率
        String time;          // 最大负荷出现时间
        double overloadMinutes; // 过载时长(分钟)
    }
}
