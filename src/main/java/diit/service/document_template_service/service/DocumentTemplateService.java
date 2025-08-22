package diit.service.document_template_service.service;

import com.fasterxml.jackson.databind.ObjectMapper;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFPicture;
import org.apache.poi.util.Units;

import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.beans.factory.annotation.Autowired;
import diit.service.document_template_service.config.FileOutputConfig;

import java.io.*;
import java.util.Map;
import java.util.List;
import java.util.ArrayList;
import java.util.Set;
import java.util.HashSet;
import java.util.regex.Pattern;
import java.util.regex.Matcher;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.nio.file.Path;
// PDF转换相关导入
import com.itextpdf.kernel.pdf.PdfDocument;
import com.itextpdf.kernel.pdf.PdfWriter;
import com.itextpdf.layout.Document;
import com.itextpdf.layout.element.Paragraph;
import com.itextpdf.layout.element.Table;
import com.itextpdf.layout.element.Cell;
import com.itextpdf.layout.element.Image;
import com.itextpdf.layout.properties.TextAlignment;
import com.itextpdf.layout.properties.UnitValue;
import com.itextpdf.layout.properties.HorizontalAlignment;
import com.itextpdf.kernel.font.PdfFont;
import com.itextpdf.kernel.font.PdfFontFactory;
import com.itextpdf.io.font.constants.StandardFonts;
import com.itextpdf.kernel.colors.DeviceRgb;
import com.itextpdf.layout.borders.SolidBorder;
import com.itextpdf.io.image.ImageData;
import com.itextpdf.io.image.ImageDataFactory;

// documents4j相关导入
import com.documents4j.api.DocumentType;
import com.documents4j.api.IConverter;
import com.documents4j.job.LocalConverter;

// JNA COM接口导入 (替代Jacob)
import com.sun.jna.Native;
import com.sun.jna.Pointer;
import com.sun.jna.platform.win32.Ole32;
import com.sun.jna.platform.win32.COM.COMUtils;
import com.sun.jna.platform.win32.COM.COMLateBindingObject;
import com.sun.jna.platform.win32.WinNT.HRESULT;
import com.sun.jna.platform.win32.WinDef.DWORD;

@Service
public class DocumentTemplateService {

    private final ObjectMapper objectMapper = new ObjectMapper();
    
    @Autowired
    private FileOutputConfig fileOutputConfig;
    
    @Autowired
    private LibreOfficeService libreOfficeService;

    /**
     * 填充模板并导出为RTF格式
     */
    public byte[] fillTemplate(MultipartFile templateFile, String jsonData) throws Exception {
        System.out.println("=== 开始模板填充（RTF格式） ===");
        System.out.println("1. 接收到的文件大小: " + templateFile.getSize() + " bytes");
        System.out.println("2. 接收到的文件名: " + templateFile.getOriginalFilename());
        System.out.println("3. 接收到的文件类型: " + templateFile.getContentType());
        System.out.println("4. 接收到的JSON数据: " + jsonData);
        
        try {
            @SuppressWarnings("unchecked")
            Map<String, Object> dataMap = objectMapper.readValue(jsonData, Map.class);
            System.out.println("5. JSON解析成功，数据Map大小: " + dataMap.size());
            System.out.println("6. 数据内容: " + dataMap);
            
            System.out.println("7. 开始读取模板文件...");
            
            // 读取模板文件内容
            String templateContent = readTemplateContent(templateFile);
            System.out.println("8. 模板内容读取成功，长度: " + templateContent.length());
            System.out.println("9. 模板内容预览: " + templateContent.substring(0, Math.min(100, templateContent.length())));
            
            // 替换占位符
            String filledContent = replacePlaceholdersInText(templateContent, dataMap);
            System.out.println("10. 占位符替换完成，新内容长度: " + filledContent.length());
            
            // 生成RTF
            byte[] rtfContent = generateRTF(filledContent);
            System.out.println("11. RTF生成完成，大小: " + rtfContent.length + " bytes");
            System.out.println("=== 模板填充结束 ===");
            
            return rtfContent;
            
        } catch (Exception e) {
            System.err.println("模板填充过程中发生错误: " + e.getMessage());
            e.printStackTrace();
            throw e;
        }
    }

    /**
     * 填充模板并导出为Word兼容的文本格式
     */
    public byte[] fillTemplateAsWord(MultipartFile templateFile, String jsonData) throws Exception {
        System.out.println("=== 开始模板填充（Word兼容格式） ===");
        
        try {
            @SuppressWarnings("unchecked")
            Map<String, Object> dataMap = objectMapper.readValue(jsonData, Map.class);
            
            // 读取模板文件内容
            String templateContent = readTemplateContent(templateFile);
            
            // 替换占位符
            String filledContent = replacePlaceholdersInText(templateContent, dataMap);
            
            // 生成Word兼容格式
            byte[] wordContent = generateWordCompatibleDocument(filledContent);
            System.out.println("=== Word兼容格式生成完成 ===");
            
            return wordContent;
            
        } catch (Exception e) {
            System.err.println("Word格式填充过程中发生错误: " + e.getMessage());
            e.printStackTrace();
            throw e;
        }
    }

    /**
     * 填充模板并导出为Word文档(.docx)
     */
    public byte[] fillTemplateAsWordDocument(MultipartFile templateFile, String jsonData) throws Exception {
        System.out.println("=== 开始模板填充（Word文档格式） ===");
        
        try {
            @SuppressWarnings("unchecked")
            Map<String, Object> dataMap = objectMapper.readValue(jsonData, Map.class);
            
            System.out.println("解析数据:");
            for (Map.Entry<String, Object> entry : dataMap.entrySet()) {
                System.out.println("添加数据: " + entry.getKey() + " = " + entry.getValue());
            }
            System.out.println("准备的数据Map大小: " + dataMap.size());
            
            // 检查是否为docx文件
            String originalFilename = templateFile.getOriginalFilename();
            if (originalFilename != null && originalFilename.toLowerCase().endsWith(".docx")) {
                // 使用原始POI方法处理Word文档
                byte[] wordContent = processWordDocument(templateFile, dataMap);
                System.out.println("9. EasyPOI处理完成");
                System.out.println("10. Word文档导出完成，大小: " + wordContent.length + " bytes");
                System.out.println("=== 模板填充结束 ===");
                return wordContent;
            } else {
                // 对于非docx文件，读取内容并生成新的Word文档
                String templateContent = readTemplateContent(templateFile);
                String filledContent = replacePlaceholdersInText(templateContent, dataMap);
                return generateWordDocumentFromTemplate(filledContent, dataMap);
            }
            
        } catch (Exception e) {
            System.err.println("Word文档填充过程中发生错误: " + e.getMessage());
            e.printStackTrace();
            throw e;
        }
    }

    /**
     * 使用原始POI方法处理Word文档 - 最简单直接的方式
     */
    private byte[] processWordDocument(MultipartFile templateFile, Map<String, Object> dataMap) throws Exception {
        System.out.println("使用原始POI方法处理文档...");
        
        try (InputStream inputStream = templateFile.getInputStream();
             XWPFDocument document = new XWPFDocument(inputStream)) {
            
            // 替换段落中的占位符
            int totalReplacements = 0;
            
            // 验证并显示数据匹配情况
            validatePlaceholderData(document, dataMap);
            
            // 处理所有段落
            for (XWPFParagraph paragraph : document.getParagraphs()) {
                totalReplacements += replaceInParagraph(paragraph, dataMap);
            }
            
            // 处理所有表格
            for (XWPFTable table : document.getTables()) {
                for (XWPFTableRow row : table.getRows()) {
                    for (XWPFTableCell cell : row.getTableCells()) {
                        for (XWPFParagraph paragraph : cell.getParagraphs()) {
                            totalReplacements += replaceInParagraph(paragraph, dataMap);
                        }
                    }
                }
            }
            
            System.out.println("✓ 原始POI处理完成，共替换 " + totalReplacements + " 个占位符");
            
            // 保存文档到字节数组
            try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
                document.write(outputStream);
                outputStream.flush();
                return outputStream.toByteArray();
            }
        }
    }

    /**
     * 在段落中替换占位符
     */
    private int replaceInParagraph(XWPFParagraph paragraph, Map<String, Object> dataMap) {
        String text = paragraph.getText();
        if (text == null || text.trim().isEmpty()) {
            return 0;
        }
        
        int replacements = 0;
        
        // 首先处理图片占位符
        replacements += replaceImagePlaceholders(paragraph, text, dataMap);
        
        // 然后处理普通文本占位符 - 使用更强大的占位符匹配
        replacements += replaceTextPlaceholders(paragraph, text, dataMap);
        
        return replacements;
    }

    /**
     * 验证占位符与数据的匹配情况
     */
    private void validatePlaceholderData(XWPFDocument document, Map<String, Object> dataMap) {
        System.out.println("=== 占位符数据验证 ===");
        
        // 收集文档中所有的占位符
        Set<String> allPlaceholders = new HashSet<>();
        
        // 从段落中收集占位符
        for (XWPFParagraph paragraph : document.getParagraphs()) {
            String text = paragraph.getText();
            if (text != null) {
                collectPlaceholders(text, allPlaceholders);
            }
        }
        
        // 从表格中收集占位符
        for (XWPFTable table : document.getTables()) {
            for (XWPFTableRow row : table.getRows()) {
                for (XWPFTableCell cell : row.getTableCells()) {
                    for (XWPFParagraph paragraph : cell.getParagraphs()) {
                        String text = paragraph.getText();
                        if (text != null) {
                            collectPlaceholders(text, allPlaceholders);
                        }
                    }
                }
            }
        }
        
        System.out.println("文档中发现的占位符总数: " + allPlaceholders.size());
        
        // 检查每个占位符是否有对应的数据
        int matchedCount = 0;
        int unmatchedCount = 0;
        
        for (String placeholder : allPlaceholders) {
            String keyPath = placeholder.substring(2, placeholder.length() - 1); // 去掉 ${ 和 }
            
            // 跳过图片占位符的验证（已在图片处理中处理）
            if (keyPath.startsWith("img:") || keyPath.startsWith("imgs:") || 
                keyPath.startsWith("table_img:") || keyPath.startsWith("table_imgs:")) {
                continue;
            }
            
            Object value = getValueFromPath(dataMap, keyPath);
            if (value != null) {
                matchedCount++;
                System.out.println("✓ 有数据: " + placeholder + " = " + value);
            } else {
                unmatchedCount++;
                System.out.println("⚠ 无数据: " + placeholder + " (将替换为空)");
            }
        }
        
        System.out.println("匹配结果: " + matchedCount + " 个有数据, " + unmatchedCount + " 个无数据");
        
        // 检查JSON中是否有多余的数据（不对应任何占位符）
        Set<String> usedPaths = new HashSet<>();
        for (String placeholder : allPlaceholders) {
            String keyPath = placeholder.substring(2, placeholder.length() - 1);
            if (!keyPath.startsWith("img:") && !keyPath.startsWith("imgs:") && 
                !keyPath.startsWith("table_img:") && !keyPath.startsWith("table_imgs:")) {
                usedPaths.add(keyPath);
            }
        }
        
        // 收集所有可能的数据路径
        Set<String> allDataPaths = new HashSet<>();
        collectAllDataPaths(dataMap, "", allDataPaths);
        
        // 找出未使用的数据
        Set<String> unusedPaths = new HashSet<>(allDataPaths);
        unusedPaths.removeAll(usedPaths);
        
        if (!unusedPaths.isEmpty()) {
            System.out.println("JSON中未使用的数据路径 (将被忽略): " + unusedPaths);
        }
        
        System.out.println("=== 验证完成 ===");
    }
    
    /**
     * 从文本中收集所有占位符
     */
    private void collectPlaceholders(String text, Set<String> placeholders) {
        Pattern pattern = Pattern.compile("\\$\\{([^}]+)\\}");
        Matcher matcher = pattern.matcher(text);
        
        while (matcher.find()) {
            placeholders.add(matcher.group(0));
        }
    }
    
    /**
     * 递归收集数据Map中的所有路径
     */
    private void collectAllDataPaths(Object obj, String currentPath, Set<String> allPaths) {
        if (obj instanceof Map) {
            @SuppressWarnings("unchecked")
            Map<String, Object> map = (Map<String, Object>) obj;
            
            for (Map.Entry<String, Object> entry : map.entrySet()) {
                String newPath = currentPath.isEmpty() ? entry.getKey() : currentPath + "." + entry.getKey();
                allPaths.add(newPath);
                collectAllDataPaths(entry.getValue(), newPath, allPaths);
            }
        }
    }

    /**
     * 处理文本占位符，支持嵌套结构如 ${question.user}, ${answer.time} 等
     */
    private int replaceTextPlaceholders(XWPFParagraph paragraph, String text, Map<String, Object> dataMap) {
        int totalReplacements = 0;
        
        // 使用正则表达式匹配所有 ${...} 格式的占位符
        Pattern pattern = Pattern.compile("\\$\\{([^}]+)\\}");
        Matcher matcher = pattern.matcher(text);
        
        // 收集所有找到的占位符
        List<String> placeholders = new ArrayList<>();
        while (matcher.find()) {
            String fullPlaceholder = matcher.group(0);  // ${question.user}
            String keyPath = matcher.group(1);          // question.user
            
            // 跳过图片占位符（已经在其他地方处理）
            if (keyPath.startsWith("img:") || keyPath.startsWith("imgs:") || 
                keyPath.startsWith("table_img:") || keyPath.startsWith("table_imgs:")) {
                continue;
            }
            
            if (!placeholders.contains(fullPlaceholder)) {
                placeholders.add(fullPlaceholder);
            }
        }
        
        // 逐个替换占位符
        for (String placeholder : placeholders) {
            String keyPath = placeholder.substring(2, placeholder.length() - 1); // 去掉 ${ 和 }
            Object value = getValueFromPath(dataMap, keyPath);
            
            String replacement;
            if (value != null) {
                replacement = String.valueOf(value);
                totalReplacements += replaceInParagraphRuns(paragraph, placeholder, replacement);
                System.out.println("✓ 文本占位符替换: '" + placeholder + "' -> '" + replacement + "'");
            } else {
                // 如果找不到对应数据，替换为空字符串
                replacement = "";
                totalReplacements += replaceInParagraphRuns(paragraph, placeholder, replacement);
                System.out.println("⚠ 占位符无对应数据，替换为空: '" + placeholder + "' (路径: " + keyPath + ")");
            }
        }
        
        return totalReplacements;
    }

    /**
     * 在段落的runs中替换占位符，保持原有格式
     */
    private int replaceInParagraphRuns(XWPFParagraph paragraph, String placeholder, String replacement) {
        int replacements = 0;
        List<XWPFRun> runs = paragraph.getRuns();
        
        // 遍历所有runs，查找包含占位符的run
        for (int i = 0; i < runs.size(); i++) {
            XWPFRun run = runs.get(i);
            String runText = run.getText(0);
            
            if (runText != null && runText.contains(placeholder)) {
                // 在当前run中替换占位符，保持格式
                String newText = runText.replace(placeholder, replacement);
                run.setText(newText, 0);
                replacements++;
                System.out.println("  Run替换: '" + placeholder + "' -> '" + replacement + "' (保持格式)");
            }
        }
        
        // 如果在单个run中没有找到完整的占位符，可能占位符跨越了多个runs
        if (replacements == 0) {
            replacements += handleCrossRunPlaceholder(paragraph, placeholder, replacement);
        }
        
        return replacements;
    }
    
    /**
     * 处理跨越多个runs的占位符，保持尽可能多的格式
     */
    private int handleCrossRunPlaceholder(XWPFParagraph paragraph, String placeholder, String replacement) {
        String paragraphText = paragraph.getText();
        
        if (!paragraphText.contains(placeholder)) {
            return 0;
        }
        
        // 找到占位符在段落中的位置
        int placeholderStart = paragraphText.indexOf(placeholder);
        int placeholderEnd = placeholderStart + placeholder.length();
        
        List<XWPFRun> runs = paragraph.getRuns();
        List<RunInfo> runInfos = new ArrayList<>();
        
        // 收集所有run的信息和它们在段落中的文本位置
        int currentPos = 0;
        for (XWPFRun run : runs) {
            String runText = run.getText(0);
            if (runText != null) {
                RunInfo info = new RunInfo();
                info.run = run;
                info.text = runText;
                info.startPos = currentPos;
                info.endPos = currentPos + runText.length();
                info.overlapsPlaceholder = (info.startPos < placeholderEnd && info.endPos > placeholderStart);
                runInfos.add(info);
                currentPos = info.endPos;
            }
        }
        
        // 处理受影响的runs
        boolean replaced = false;
        for (RunInfo info : runInfos) {
            if (info.overlapsPlaceholder) {
                // 计算这个run在占位符替换中的新文本
                int runPlaceholderStart = Math.max(0, placeholderStart - info.startPos);
                int runPlaceholderEnd = Math.min(info.text.length(), placeholderEnd - info.startPos);
                
                StringBuilder newRunText = new StringBuilder();
                
                // 添加占位符前的部分
                if (runPlaceholderStart > 0) {
                    newRunText.append(info.text.substring(0, runPlaceholderStart));
                }
                
                // 添加替换文本（只在第一个包含占位符开始的run中添加）
                if (info.startPos <= placeholderStart && placeholderStart < info.endPos) {
                    newRunText.append(replacement);
                }
                
                // 添加占位符后的部分
                if (runPlaceholderEnd < info.text.length()) {
                    newRunText.append(info.text.substring(runPlaceholderEnd));
                }
                
                info.run.setText(newRunText.toString(), 0);
                replaced = true;
            }
        }
        
        if (replaced) {
            System.out.println("  跨Run替换: '" + placeholder + "' -> '" + replacement + "' (保持格式)");
            return 1;
        }
        
        return 0;
    }
    
    /**
     * Run信息辅助类
     */
    private static class RunInfo {
        XWPFRun run;
        String text;
        int startPos;
        int endPos;
        boolean overlapsPlaceholder;
    }

    /**
     * 基于模板内容生成Word文档 - 使用已验证成功的独立生成方式
     */
    private byte[] generateWordDocumentFromTemplate(String content, Map<String, Object> dataMap) throws Exception {
        System.out.println("基于模板内容生成Word文档...");
        
        try (XWPFDocument document = new XWPFDocument()) {
            // 分行处理内容
            String[] lines = content.split("\\r?\\n");
            
            for (String line : lines) {
                XWPFParagraph paragraph = document.createParagraph();
                XWPFRun run = paragraph.createRun();
                run.setText(line);
            }
            
            System.out.println("✓ 基于模板生成Word文档完成");
            
            try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
                document.write(outputStream);
                outputStream.flush();
                return outputStream.toByteArray();
            }
        }
    }

    /**
     * 生成测试Word文档
     */
    public byte[] generateTestWordDocument(String jsonData) throws Exception {
        System.out.println("=== 开始生成测试Word文档 ===");
        
        try {
            @SuppressWarnings("unchecked")
            Map<String, Object> dataMap = objectMapper.readValue(jsonData, Map.class);
            
            try (XWPFDocument document = new XWPFDocument()) {
                // 创建标题
                XWPFParagraph titleParagraph = document.createParagraph();
                XWPFRun titleRun = titleParagraph.createRun();
                titleRun.setText(dataMap.getOrDefault("title", "测试文档").toString());
                titleRun.setBold(true);
                titleRun.setFontSize(16);
                
                // 添加分隔线
                XWPFParagraph separatorParagraph = document.createParagraph();
                XWPFRun separatorRun = separatorParagraph.createRun();
                separatorRun.setText("==================================================");
                
                // 添加内容
                for (Map.Entry<String, Object> entry : dataMap.entrySet()) {
                    if (!entry.getKey().equals("title")) {
                        XWPFParagraph contentParagraph = document.createParagraph();
                        XWPFRun contentRun = contentParagraph.createRun();
                        contentRun.setText(getDisplayName(entry.getKey()) + ": " + entry.getValue());
                    }
                }
                
                // 添加生成时间
                XWPFParagraph timeParagraph = document.createParagraph();
                XWPFRun timeRun = timeParagraph.createRun();
                timeRun.setText("文档生成时间: " + java.time.LocalDateTime.now().format(
                    java.time.format.DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss")));
                timeRun.setItalic(true);
                
                // 添加版本信息
                XWPFParagraph versionParagraph = document.createParagraph();
                XWPFRun versionRun = versionParagraph.createRun();
                versionRun.setText("EasyPOI独立生成测试 v1.0");
                versionRun.setFontSize(10);
                
                System.out.println("✓ 测试Word文档生成完成");
                
                try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
                    document.write(outputStream);
                    outputStream.flush();
                    return outputStream.toByteArray();
                }
            }
            
        } catch (Exception e) {
            System.err.println("生成测试Word文档失败: " + e.getMessage());
            e.printStackTrace();
            throw e;
        }
    }

    /**
     * 读取模板文件内容
     */
    private String readTemplateContent(MultipartFile templateFile) throws IOException {
        String filename = templateFile.getOriginalFilename();
        if (filename == null) {
            throw new IllegalArgumentException("文件名不能为空");
        }
        
        if (filename.toLowerCase().endsWith(".docx")) {
            return readDocxContent(templateFile);
        } else if (filename.toLowerCase().endsWith(".txt") || filename.toLowerCase().endsWith(".md")) {
            try (BufferedReader reader = new BufferedReader(
                new InputStreamReader(templateFile.getInputStream(), "UTF-8"))) {
                StringBuilder content = new StringBuilder();
                String line;
                while ((line = reader.readLine()) != null) {
                    content.append(line).append("\n");
                }
                return content.toString();
            }
        } else {
            throw new IllegalArgumentException("不支持的文件格式: " + filename);
        }
    }

    /**
     * 读取DOCX文件内容
     */
    private String readDocxContent(MultipartFile templateFile) throws IOException {
        try (InputStream inputStream = templateFile.getInputStream();
             XWPFDocument document = new XWPFDocument(inputStream)) {
            
            StringBuilder content = new StringBuilder();
            
            for (XWPFParagraph paragraph : document.getParagraphs()) {
                content.append(paragraph.getText()).append("\n");
            }
            
            return content.toString();
        } catch (Exception e) {
            throw new IOException("读取DOCX文件失败: " + e.getMessage(), e);
        }
    }

    /**
     * 在文本中替换占位符
     */
    private String replacePlaceholdersInText(String content, Map<String, Object> dataMap) {
        String result = content;
        
        for (Map.Entry<String, Object> entry : dataMap.entrySet()) {
            String placeholder = "${" + entry.getKey() + "}";
            String replacement = String.valueOf(entry.getValue());
            result = result.replace(placeholder, replacement);
            System.out.println("替换占位符: " + placeholder + " -> " + replacement);
        }
        
        return result;
    }

    /**
     * 生成RTF格式内容
     */
    private byte[] generateRTF(String content) {
        StringBuilder rtf = new StringBuilder();
        rtf.append("{\\rtf1\\ansi\\deff0 {\\fonttbl {\\f0 Times New Roman;}}");
        rtf.append("\\f0\\fs24 ");
        
        // 转义RTF特殊字符并添加内容
        String escapedContent = escapeRTF(content);
        rtf.append(escapedContent);
        rtf.append("}");
        
        return rtf.toString().getBytes();
    }

    /**
     * 转义RTF特殊字符
     */
    private String escapeRTF(String text) {
        return text.replace("\\", "\\\\")
                  .replace("{", "\\{")
                  .replace("}", "\\}")
                  .replace("\n", "\\par ");
    }

    /**
     * 生成Word兼容的文本格式
     */
    private byte[] generateWordCompatibleDocument(String content) {
        return content.getBytes(java.nio.charset.StandardCharsets.UTF_8);
    }

    /**
     * 获取友好的显示名称
     */
    private String getDisplayName(String key) {
        switch (key.toLowerCase()) {
            case "name": return "姓名";
            case "age": return "年龄";
            case "company": return "公司";
            case "title": return "标题";
            case "email": return "邮箱";
            case "phone": return "电话";
            default: return key;
        }
    }

    /**
     * 替换图片占位符
     */
    private int replaceImagePlaceholders(XWPFParagraph paragraph, String text, Map<String, Object> dataMap) {
        int replacements = 0;
        
        // 匹配 ${imgs:xxx} 格式的图片数组占位符
        Pattern imgsPattern = Pattern.compile("\\$\\{imgs:([^}]+)\\}");
        Matcher imgsMatcher = imgsPattern.matcher(text);
        
        while (imgsMatcher.find()) {
            String placeholder = imgsMatcher.group(0);
            String keyPath = imgsMatcher.group(1);
            
            Object value = getValueFromPath(dataMap, keyPath);
            if (value instanceof List) {
                @SuppressWarnings("unchecked")
                List<String> imagePaths = (List<String>) value;
                replacements += replaceWithImages(paragraph, placeholder, imagePaths);
            } else if (value instanceof String[]) {
                String[] imageArray = (String[]) value;
                List<String> imagePaths = new ArrayList<>();
                for (String path : imageArray) {
                    imagePaths.add(path);
                }
                replacements += replaceWithImages(paragraph, placeholder, imagePaths);
            } else if (value == null) {
                // 如果找不到图片数据，替换为空字符串
                replacements += replaceInParagraphRuns(paragraph, placeholder, "");
                System.out.println("⚠ 图片占位符无对应数据，替换为空: '" + placeholder + "' (路径: " + keyPath + ")");
            } else {
                // 数据格式不正确，也替换为空字符串，不报错
                replacements += replaceInParagraphRuns(paragraph, placeholder, "");
                System.out.println("⚠ 图片数据格式不正确，替换为空: '" + placeholder + "' (路径: " + keyPath + ", 实际类型: " + value.getClass().getSimpleName() + ")");
            }
        }
        
        return replacements;
    }

    /**
     * 根据路径从数据Map中获取值，支持嵌套路径如 "user.profile.images"
     */
    private Object getValueFromPath(Map<String, Object> dataMap, String path) {
        String[] keys = path.split("\\.");
        Object current = dataMap;
        
        for (String key : keys) {
            if (current instanceof Map) {
                @SuppressWarnings("unchecked")
                Map<String, Object> currentMap = (Map<String, Object>) current;
                current = currentMap.get(key);
            } else {
                return null;
            }
        }
        
        return current;
    }

    /**
     * 在段落中插入多张图片
     */
    private int replaceWithImages(XWPFParagraph paragraph, String placeholder, List<String> imagePaths) {
        try {
            String paragraphText = paragraph.getText();
            if (!paragraphText.contains(placeholder)) {
                return 0;
            }

            // 清除段落中的所有runs
            for (int i = paragraph.getRuns().size() - 1; i >= 0; i--) {
                paragraph.removeRun(i);
            }

            // 分割文本，找到占位符的位置
            String[] parts = paragraphText.split(Pattern.quote(placeholder), 2);
            
            // 添加占位符前的文本
            if (parts.length > 0 && !parts[0].isEmpty()) {
                XWPFRun beforeRun = paragraph.createRun();
                beforeRun.setText(parts[0]);
            }

            // 插入图片
            for (int i = 0; i < imagePaths.size(); i++) {
                String imagePath = imagePaths.get(i);
                insertImage(paragraph, imagePath);
                
                // 在每张图片后添加换行（除了最后一张）
                if (i < imagePaths.size() - 1) {
                    XWPFRun lineBreak = paragraph.createRun();
                    lineBreak.addBreak();
                }
            }

            // 添加占位符后的文本
            if (parts.length > 1 && !parts[1].isEmpty()) {
                XWPFRun afterRun = paragraph.createRun();
                afterRun.setText(parts[1]);
            }

            System.out.println("成功插入 " + imagePaths.size() + " 张图片，替换占位符: " + placeholder);
            return 1;

        } catch (Exception e) {
            System.err.println("插入图片失败: " + e.getMessage());
            e.printStackTrace();
            
            // 插入错误信息
            XWPFRun errorRun = paragraph.createRun();
            errorRun.setText("[图片插入失败: " + e.getMessage() + "]");
            return 0;
        }
    }

    /**
     * 在段落中插入单张图片
     */
    private void insertImage(XWPFParagraph paragraph, String imagePath) throws Exception {
        if (imagePath == null || imagePath.trim().isEmpty()) {
            System.err.println("图片路径为空");
            return;
        }

        try {
            Path path = Paths.get(imagePath.trim());
            if (!Files.exists(path)) {
                throw new FileNotFoundException("图片文件不存在: " + imagePath);
            }

            // 读取图片文件
            byte[] imageBytes = Files.readAllBytes(path);
            
            // 确定图片类型
            int pictureType = getPictureType(imagePath);
            
            // 创建图片运行
            XWPFRun imageRun = paragraph.createRun();
            
            // 插入图片，设置默认尺寸 (200x150 像素)
            try (ByteArrayInputStream bis = new ByteArrayInputStream(imageBytes)) {
                imageRun.addPicture(bis, pictureType, 
                    path.getFileName().toString(), 
                    Units.toEMU(200), Units.toEMU(150));
            }
            
            System.out.println("成功插入图片: " + imagePath);
            
        } catch (Exception e) {
            System.err.println("插入图片失败: " + imagePath + ", 错误: " + e.getMessage());
            
            // 插入错误信息替代图片
            XWPFRun errorRun = paragraph.createRun();
            errorRun.setText("[图片加载失败: " + Paths.get(imagePath).getFileName() + "]");
            throw e;
        }
    }

    /**
     * 根据文件扩展名确定图片类型
     */
    private int getPictureType(String imagePath) {
        String extension = imagePath.toLowerCase();
        if (extension.endsWith(".jpg") || extension.endsWith(".jpeg")) {
            return XWPFDocument.PICTURE_TYPE_JPEG;
        } else if (extension.endsWith(".png")) {
            return XWPFDocument.PICTURE_TYPE_PNG;
        } else if (extension.endsWith(".gif")) {
            return XWPFDocument.PICTURE_TYPE_GIF;
        } else if (extension.endsWith(".bmp")) {
            return XWPFDocument.PICTURE_TYPE_BMP;
        } else {
            // 默认使用JPEG
            return XWPFDocument.PICTURE_TYPE_JPEG;
        }
    }

    /**
     * 检查LibreOffice是否可用
     */
    public boolean isLibreOfficeAvailable() {
        return libreOfficeService.isLibreOfficeAvailable();
    }

    /**
     * 获取LibreOffice版本信息
     */
    public String getLibreOfficeVersion() {
        return libreOfficeService.getLibreOfficeVersion();
    }

    /**
     * 将Word文档转换为PDF（基于字节数组）- 优先使用LibreOffice
     */
    public byte[] convertWordToPdf(byte[] wordData) throws Exception {
        System.out.println("=== 开始Word转PDF (LibreOffice优先) ===");
        
        // 首先尝试使用LibreOffice（最高质量，跨平台）
        try {
            byte[] pdfResult = libreOfficeService.convertWordToPdfWithLibreOffice(wordData);
            if (pdfResult != null) {
                System.out.println("✓ 使用LibreOffice转换成功，大小: " + pdfResult.length + " bytes");
                return pdfResult;
            }
        } catch (Exception e) {
            System.out.println("⚠ LibreOffice转换失败，回退到COM接口: " + e.getMessage());
        }
        
        // 回退到Microsoft Office COM接口（仅Windows）
        try {
            byte[] pdfResult = convertWordToPdfWithCOM(wordData);
            if (pdfResult != null) {
                System.out.println("✓ 使用Microsoft Office COM接口转换成功，大小: " + pdfResult.length + " bytes");
                return pdfResult;
            }
        } catch (Exception e) {
            System.out.println("⚠ COM接口转换失败，回退到documents4j: " + e.getMessage());
        }
        
        // 回退到documents4j
        try {
            byte[] pdfResult = convertWordToPdfWithDocuments4j(wordData);
            if (pdfResult != null) {
                System.out.println("✓ 使用documents4j转换成功，大小: " + pdfResult.length + " bytes");
                return pdfResult;
            }
        } catch (Exception e) {
            System.out.println("⚠ documents4j转换失败，回退到增强版iText转换: " + e.getMessage());
        }
        
        // 最后回退到增强版iText转换（支持图片）
        try (ByteArrayInputStream wordInputStream = new ByteArrayInputStream(wordData)) {
            byte[] pdfResult = convertWordToPdfEnhanced(wordInputStream);
            System.out.println("✓ 增强版PDF转换完成，大小: " + pdfResult.length + " bytes");
            System.out.println("=== Word转PDF完成 ===");
            return pdfResult;
            
        } catch (Exception e) {
            System.err.println("Word转PDF失败: " + e.getMessage());
            e.printStackTrace();
            throw new Exception("PDF转换失败: " + e.getMessage(), e);
        }
    }

    /**
     * 将Word文档转换为PDF（基于文件路径）- 优先使用LibreOffice
     */
    public byte[] convertWordFileToPdf(Path wordFilePath) throws Exception {
        System.out.println("=== 开始Word文件转PDF (LibreOffice优先) ===");
        System.out.println("输入Word文件路径: " + wordFilePath);
        
        // 首先尝试使用LibreOffice（最高质量，跨平台）
        try {
            byte[] pdfResult = libreOfficeService.convertWordFileToPdf(wordFilePath);
            if (pdfResult != null) {
                System.out.println("✓ 使用LibreOffice转换成功，大小: " + pdfResult.length + " bytes");
                return pdfResult;
            }
        } catch (Exception e) {
            System.out.println("⚠ LibreOffice转换失败，回退到COM接口: " + e.getMessage());
        }
        
        // 回退到Microsoft Office COM接口（仅Windows）
        try {
            byte[] pdfResult = convertWordFileToPdfWithCOM(wordFilePath);
            if (pdfResult != null) {
                System.out.println("✓ 使用Microsoft Office COM接口转换成功，大小: " + pdfResult.length + " bytes");
                return pdfResult;
            }
        } catch (Exception e) {
            System.out.println("⚠ COM接口转换失败，回退到documents4j: " + e.getMessage());
        }
        
        // 回退到documents4j
        try {
            byte[] pdfResult = convertWordFileToPdfWithDocuments4j(wordFilePath);
            if (pdfResult != null) {
                System.out.println("✓ 使用documents4j转换成功，大小: " + pdfResult.length + " bytes");
                return pdfResult;
            }
        } catch (Exception e) {
            System.out.println("⚠ documents4j转换失败，回退到增强版iText转换: " + e.getMessage());
        }
        
        // 最后回退到增强版iText转换（支持图片）
        try (InputStream wordInputStream = Files.newInputStream(wordFilePath)) {
            // 将InputStream转换为ByteArrayInputStream
            byte[] wordBytes = wordInputStream.readAllBytes();
            try (ByteArrayInputStream byteArrayInputStream = new ByteArrayInputStream(wordBytes)) {
                byte[] pdfResult = convertWordToPdfEnhanced(byteArrayInputStream);
                System.out.println("✓ 增强版PDF转换完成，大小: " + pdfResult.length + " bytes");
                System.out.println("=== Word文件转PDF完成 ===");
                return pdfResult;
            }
            
        } catch (Exception e) {
            System.err.println("Word文件转PDF失败: " + e.getMessage());
            e.printStackTrace();
            throw new Exception("PDF转换失败: " + e.getMessage(), e);
        }
    }

    /**
     * 使用Microsoft Office COM接口进行Word转PDF转换（使用JNA替代Jacob）
     */
    private byte[] convertWordToPdfWithCOM(byte[] wordData) throws Exception {
        System.out.println("尝试使用Microsoft Office COM接口进行转换（JNA实现）...");
        
        // 检查操作系统（仅支持Windows）
        String osName = System.getProperty("os.name").toLowerCase();
        if (!osName.contains("windows")) {
            throw new Exception("COM接口仅支持Windows系统，当前系统: " + osName);
        }
        
        // 创建临时文件（使用配置化路径）
        Path tempWordFile = fileOutputConfig.generateTempFilePath("com_word", "docx");
        Path tempPdfFile = fileOutputConfig.generateTempFilePath("com_pdf", "pdf");
        
        try {
            // 写入Word数据到临时文件
            Files.write(tempWordFile, wordData);
            
            // 初始化COM
            HRESULT hr = Ole32.INSTANCE.CoInitialize(null);
            COMUtils.checkRC(hr);
            
            System.out.println("启动Microsoft Word应用程序...");
            
            try {
                // 尝试使用PowerShell脚本调用Word COM接口
                // 这种方法更可靠，避免复杂的JNA COM绑定
                String powerShellScript = createWordToPdfPowerShellScript(
                    tempWordFile.toAbsolutePath().toString(),
                    tempPdfFile.toAbsolutePath().toString()
                );
                
                // 执行PowerShell脚本
                ProcessBuilder pb = new ProcessBuilder(
                    "powershell.exe", 
                    "-ExecutionPolicy", "Bypass",
                    "-Command", powerShellScript
                );
                
                pb.redirectErrorStream(true);
                Process process = pb.start();
                
                // 读取输出
                StringBuilder output = new StringBuilder();
                try (BufferedReader reader = new BufferedReader(
                        new InputStreamReader(process.getInputStream(), "UTF-8"))) {
                    String line;
                    while ((line = reader.readLine()) != null) {
                        output.append(line).append("\n");
                        System.out.println("PS输出: " + line);
                    }
                }
                
                int exitCode = process.waitFor();
                
                if (exitCode == 0) {
                    // 等待文件生成
                    int retryCount = 0;
                    while (!Files.exists(tempPdfFile) && retryCount < 50) {
                        Thread.sleep(100);
                        retryCount++;
                    }
                    
                    if (Files.exists(tempPdfFile) && Files.size(tempPdfFile) > 0) {
                        byte[] pdfData = Files.readAllBytes(tempPdfFile);
                        System.out.println("✓ PowerShell COM接口转换成功，PDF大小: " + pdfData.length + " bytes");
                        return pdfData;
                    } else {
                        throw new Exception("PDF文件生成失败或文件为空");
                    }
                } else {
                    throw new Exception("PowerShell执行失败，退出码: " + exitCode + 
                        "\n输出: " + output.toString());
                }
                
            } finally {
                // 清理COM
                Ole32.INSTANCE.CoUninitialize();
            }
            
        } finally {
            // 清理临时文件（根据配置决定是否保留）
            fileOutputConfig.cleanupTempFile(tempWordFile);
            fileOutputConfig.cleanupTempFile(tempPdfFile);
        }
    }

    /**
     * 创建PowerShell脚本来调用Word COM接口
     */
    private String createWordToPdfPowerShellScript(String wordFilePath, String pdfFilePath) {
        return String.format(
            "try { " +
            "  Write-Host 'Starting Word COM conversion...'; " +
            "  $word = New-Object -ComObject Word.Application; " +
            "  $word.Visible = $false; " +
            "  $word.DisplayAlerts = $false; " +
            "  Write-Host 'Opening Word document...'; " +
            "  $doc = $word.Documents.Open('%s'); " +
            "  Write-Host 'Exporting to PDF...'; " +
            "  $doc.ExportAsFixedFormat('%s', 17, $false, 0, $true, $true, $false, 7, $true, $true, $true); " +
            "  Write-Host 'PDF export completed'; " +
            "  $doc.Close($false); " +
            "  $word.Quit($false); " +
            "  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($doc) | Out-Null; " +
            "  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null; " +
            "  [System.GC]::Collect(); " +
            "  [System.GC]::WaitForPendingFinalizers(); " +
            "  Write-Host 'COM cleanup completed'; " +
            "} catch { " +
            "  Write-Error $_.Exception.Message; " +
            "  exit 1; " +
            "}",
            wordFilePath.replace("\\", "\\\\"),
            pdfFilePath.replace("\\", "\\\\")
        );
    }

    /**
     * 使用documents4j进行高质量Word转PDF转换
     */
    private byte[] convertWordToPdfWithDocuments4j(byte[] wordData) throws Exception {
        System.out.println("尝试使用documents4j进行转换...");
        
        // 创建临时文件（使用配置化路径）
        Path tempWordFile = fileOutputConfig.generateTempFilePath("docs4j_word", "docx");
        Path tempPdfFile = fileOutputConfig.generateTempFilePath("docs4j_pdf", "pdf");
        
        try {
            // 写入Word数据到临时文件
            Files.write(tempWordFile, wordData);
            
            // 使用documents4j转换
            IConverter converter = LocalConverter.builder()
                .workerPool(20, 25, 2, java.util.concurrent.TimeUnit.SECONDS)
                .processTimeout(5, java.util.concurrent.TimeUnit.SECONDS)
                .build();
                
            boolean success = converter
                .convert(tempWordFile.toFile()).as(DocumentType.DOCX)
                .to(tempPdfFile.toFile()).as(DocumentType.PDF)
                .execute();
                
            if (success && Files.exists(tempPdfFile)) {
                byte[] pdfData = Files.readAllBytes(tempPdfFile);
                System.out.println("✓ documents4j转换成功");
                return pdfData;
            } else {
                throw new Exception("documents4j转换失败");
            }
            
        } finally {
            // 清理临时文件（根据配置决定是否保留）
            fileOutputConfig.cleanupTempFile(tempWordFile);
            fileOutputConfig.cleanupTempFile(tempPdfFile);
        }
    }

    /**
     * 将Word文件转换为PDF（基于文件路径）
     */
    private byte[] convertWordFileToPdfWithCOM(Path wordFilePath) throws Exception {
        System.out.println("尝试使用Microsoft Office COM接口进行Word转PDF转换（JNA实现）...");
        
        // 检查操作系统（仅支持Windows）
        String osName = System.getProperty("os.name").toLowerCase();
        if (!osName.contains("windows")) {
            throw new Exception("COM接口仅支持Windows系统，当前系统: " + osName);
        }
        
        // 创建临时文件（使用配置化路径）
        Path tempWordFile = fileOutputConfig.generateTempFilePath("com_word", "docx");
        Path tempPdfFile = fileOutputConfig.generateTempFilePath("com_pdf", "pdf");
        
        try {
            // 写入Word数据到临时文件
            Files.write(tempWordFile, Files.readAllBytes(wordFilePath));
            
            // 初始化COM
            HRESULT hr = Ole32.INSTANCE.CoInitialize(null);
            COMUtils.checkRC(hr);
            
            System.out.println("启动Microsoft Word应用程序...");
            
            try {
                // 尝试使用PowerShell脚本调用Word COM接口
                // 这种方法更可靠，避免复杂的JNA COM绑定
                String powerShellScript = createWordToPdfPowerShellScript(
                    tempWordFile.toAbsolutePath().toString(),
                    tempPdfFile.toAbsolutePath().toString()
                );
                
                // 执行PowerShell脚本
                ProcessBuilder pb = new ProcessBuilder(
                    "powershell.exe", 
                    "-ExecutionPolicy", "Bypass",
                    "-Command", powerShellScript
                );
                
                pb.redirectErrorStream(true);
                Process process = pb.start();
                
                // 读取输出
                StringBuilder output = new StringBuilder();
                try (BufferedReader reader = new BufferedReader(
                        new InputStreamReader(process.getInputStream(), "UTF-8"))) {
                    String line;
                    while ((line = reader.readLine()) != null) {
                        output.append(line).append("\n");
                        System.out.println("PS输出: " + line);
                    }
                }
                
                int exitCode = process.waitFor();
                
                if (exitCode == 0) {
                    // 等待文件生成
                    int retryCount = 0;
                    while (!Files.exists(tempPdfFile) && retryCount < 50) {
                        Thread.sleep(100);
                        retryCount++;
                    }
                    
                    if (Files.exists(tempPdfFile) && Files.size(tempPdfFile) > 0) {
                        byte[] pdfData = Files.readAllBytes(tempPdfFile);
                        System.out.println("✓ PowerShell COM接口转换成功，PDF大小: " + pdfData.length + " bytes");
                        return pdfData;
                    } else {
                        throw new Exception("PDF文件生成失败或文件为空");
                    }
                } else {
                    throw new Exception("PowerShell执行失败，退出码: " + exitCode + 
                        "\n输出: " + output.toString());
                }
                
            } finally {
                // 清理COM
                Ole32.INSTANCE.CoUninitialize();
            }
            
        } finally {
            // 清理临时文件（根据配置决定是否保留）
            fileOutputConfig.cleanupTempFile(tempWordFile);
            fileOutputConfig.cleanupTempFile(tempPdfFile);
        }
    }

    /**
     * 使用documents4j进行高质量Word转PDF转换
     */
    private byte[] convertWordFileToPdfWithDocuments4j(Path wordFilePath) throws Exception {
        System.out.println("尝试使用documents4j进行转换...");
        
        // 创建临时文件（使用配置化路径）
        Path tempWordFile = fileOutputConfig.generateTempFilePath("docs4j_word", "docx");
        Path tempPdfFile = fileOutputConfig.generateTempFilePath("docs4j_pdf", "pdf");
        
        try {
            // 写入Word数据到临时文件
            Files.write(tempWordFile, Files.readAllBytes(wordFilePath));
            
            // 使用documents4j转换
            IConverter converter = LocalConverter.builder()
                .workerPool(20, 25, 2, java.util.concurrent.TimeUnit.SECONDS)
                .processTimeout(5, java.util.concurrent.TimeUnit.SECONDS)
                .build();
                
            boolean success = converter
                .convert(tempWordFile.toFile()).as(DocumentType.DOCX)
                .to(tempPdfFile.toFile()).as(DocumentType.PDF)
                .execute();
                
            if (success && Files.exists(tempPdfFile)) {
                byte[] pdfData = Files.readAllBytes(tempPdfFile);
                System.out.println("✓ documents4j转换成功");
                return pdfData;
            } else {
                throw new Exception("documents4j转换失败");
            }
            
        } finally {
            // 清理临时文件（根据配置决定是否保留）
            fileOutputConfig.cleanupTempFile(tempWordFile);
            fileOutputConfig.cleanupTempFile(tempPdfFile);
        }
    }

    /**
     * 将Word文件转换为PDF（基于文件路径）
     */
    public byte[] convertWordFileToPdf(String wordFilePath) throws Exception {
        System.out.println("=== 开始Word文件转PDF ===");
        System.out.println("源Word文件: " + wordFilePath);
        
        try {
            // 验证Word文件是否存在
            File wordFile = new File(wordFilePath);
            if (!wordFile.exists()) {
                throw new FileNotFoundException("Word文件不存在: " + wordFilePath);
            }
            
            System.out.println("Word文件大小: " + wordFile.length() + " bytes");
            
            // 读取Word文件并转换为PDF
            try (FileInputStream fis = new FileInputStream(wordFile);
                 XWPFDocument document = new XWPFDocument(fis);
                 ByteArrayOutputStream pdfOutputStream = new ByteArrayOutputStream();
                 PdfDocument pdfDoc = new PdfDocument(new PdfWriter(pdfOutputStream));
                 Document pdfDocument = new Document(pdfDoc)) {
                
                // 设置支持中文的字体
                PdfFont font = null;
                try {
                    // 尝试使用系统中文字体
                    font = PdfFontFactory.createFont("STSong-Light", "UniGB-UCS2-H");
                    System.out.println("✓ 使用STSong-Light中文字体");
                } catch (Exception e1) {
                    try {
                        // 备选方案：使用标准字体
                        font = PdfFontFactory.createFont(StandardFonts.HELVETICA);
                        System.out.println("⚠ 使用Helvetica字体（可能不支持中文）");
                    } catch (Exception e2) {
                        System.err.println("字体创建失败: " + e2.getMessage());
                        throw e2;
                    }
                }
                
                System.out.println("开始处理Word文档内容...");
                System.out.println("段落数量: " + document.getParagraphs().size());
                System.out.println("表格数量: " + document.getTables().size());
                
                // 创建普通字体和粗体字体
                PdfFont normalFont = font;
                PdfFont boldFont = null;
                try {
                    boldFont = PdfFontFactory.createFont("STSong-Light", "UniGB-UCS2-H");
                } catch (Exception e) {
                    boldFont = normalFont; // 如果无法创建粗体，使用普通字体
                }
                

                
                List<XWPFParagraph> paragraphs = document.getParagraphs();
                List<XWPFTable> tables = document.getTables();
                
                // 简化处理：先处理所有段落，再处理所有表格
                // 处理段落
                int paragraphCount = 0;
                for (XWPFParagraph paragraph : paragraphs) {
                    try {
                        Paragraph pdfParagraph = createPdfParagraph(paragraph, normalFont, boldFont);
                        if (pdfParagraph != null) {
                            pdfDocument.add(pdfParagraph);
                            paragraphCount++;
                            
                            if (paragraphCount <= 3) {
                                System.out.println("段落 " + paragraphCount + ": " + 
                                    (paragraph.getText().length() > 50 ? 
                                     paragraph.getText().substring(0, 50) + "..." : 
                                     paragraph.getText()));
                            }
                        }
                    } catch (Exception e) {
                        System.err.println("处理段落失败: " + e.getMessage());
                    }
                }
                
                System.out.println("成功处理 " + paragraphCount + " 个段落");
                
                // 处理表格
                int tableCount = 0;
                for (XWPFTable wordTable : tables) {
                    try {
                        Table pdfTable = createPdfTable(wordTable, normalFont, boldFont);
                        if (pdfTable != null) {
                            pdfDocument.add(pdfTable);
                            tableCount++;
                            System.out.println("成功添加表格 " + tableCount);
                        }
                    } catch (Exception e) {
                        System.err.println("处理表格失败: " + e.getMessage());
                    }
                }
                
                System.out.println("成功处理 " + tableCount + " 个表格");
                
                // 如果没有任何内容，添加一个默认段落
                if (paragraphCount == 0 && tableCount == 0) {
                    Paragraph defaultParagraph = new Paragraph("文档内容为空或无法解析");
                    if (normalFont != null) {
                        defaultParagraph.setFont(normalFont);
                    }
                    pdfDocument.add(defaultParagraph);
                    System.out.println("文档无内容，添加默认提示");
                }
                
                byte[] pdfResult = pdfOutputStream.toByteArray();
                System.out.println("✓ PDF生成完成，大小: " + pdfResult.length + " bytes");
                System.out.println("=== Word文件转PDF完成 ===");
                
                return pdfResult;
            }
            
        } catch (Exception e) {
            System.err.println("Word文件转PDF失败: " + e.getMessage());
            e.printStackTrace();
            throw new Exception("PDF转换失败: " + e.getMessage(), e);
        }
    }



    /**
     * 增强版Word转PDF，支持图片和更好的格式保持
     */
    private byte[] convertWordToPdfEnhanced(ByteArrayInputStream wordInputStream) throws Exception {
        System.out.println("使用增强版iText进行Word转PDF...");
        
        try (ByteArrayOutputStream pdfOutputStream = new ByteArrayOutputStream()) {
            wordInputStream.reset();
            
            try (XWPFDocument document = new XWPFDocument(wordInputStream);
                 PdfDocument pdfDoc = new PdfDocument(new PdfWriter(pdfOutputStream));
                 Document pdfDocument = new Document(pdfDoc)) {
                
                // 设置支持中文的字体
                PdfFont normalFont = createFont();
                PdfFont boldFont = createBoldFont();
                
                System.out.println("处理Word文档内容...");
                System.out.println("段落数量: " + document.getParagraphs().size());
                System.out.println("表格数量: " + document.getTables().size());
                
                // 处理段落和图片
                int paragraphCount = 0;
                int imageCount = 0;
                
                for (XWPFParagraph paragraph : document.getParagraphs()) {
                    try {
                        // 检查段落是否包含图片
                        List<XWPFRun> runs = paragraph.getRuns();
                        
                        for (XWPFRun run : runs) {
                            List<XWPFPicture> pictures = run.getEmbeddedPictures();
                            if (!pictures.isEmpty()) {
                                // 处理图片
                                for (XWPFPicture picture : pictures) {
                                    try {
                                        Image pdfImage = createPdfImageFromXWPFPicture(picture);
                                        if (pdfImage != null) {
                                            pdfDocument.add(pdfImage);
                                            imageCount++;
                                            System.out.println("✓ 成功添加图片 " + imageCount);
                                        }
                                    } catch (Exception e) {
                                        System.err.println("添加图片失败: " + e.getMessage());
                                        // 添加错误提示
                                        Paragraph errorPara = new Paragraph("[图片加载失败]");
                                        errorPara.setFont(normalFont);
                                        pdfDocument.add(errorPara);
                                    }
                                }
                            }
                        }
                        
                        // 处理文本内容（如果有的话）
                        String text = paragraph.getText();
                        if (text != null && !text.trim().isEmpty()) {
                            Paragraph pdfParagraph = createEnhancedPdfParagraph(paragraph, normalFont, boldFont);
                            if (pdfParagraph != null) {
                                pdfDocument.add(pdfParagraph);
                                paragraphCount++;
                            }
                        }
                        
                    } catch (Exception e) {
                        System.err.println("处理段落失败: " + e.getMessage());
                    }
                }
                
                System.out.println("成功处理 " + paragraphCount + " 个段落, " + imageCount + " 张图片");
                
                // 处理表格
                int tableCount = 0;
                for (XWPFTable table : document.getTables()) {
                    try {
                        Table pdfTable = createEnhancedPdfTable(table, normalFont, boldFont);
                        if (pdfTable != null) {
                            pdfDocument.add(pdfTable);
                            tableCount++;
                            System.out.println("成功添加表格 " + tableCount);
                        }
                    } catch (Exception e) {
                        System.err.println("处理表格失败: " + e.getMessage());
                    }
                }
                
                System.out.println("成功处理 " + tableCount + " 个表格");
                
                // 如果没有任何内容，添加一个默认段落
                if (paragraphCount == 0 && tableCount == 0 && imageCount == 0) {
                    Paragraph defaultParagraph = new Paragraph("文档内容为空或无法解析");
                    defaultParagraph.setFont(normalFont);
                    pdfDocument.add(defaultParagraph);
                    System.out.println("文档无内容，添加默认提示");
                }
                
                byte[] pdfResult = pdfOutputStream.toByteArray();
                System.out.println("✓ 增强版PDF生成完成，大小: " + pdfResult.length + " bytes");
                
                return pdfResult;
            }
        } catch (Exception e) {
            System.err.println("增强版PDF生成失败: " + e.getMessage());
            e.printStackTrace();
            throw e;
        }
    }

    /**
     * 直接从Word内容生成PDF（原方法保留作为备用）
     */
    private byte[] convertWordToPdfDirectly(ByteArrayInputStream wordInputStream) throws Exception {
        System.out.println("直接从Word内容生成PDF...");
        
        try (ByteArrayOutputStream pdfOutputStream = new ByteArrayOutputStream()) {
            
            // 重新创建输入流，因为可能已经被读取过
            wordInputStream.reset();
            
            try (XWPFDocument document = new XWPFDocument(wordInputStream);
                 PdfDocument pdfDoc = new PdfDocument(new PdfWriter(pdfOutputStream));
                 Document pdfDocument = new Document(pdfDoc)) {
                
                // 设置支持中文的字体
                PdfFont font = null;
                try {
                    font = PdfFontFactory.createFont("STSong-Light", "UniGB-UCS2-H");
                    System.out.println("✓ 使用STSong-Light中文字体");
                } catch (Exception e1) {
                    try {
                        font = PdfFontFactory.createFont(StandardFonts.HELVETICA);
                        System.out.println("⚠ 使用Helvetica字体（可能不支持中文）");
                    } catch (Exception e2) {
                        System.err.println("字体创建失败: " + e2.getMessage());
                        throw e2;
                    }
                }
                
                System.out.println("处理 " + document.getParagraphs().size() + " 个段落...");
                
                // 添加段落内容
                int paragraphCount = 0;
                for (XWPFParagraph paragraph : document.getParagraphs()) {
                    String text = paragraph.getText();
                    if (text != null && !text.trim().isEmpty()) {
                        try {
                            Paragraph pdfParagraph = new Paragraph(text);
                            if (font != null) {
                                pdfParagraph.setFont(font);
                            }
                            pdfDocument.add(pdfParagraph);
                            paragraphCount++;
                        } catch (Exception e) {
                            System.err.println("添加段落失败: " + e.getMessage() + ", 内容: " + text);
                            // 继续处理其他段落
                        }
                    }
                }
                
                System.out.println("成功添加 " + paragraphCount + " 个段落");
                
                // 添加表格内容
                int tableCount = 0;
                for (XWPFTable table : document.getTables()) {
                    try {
                        // 添加表格标题
                        Paragraph tableTitle = new Paragraph("--- 表格 " + (tableCount + 1) + " ---");
                        if (font != null) {
                            tableTitle.setFont(font);
                        }
                        pdfDocument.add(tableTitle);
                        
                        for (XWPFTableRow row : table.getRows()) {
                            StringBuilder rowText = new StringBuilder();
                            for (XWPFTableCell cell : row.getTableCells()) {
                                if (rowText.length() > 0) {
                                    rowText.append(" | ");
                                }
                                String cellText = cell.getText();
                                rowText.append(cellText != null ? cellText : "");
                            }
                            if (rowText.length() > 0) {
                                Paragraph tableParagraph = new Paragraph(rowText.toString());
                                if (font != null) {
                                    tableParagraph.setFont(font);
                                }
                                pdfDocument.add(tableParagraph);
                            }
                        }
                        tableCount++;
                    } catch (Exception e) {
                        System.err.println("添加表格失败: " + e.getMessage());
                        // 继续处理其他表格
                    }
                }
                
                System.out.println("成功添加 " + tableCount + " 个表格");
                
                // 如果没有任何内容，添加一个默认段落
                if (paragraphCount == 0 && tableCount == 0) {
                    Paragraph defaultParagraph = new Paragraph("文档内容为空或无法解析");
                    if (font != null) {
                        defaultParagraph.setFont(font);
                    }
                    pdfDocument.add(defaultParagraph);
                }
                
                System.out.println("✓ PDF生成完成，大小: " + pdfOutputStream.size() + " bytes");
                
                return pdfOutputStream.toByteArray();
            }
        } catch (Exception e) {
            System.err.println("PDF生成失败: " + e.getMessage());
            e.printStackTrace();
            throw e;
        }
    }

    /**
     * 创建PDF段落，保持Word段落的格式
     */
    private Paragraph createPdfParagraph(XWPFParagraph wordParagraph, PdfFont normalFont, PdfFont boldFont) {
        String text = wordParagraph.getText();
        if (text == null || text.trim().isEmpty()) {
            return null;
        }
        
        Paragraph pdfParagraph = new Paragraph();
        
        // 处理段落中的runs（保持格式）
        List<XWPFRun> runs = wordParagraph.getRuns();
        if (runs.isEmpty()) {
            // 如果没有runs，使用段落文本
            pdfParagraph.add(text);
            if (normalFont != null) {
                pdfParagraph.setFont(normalFont);
            }
        } else {
            // 处理每个run的格式
            for (XWPFRun run : runs) {
                String runText = run.getText(0);
                if (runText != null && !runText.isEmpty()) {
                    com.itextpdf.layout.element.Text textElement = new com.itextpdf.layout.element.Text(runText);
                    
                    // 设置字体
                    if (run.isBold() && boldFont != null) {
                        textElement.setFont(boldFont);
                        textElement.setBold();
                    } else if (normalFont != null) {
                        textElement.setFont(normalFont);
                    }
                    
                    // 设置斜体
                    if (run.isItalic()) {
                        textElement.setItalic();
                    }
                    
                    // 设置字体大小
                    textElement.setFontSize(12); // 默认字体大小
                    
                    // 设置颜色（如果有）
                    String color = run.getColor();
                    if (color != null && !color.equals("auto")) {
                        try {
                            int rgb = Integer.parseInt(color, 16);
                            int r = (rgb >> 16) & 0xFF;
                            int g = (rgb >> 8) & 0xFF;
                            int b = rgb & 0xFF;
                            textElement.setFontColor(new DeviceRgb(r, g, b));
                        } catch (Exception e) {
                            // 颜色解析失败，使用默认颜色
                        }
                    }
                    
                    pdfParagraph.add(textElement);
                }
            }
        }
        
        // 设置段落对齐方式
        switch (wordParagraph.getAlignment()) {
            case CENTER:
                pdfParagraph.setTextAlignment(TextAlignment.CENTER);
                break;
            case RIGHT:
                pdfParagraph.setTextAlignment(TextAlignment.RIGHT);
                break;
            case BOTH:
                pdfParagraph.setTextAlignment(TextAlignment.JUSTIFIED);
                break;
            default:
                pdfParagraph.setTextAlignment(TextAlignment.LEFT);
                break;
        }
        
        return pdfParagraph;
    }

    /**
     * 创建PDF表格，保持Word表格的结构
     */
    private Table createPdfTable(XWPFTable wordTable, PdfFont normalFont, PdfFont boldFont) {
        List<XWPFTableRow> rows = wordTable.getRows();
        if (rows.isEmpty()) {
            return null;
        }
        
        // 计算列数（取第一行的列数）
        int numColumns = rows.get(0).getTableCells().size();
        Table pdfTable = new Table(UnitValue.createPercentArray(numColumns));
        pdfTable.setWidth(UnitValue.createPercentValue(100));
        
        // 添加表格边框
        pdfTable.setBorder(new SolidBorder(1));
        
        // 处理每一行
        for (int rowIndex = 0; rowIndex < rows.size(); rowIndex++) {
            XWPFTableRow wordRow = rows.get(rowIndex);
            List<XWPFTableCell> cells = wordRow.getTableCells();
            
            for (int cellIndex = 0; cellIndex < cells.size(); cellIndex++) {
                XWPFTableCell wordCell = cells.get(cellIndex);
                Cell pdfCell = new Cell();
                
                // 设置单元格边框
                pdfCell.setBorder(new SolidBorder(1));
                
                // 处理单元格内容
                StringBuilder cellText = new StringBuilder();
                for (XWPFParagraph cellParagraph : wordCell.getParagraphs()) {
                    String paragraphText = cellParagraph.getText();
                    if (paragraphText != null && !paragraphText.trim().isEmpty()) {
                        if (cellText.length() > 0) {
                            cellText.append("\n");
                        }
                        cellText.append(paragraphText);
                    }
                }
                
                // 创建单元格段落
                Paragraph cellPara = new Paragraph(cellText.toString());
                if (normalFont != null) {
                    cellPara.setFont(normalFont);
                }
                
                // 第一行通常是表头，设置为粗体
                if (rowIndex == 0 && boldFont != null) {
                    cellPara.setFont(boldFont);
                    cellPara.setBold();
                    pdfCell.setBackgroundColor(new DeviceRgb(240, 240, 240)); // 浅灰色背景
                }
                
                cellPara.setFontSize(10);
                pdfCell.add(cellPara);
                pdfTable.addCell(pdfCell);
            }
        }
        
        System.out.println("创建表格: " + rows.size() + " 行 x " + numColumns + " 列");
        return pdfTable;
    }

    /**
     * 创建支持中文的PDF字体
     */
    private PdfFont createFont() {
        try {
            // 尝试使用系统中文字体
            return PdfFontFactory.createFont("STSong-Light", "UniGB-UCS2-H");
        } catch (Exception e1) {
            try {
                // 备选方案：使用标准字体
                return PdfFontFactory.createFont(StandardFonts.HELVETICA);
            } catch (Exception e2) {
                System.err.println("创建字体失败: " + e2.getMessage());
                return null;
            }
        }
    }

    /**
     * 创建粗体字体
     */
    private PdfFont createBoldFont() {
        try {
            // 尝试使用系统中文粗体字体
            return PdfFontFactory.createFont("STSong-Light", "UniGB-UCS2-H");
        } catch (Exception e1) {
            try {
                // 备选方案：使用标准粗体字体
                return PdfFontFactory.createFont(StandardFonts.HELVETICA_BOLD);
            } catch (Exception e2) {
                System.err.println("创建粗体字体失败: " + e2.getMessage());
                return createFont(); // 回退到普通字体
            }
        }
    }

    /**
     * 从XWPFPicture创建PDF图片
     */
    private Image createPdfImageFromXWPFPicture(XWPFPicture picture) throws Exception {
        try {
            // 获取图片数据
            byte[] imageData = picture.getPictureData().getData();
            
            if (imageData == null || imageData.length == 0) {
                throw new Exception("图片数据为空");
            }
            
            // 创建iText图片
            ImageData imageDataObj = ImageDataFactory.create(imageData);
            Image pdfImage = new Image(imageDataObj);
            
            // 设置图片大小和对齐方式
            pdfImage.setAutoScale(true);
            pdfImage.setMaxWidth(400); // 最大宽度400像素
            pdfImage.setMaxHeight(300); // 最大高度300像素
            pdfImage.setHorizontalAlignment(HorizontalAlignment.LEFT);
            
            return pdfImage;
            
        } catch (Exception e) {
            System.err.println("创建PDF图片失败: " + e.getMessage());
            throw e;
        }
    }

    /**
     * 创建增强版PDF段落，更好地保持格式
     */
    private Paragraph createEnhancedPdfParagraph(XWPFParagraph wordParagraph, PdfFont normalFont, PdfFont boldFont) {
        String text = wordParagraph.getText();
        if (text == null || text.trim().isEmpty()) {
            return null;
        }
        
        Paragraph pdfParagraph = new Paragraph();
        
        // 处理段落中的runs（保持格式）
        List<XWPFRun> runs = wordParagraph.getRuns();
        if (runs.isEmpty()) {
            // 如果没有runs，使用段落文本
            pdfParagraph.add(text);
            if (normalFont != null) {
                pdfParagraph.setFont(normalFont);
            }
        } else {
            // 处理每个run的格式
            for (XWPFRun run : runs) {
                String runText = run.getText(0);
                if (runText != null && !runText.isEmpty()) {
                    com.itextpdf.layout.element.Text textElement = new com.itextpdf.layout.element.Text(runText);
                    
                    // 设置字体
                    if (run.isBold() && boldFont != null) {
                        textElement.setFont(boldFont);
                        textElement.setBold();
                    } else if (normalFont != null) {
                        textElement.setFont(normalFont);
                    }
                    
                    // 设置斜体
                    if (run.isItalic()) {
                        textElement.setItalic();
                    }
                    
                    // 设置下划线
                    if (run.getUnderline() != null) {
                        textElement.setUnderline();
                    }
                    
                    // 设置字体大小
                    @SuppressWarnings("deprecation")
                    int fontSize = run.getFontSize();
                    if (fontSize > 0) {
                        textElement.setFontSize(fontSize);
                    } else {
                        textElement.setFontSize(12); // 默认字体大小
                    }
                    
                    // 设置颜色（如果有）
                    String color = run.getColor();
                    if (color != null && !color.equals("auto") && !color.isEmpty()) {
                        try {
                            int rgb = Integer.parseInt(color, 16);
                            int r = (rgb >> 16) & 0xFF;
                            int g = (rgb >> 8) & 0xFF;
                            int b = rgb & 0xFF;
                            textElement.setFontColor(new DeviceRgb(r, g, b));
                        } catch (Exception e) {
                            // 颜色解析失败，使用默认颜色
                        }
                    }
                    
                    pdfParagraph.add(textElement);
                }
            }
        }
        
        // 设置段落对齐方式
        switch (wordParagraph.getAlignment()) {
            case CENTER:
                pdfParagraph.setTextAlignment(TextAlignment.CENTER);
                break;
            case RIGHT:
                pdfParagraph.setTextAlignment(TextAlignment.RIGHT);
                break;
            case BOTH:
                pdfParagraph.setTextAlignment(TextAlignment.JUSTIFIED);
                break;
            default:
                pdfParagraph.setTextAlignment(TextAlignment.LEFT);
                break;
        }
        
        return pdfParagraph;
    }

    /**
     * 创建增强版PDF表格，更好地保持格式
     */
    private Table createEnhancedPdfTable(XWPFTable wordTable, PdfFont normalFont, PdfFont boldFont) {
        List<XWPFTableRow> rows = wordTable.getRows();
        if (rows.isEmpty()) {
            return null;
        }
        
        // 计算列数（取第一行的列数）
        int numColumns = rows.get(0).getTableCells().size();
        Table pdfTable = new Table(UnitValue.createPercentArray(numColumns));
        pdfTable.setWidth(UnitValue.createPercentValue(100));
        
        // 添加表格边框
        pdfTable.setBorder(new SolidBorder(1));
        
        // 处理每一行
        for (int rowIndex = 0; rowIndex < rows.size(); rowIndex++) {
            XWPFTableRow wordRow = rows.get(rowIndex);
            List<XWPFTableCell> cells = wordRow.getTableCells();
            
            for (int cellIndex = 0; cellIndex < cells.size(); cellIndex++) {
                XWPFTableCell wordCell = cells.get(cellIndex);
                Cell pdfCell = new Cell();
                
                // 设置单元格边框
                pdfCell.setBorder(new SolidBorder(1));
                
                // 处理单元格内容，保持格式
                for (XWPFParagraph cellParagraph : wordCell.getParagraphs()) {
                    String paragraphText = cellParagraph.getText();
                    if (paragraphText != null && !paragraphText.trim().isEmpty()) {
                        Paragraph cellPara = createEnhancedPdfParagraph(cellParagraph, normalFont, boldFont);
                        if (cellPara != null) {
                            // 第一行通常是表头，设置为粗体和灰色背景
                            if (rowIndex == 0) {
                                if (boldFont != null) {
                                    cellPara.setFont(boldFont);
                                    cellPara.setBold();
                                }
                                pdfCell.setBackgroundColor(new DeviceRgb(240, 240, 240)); // 浅灰色背景
                            }
                            
                            cellPara.setFontSize(10);
                            pdfCell.add(cellPara);
                        }
                    }
                }
                
                // 如果单元格没有内容，添加空白段落
                if (pdfCell.getChildren().isEmpty()) {
                    Paragraph emptyPara = new Paragraph(" ");
                    if (normalFont != null) {
                        emptyPara.setFont(normalFont);
                    }
                    pdfCell.add(emptyPara);
                }
                
                pdfTable.addCell(pdfCell);
            }
        }
        
        System.out.println("创建增强版表格: " + rows.size() + " 行 x " + numColumns + " 列");
        return pdfTable;
    }

    /**
     * 测试LibreOffice连接
     */
    public boolean testLibreOfficeConnection() {
        return libreOfficeService.testLibreOfficeConnection();
    }

}
