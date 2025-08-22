package diit.service.document_template_service.service;

import org.springframework.stereotype.Service;
import org.springframework.beans.factory.annotation.Autowired;
import diit.service.document_template_service.config.FileOutputConfig;

import java.io.*;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.concurrent.TimeUnit;

/**
 * LibreOffice服务类
 * 使用命令行方式实现高质量的文档转换功能
 */
@Service
public class LibreOfficeService {

    @Autowired
    private FileOutputConfig fileOutputConfig;

    private static final String LIBREOFFICE_PATH_MAC = "/Applications/LibreOffice.app/Contents/MacOS/soffice";
    private static final String LIBREOFFICE_PATH_LINUX = "/usr/bin/libreoffice";
    private static final String LIBREOFFICE_PATH_WINDOWS = "C:\\Program Files\\LibreOffice\\program\\soffice.exe";
    
    private static final int CONVERSION_TIMEOUT = 120; // 120秒超时

    /**
     * 检查LibreOffice是否可用
     */
    public boolean isLibreOfficeAvailable() {
        String osName = System.getProperty("os.name").toLowerCase();
        String libreOfficePath = getLibreOfficePath(osName);
        
        if (libreOfficePath == null) {
            return false;
        }
        
        File libreOfficeFile = new File(libreOfficePath);
        return libreOfficeFile.exists() && libreOfficeFile.canExecute();
    }

    /**
     * 获取LibreOffice可执行文件路径
     */
    private String getLibreOfficePath(String osName) {
        if (osName.contains("mac")) {
            // 检查多个可能的macOS路径
            String[] macPaths = {
                "/Applications/LibreOffice.app/Contents/MacOS/soffice",
                "/usr/bin/libreoffice",
                "/usr/bin/soffice"
            };
            
            for (String path : macPaths) {
                File file = new File(path);
                if (file.exists() && file.canExecute()) {
                    System.out.println("找到LibreOffice路径: " + path);
                    return path;
                }
            }
            
            // 如果标准路径都不存在，尝试在PATH中查找
            try {
                ProcessBuilder pb = new ProcessBuilder("which", "soffice");
                Process process = pb.start();
                if (process.waitFor(5, TimeUnit.SECONDS)) {
                    try (BufferedReader reader = new BufferedReader(
                            new InputStreamReader(process.getInputStream()))) {
                        String path = reader.readLine();
                        if (path != null && !path.trim().isEmpty()) {
                            System.out.println("在PATH中找到LibreOffice: " + path);
                            return path.trim();
                        }
                    }
                }
            } catch (Exception e) {
                System.out.println("在PATH中查找LibreOffice失败: " + e.getMessage());
            }
            
            return null;
        } else if (osName.contains("linux")) {
            return LIBREOFFICE_PATH_LINUX;
        } else if (osName.contains("windows")) {
            return LIBREOFFICE_PATH_WINDOWS;
        }
        return null;
    }

    /**
     * 使用LibreOffice命令行工具转换Word文档为PDF
     */
    public byte[] convertWordToPdfWithLibreOffice(byte[] wordData) throws Exception {
        System.out.println("=== 开始使用LibreOffice命令行工具转换Word转PDF ===");
        
        // 检查LibreOffice是否可用
        if (!isLibreOfficeAvailable()) {
            throw new Exception("LibreOffice不可用，请确保已安装LibreOffice");
        }

        // 创建临时文件
        Path tempWordFile = fileOutputConfig.generateTempFilePath("libreoffice_word", "docx");
        Path tempPdfFile = fileOutputConfig.generateTempFilePath("libreoffice_pdf", "pdf");
        
        try {
            // 写入Word数据到临时文件
            Files.write(tempWordFile, wordData);
            
            // 使用命令行工具转换
            boolean success = convertDocumentWithCommandLine(tempWordFile.toString(), tempPdfFile.toString());
            
            if (success && Files.exists(tempPdfFile) && Files.size(tempPdfFile) > 0) {
                byte[] pdfData = Files.readAllBytes(tempPdfFile);
                System.out.println("✓ LibreOffice命令行工具转换成功，PDF大小: " + pdfData.length + " bytes");
                return pdfData;
            } else {
                throw new Exception("LibreOffice转换失败或生成的PDF文件无效");
            }
            
        } finally {
            // 清理临时文件
            fileOutputConfig.cleanupTempFile(tempWordFile);
            fileOutputConfig.cleanupTempFile(tempPdfFile);
        }
    }

    /**
     * 使用LibreOffice命令行工具转换Word文件为PDF（从文件路径读取）
     */
    public byte[] convertWordFileToPdf(Path wordFilePath) throws Exception {
        System.out.println("=== 开始使用LibreOffice命令行工具转换Word文件转PDF ===");
        System.out.println("输入Word文件: " + wordFilePath);
        System.out.println("Word文件存在: " + Files.exists(wordFilePath));
        if (Files.exists(wordFilePath)) {
            System.out.println("Word文件大小: " + Files.size(wordFilePath) + " bytes");
        }
        
        // 检查LibreOffice是否可用
        if (!isLibreOfficeAvailable()) {
            throw new Exception("LibreOffice不可用，请确保已安装LibreOffice");
        }

        // 检查输入文件是否存在
        if (!Files.exists(wordFilePath)) {
            throw new Exception("输入的Word文件不存在: " + wordFilePath);
        }

        // 创建临时PDF文件路径
        Path tempPdfFile = fileOutputConfig.generateTempFilePath("libreoffice_pdf", "pdf");
        System.out.println("临时PDF文件路径: " + tempPdfFile);
        
        try {
            // 使用命令行工具转换
            System.out.println("开始执行LibreOffice命令行转换...");
            boolean success = convertDocumentWithCommandLine(wordFilePath.toString(), tempPdfFile.toString());
            System.out.println("LibreOffice命令行转换结果: " + success);
            
            if (success && Files.exists(tempPdfFile) && Files.size(tempPdfFile) > 0) {
                byte[] pdfData = Files.readAllBytes(tempPdfFile);
                System.out.println("✓ LibreOffice命令行工具转换成功，PDF大小: " + pdfData.length + " bytes");
                System.out.println("临时PDF文件路径: " + tempPdfFile);
                System.out.println("临时PDF文件存在: " + Files.exists(tempPdfFile));
                
                // 在读取数据后再清理临时文件
                System.out.println("清理临时PDF文件: " + tempPdfFile);
                fileOutputConfig.cleanupTempFile(tempPdfFile);
                
                return pdfData;
            } else {
                System.out.println("❌ LibreOffice转换失败或生成的PDF文件无效");
                System.out.println("转换成功标志: " + success);
                System.out.println("临时PDF文件存在: " + Files.exists(tempPdfFile));
                if (Files.exists(tempPdfFile)) {
                    System.out.println("临时PDF文件大小: " + Files.size(tempPdfFile) + " bytes");
                }
                throw new Exception("LibreOffice转换失败或生成的PDF文件无效");
            }
            
        } catch (Exception e) {
            // 发生异常时也要清理临时文件
            if (Files.exists(tempPdfFile)) {
                System.out.println("异常情况下清理临时PDF文件: " + tempPdfFile);
                fileOutputConfig.cleanupTempFile(tempPdfFile);
            }
            throw e;
        }
    }

    /**
     * 使用命令行工具转换文档
     */
    private boolean convertDocumentWithCommandLine(String inputPath, String outputPath) throws Exception {
        String osName = System.getProperty("os.name").toLowerCase();
        String libreOfficePath = getLibreOfficePath(osName);
        
        Process process = null;
        try {
            // 获取绝对路径，避免相对路径问题
            String absoluteInputPath = new File(inputPath).getAbsolutePath();
            String absoluteOutputDir = new File(outputPath).getParent();
            
            System.out.println("绝对输入路径: " + absoluteInputPath);
            System.out.println("绝对输出目录: " + absoluteOutputDir);
            
            // 构建命令
            ProcessBuilder pb;
            if (osName.contains("windows")) {
                // Windows命令
                pb = new ProcessBuilder(
                    libreOfficePath,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", absoluteOutputDir,
                    absoluteInputPath
                );
            } else {
                // macOS和Linux命令
                pb = new ProcessBuilder(
                    libreOfficePath,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", absoluteOutputDir,
                    absoluteInputPath
                );
            }
            
            // 不设置工作目录，使用系统默认
            // pb.directory(new File(inputPath).getParentFile());
            
            // 重定向错误流
            pb.redirectErrorStream(true);
            
            System.out.println("执行LibreOffice转换命令...");
            System.out.println("输入文件: " + absoluteInputPath);
            System.out.println("输出目录: " + absoluteOutputDir);
            System.out.println("LibreOffice路径: " + libreOfficePath);
            
            // 启动进程
            process = pb.start();
            
            // 读取输出
            StringBuilder output = new StringBuilder();
            try (BufferedReader reader = new BufferedReader(
                    new InputStreamReader(process.getInputStream(), "UTF-8"))) {
                String line;
                while ((line = reader.readLine()) != null) {
                    output.append(line).append("\n");
                    System.out.println("LibreOffice输出: " + line);
                }
            }
            
            // 等待进程完成，设置超时
            boolean completed = process.waitFor(CONVERSION_TIMEOUT, TimeUnit.SECONDS);
            
            if (!completed) {
                System.err.println("❌ LibreOffice转换超时，强制终止进程");
                process.destroyForcibly();
                
                // 等待进程完全终止
                if (process.isAlive()) {
                    Thread.sleep(2000); // 等待2秒
                    if (process.isAlive()) {
                        process.destroyForcibly();
                    }
                }
                
                throw new Exception("LibreOffice转换超时");
            }
            
            int exitCode = process.exitValue();
            System.out.println("LibreOffice进程退出码: " + exitCode);
            
            if (exitCode == 0) {
                // 检查输出文件
                String inputFileName = new File(absoluteInputPath).getName();
                String baseName = inputFileName.substring(0, inputFileName.lastIndexOf('.'));
                String expectedPdfName = baseName + ".pdf";
                Path actualPdfPath = Paths.get(absoluteOutputDir, expectedPdfName);
                
                System.out.println("检查生成的PDF文件: " + actualPdfPath);
                
                if (Files.exists(actualPdfPath)) {
                    // 将生成的文件移动到目标位置
                    Files.move(actualPdfPath, Paths.get(outputPath), java.nio.file.StandardCopyOption.REPLACE_EXISTING);
                    System.out.println("PDF文件生成成功: " + outputPath);
                    return true;
                } else {
                    throw new Exception("LibreOffice未生成预期的PDF文件: " + expectedPdfName);
                }
            } else {
                throw new Exception("LibreOffice转换失败，退出码: " + exitCode + 
                    "\n输出: " + output.toString());
            }
            
        } catch (Exception e) {
            System.err.println("LibreOffice命令行转换失败: " + e.getMessage());
            e.printStackTrace();
            
            // 如果进程还在运行，强制终止
            if (process != null && process.isAlive()) {
                System.err.println("强制终止LibreOffice进程");
                process.destroyForcibly();
            }
            
            return false;
        } finally {
            // 确保进程被清理
            if (process != null && process.isAlive()) {
                System.err.println("清理LibreOffice进程");
                process.destroyForcibly();
            }
        }
    }

    /**
     * 获取LibreOffice版本信息
     */
    public String getLibreOfficeVersion() {
        try {
            if (!isLibreOfficeAvailable()) {
                return "LibreOffice未安装";
            }
            
            String osName = System.getProperty("os.name").toLowerCase();
            String libreOfficePath = getLibreOfficePath(osName);
            
            // 在macOS上避免使用--version参数，因为它会导致进程卡住
            if (osName.contains("mac")) {
                return "LibreOffice已安装 (macOS版本，避免版本检测)";
            }
            
            // 只在Linux和Windows上使用--version
            ProcessBuilder pb = new ProcessBuilder(libreOfficePath, "--version");
            Process process = pb.start();
            
            // 设置超时，避免卡住
            if (process.waitFor(5, TimeUnit.SECONDS)) {
                try (BufferedReader reader = new BufferedReader(
                        new InputStreamReader(process.getInputStream()))) {
                    String version = reader.readLine();
                    if (version != null) {
                        return version.trim();
                    }
                }
            } else {
                // 超时，强制终止进程
                process.destroyForcibly();
                return "版本检测超时";
            }
            
            return "版本信息获取失败";
            
        } catch (Exception e) {
            return "版本信息获取失败: " + e.getMessage();
        }
    }

    /**
     * 测试LibreOffice转换功能
     */
    public boolean testLibreOfficeConversion() {
        try {
            System.out.println("=== 测试LibreOffice转换功能 ===");
            
            // 检查LibreOffice是否可用
            if (!isLibreOfficeAvailable()) {
                System.out.println("❌ LibreOffice不可用");
                return false;
            }
            
            // 获取版本信息
            String version = getLibreOfficeVersion();
            System.out.println("✓ LibreOffice版本: " + version);
            
            // 创建测试文档
            String testContent = "这是一个测试文档，用于验证LibreOffice转换功能。\n\n" +
                               "包含中文内容：\n" +
                               "• 项目名称：文档模板服务\n" +
                               "• 功能：Word转PDF\n" +
                               "• 技术：LibreOffice命令行工具\n\n" +
                               "测试时间：" + java.time.LocalDateTime.now();
            
            // 生成测试Word文档（这里简化处理，实际应该使用POI生成）
            Path testWordFile = fileOutputConfig.generateTempFilePath("test_libreoffice", "docx");
            Path testPdfFile = fileOutputConfig.generateTempFilePath("test_libreoffice", "pdf");
            
            try {
                // 写入测试内容（这里简化，实际应该生成真正的Word文档）
                Files.write(testWordFile, testContent.getBytes("UTF-8"));
                
                // 尝试转换
                boolean success = convertDocumentWithCommandLine(testWordFile.toString(), testPdfFile.toString());
                
                if (success) {
                    System.out.println("✓ LibreOffice转换测试成功");
                    return true;
                } else {
                    System.out.println("❌ LibreOffice转换测试失败");
                    return false;
                }
                
            } finally {
                // 清理测试文件
                fileOutputConfig.cleanupTempFile(testWordFile);
                fileOutputConfig.cleanupTempFile(testPdfFile);
            }
            
        } catch (Exception e) {
            System.err.println("LibreOffice转换测试失败: " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }

    /**
     * 测试LibreOffice连接和基本功能
     */
    public boolean testLibreOfficeConnection() {
        try {
            System.out.println("=== 测试LibreOffice连接 ===");
            
            if (!isLibreOfficeAvailable()) {
                System.out.println("❌ LibreOffice不可用");
                return false;
            }
            
            String osName = System.getProperty("os.name").toLowerCase();
            String libreOfficePath = getLibreOfficePath(osName);
            
            System.out.println("LibreOffice路径: " + libreOfficePath);
            
            // 在macOS上避免使用--version参数，因为它会导致进程卡住
            if (osName.contains("mac")) {
                System.out.println("✓ macOS系统，跳过版本检测（避免进程卡住）");
                System.out.println("✓ LibreOffice连接测试成功");
                return true;
            }
            
            // 测试版本信息（仅Linux和Windows）
            ProcessBuilder versionPb = new ProcessBuilder(libreOfficePath, "--version");
            Process versionProcess = versionPb.start();
            
            StringBuilder versionOutput = new StringBuilder();
            try (BufferedReader reader = new BufferedReader(
                    new InputStreamReader(versionProcess.getInputStream()))) {
                String line;
                while ((line = reader.readLine()) != null) {
                    versionOutput.append(line).append("\n");
                }
            }
            
            boolean versionCompleted = versionProcess.waitFor(10, TimeUnit.SECONDS);
            if (!versionCompleted) {
                versionProcess.destroyForcibly();
                System.out.println("❌ LibreOffice版本检查超时");
                return false;
            }
            
            int versionExitCode = versionProcess.exitValue();
            if (versionExitCode == 0) {
                System.out.println("✓ LibreOffice版本检查成功");
                System.out.println("版本信息: " + versionOutput.toString().trim());
            } else {
                System.out.println("❌ LibreOffice版本检查失败，退出码: " + versionExitCode);
                return false;
            }
            
            // 测试帮助信息
            ProcessBuilder helpPb = new ProcessBuilder(libreOfficePath, "--help");
            Process helpProcess = helpPb.start();
            
            boolean helpCompleted = helpProcess.waitFor(10, TimeUnit.SECONDS);
            if (!helpCompleted) {
                helpProcess.destroyForcibly();
                System.out.println("❌ LibreOffice帮助检查超时");
                return false;
            }
            
            int helpExitCode = helpProcess.exitValue();
            if (helpExitCode == 0) {
                System.out.println("✓ LibreOffice帮助检查成功");
            } else {
                System.out.println("❌ LibreOffice帮助检查失败，退出码: " + helpExitCode);
                return false;
            }
            
            System.out.println("✓ LibreOffice连接测试成功");
            return true;
            
        } catch (Exception e) {
            System.err.println("LibreOffice连接测试失败: " + e.getMessage());
            e.printStackTrace();
            return false;
        }
    }
}
