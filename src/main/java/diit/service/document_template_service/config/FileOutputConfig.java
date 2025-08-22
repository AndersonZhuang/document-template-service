package diit.service.document_template_service.config;

import org.springframework.boot.context.properties.ConfigurationProperties;
import org.springframework.context.annotation.Configuration;

import javax.annotation.PostConstruct;
import java.io.File;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.Files;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;

/**
 * 文件输出配置类
 */
@Configuration
@ConfigurationProperties(prefix = "file-output")
public class FileOutputConfig {
    
    private String baseDirectory = "./output";
    private String wordDirectory = "word";
    private String pdfDirectory = "pdf";
    private String tempDirectory = "temp";
    private boolean autoCreateDirectories = true;
    private String timestampFormat = "yyyyMMdd_HHmmss";
    private boolean keepTempFiles = false;
    
    /**
     * 初始化配置，创建必要的目录
     */
    @PostConstruct
    public void init() {
        if (autoCreateDirectories) {
            createDirectoriesIfNotExists();
        }
    }
    
    /**
     * 创建所有必要的目录
     */
    private void createDirectoriesIfNotExists() {
        try {
            Files.createDirectories(getBaseDirectoryPath());
            Files.createDirectories(getWordDirectoryPath());
            Files.createDirectories(getPdfDirectoryPath());
            Files.createDirectories(getTempDirectoryPath());
            System.out.println("✓ 文件输出目录初始化完成");
            System.out.println("  - 基础目录: " + getBaseDirectoryPath().toAbsolutePath());
            System.out.println("  - Word目录: " + getWordDirectoryPath().toAbsolutePath());
            System.out.println("  - PDF目录: " + getPdfDirectoryPath().toAbsolutePath());
            System.out.println("  - 临时目录: " + getTempDirectoryPath().toAbsolutePath());
        } catch (Exception e) {
            System.err.println("创建输出目录失败: " + e.getMessage());
            throw new RuntimeException("无法创建文件输出目录", e);
        }
    }
    
    /**
     * 获取基础目录路径
     */
    public Path getBaseDirectoryPath() {
        return resolveDirectory(baseDirectory);
    }
    
    /**
     * 获取Word文件输出目录路径
     */
    public Path getWordDirectoryPath() {
        return getBaseDirectoryPath().resolve(wordDirectory);
    }
    
    /**
     * 获取PDF文件输出目录路径
     */
    public Path getPdfDirectoryPath() {
        return getBaseDirectoryPath().resolve(pdfDirectory);
    }
    
    /**
     * 获取临时文件目录路径
     */
    public Path getTempDirectoryPath() {
        return getBaseDirectoryPath().resolve(tempDirectory);
    }
    
    /**
     * 解析目录路径（支持相对路径和绝对路径）
     */
    private Path resolveDirectory(String directory) {
        Path path = Paths.get(directory);
        if (path.isAbsolute()) {
            return path;
        } else {
            // 相对路径：相对于jar包所在目录或工作目录
            String jarLocation = getJarLocation();
            if (jarLocation != null) {
                return Paths.get(jarLocation).getParent().resolve(directory);
            } else {
                return Paths.get(System.getProperty("user.dir")).resolve(directory);
            }
        }
    }
    
    /**
     * 获取jar包所在位置
     */
    private String getJarLocation() {
        try {
            String jarPath = this.getClass().getProtectionDomain().getCodeSource().getLocation().toURI().getPath();
            if (jarPath.endsWith(".jar")) {
                return jarPath;
            }
        } catch (Exception e) {
            // 开发环境或其他情况，忽略错误
        }
        return null;
    }
    
    /**
     * 生成带时间戳的文件名
     */
    public String generateTimestampedFilename(String prefix, String extension) {
        String timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern(timestampFormat));
        return prefix + "_" + timestamp + "." + extension;
    }
    
    /**
     * 生成Word文件完整路径
     */
    public Path generateWordFilePath(String prefix) {
        String filename = generateTimestampedFilename(prefix, "docx");
        return getWordDirectoryPath().resolve(filename);
    }
    
    /**
     * 生成自定义名称的Word文件完整路径
     */
    public Path generateCustomWordFilePath(String fileName) {
        String filename = fileName + ".docx";
        return getWordDirectoryPath().resolve(filename);
    }
    
    /**
     * 生成PDF文件完整路径
     */
    public Path generatePdfFilePath(String prefix) {
        String filename = generateTimestampedFilename(prefix, "pdf");
        return getPdfDirectoryPath().resolve(filename);
    }
    
    /**
     * 生成自定义名称的PDF文件完整路径
     */
    public Path generateCustomPdfFilePath(String fileName) {
        String filename = fileName + ".pdf";
        return getPdfDirectoryPath().resolve(filename);
    }
    
    /**
     * 生成临时文件路径
     */
    public Path generateTempFilePath(String prefix, String extension) {
        String filename = generateTimestampedFilename(prefix, extension);
        return getTempDirectoryPath().resolve(filename);
    }
    
    /**
     * 清理临时文件（如果配置为不保留）
     */
    public void cleanupTempFile(Path tempFile) {
        if (!keepTempFiles && tempFile != null) {
            try {
                Files.deleteIfExists(tempFile);
                System.out.println("✓ 清理临时文件: " + tempFile.getFileName());
            } catch (Exception e) {
                System.err.println("清理临时文件失败: " + e.getMessage());
            }
        }
    }
    
    /**
     * 检查目录是否可写
     */
    public boolean isDirectoryWritable(Path directory) {
        try {
            if (!Files.exists(directory)) {
                Files.createDirectories(directory);
            }
            return Files.isWritable(directory);
        } catch (Exception e) {
            return false;
        }
    }
    
    // Getter and Setter methods
    public String getBaseDirectory() {
        return baseDirectory;
    }
    
    public void setBaseDirectory(String baseDirectory) {
        this.baseDirectory = baseDirectory;
    }
    
    public String getWordDirectory() {
        return wordDirectory;
    }
    
    public void setWordDirectory(String wordDirectory) {
        this.wordDirectory = wordDirectory;
    }
    
    public String getPdfDirectory() {
        return pdfDirectory;
    }
    
    public void setPdfDirectory(String pdfDirectory) {
        this.pdfDirectory = pdfDirectory;
    }
    
    public String getTempDirectory() {
        return tempDirectory;
    }
    
    public void setTempDirectory(String tempDirectory) {
        this.tempDirectory = tempDirectory;
    }
    
    public boolean isAutoCreateDirectories() {
        return autoCreateDirectories;
    }
    
    public void setAutoCreateDirectories(boolean autoCreateDirectories) {
        this.autoCreateDirectories = autoCreateDirectories;
    }
    
    public String getTimestampFormat() {
        return timestampFormat;
    }
    
    public void setTimestampFormat(String timestampFormat) {
        this.timestampFormat = timestampFormat;
    }
    
    public boolean isKeepTempFiles() {
        return keepTempFiles;
    }
    
    public void setKeepTempFiles(boolean keepTempFiles) {
        this.keepTempFiles = keepTempFiles;
    }
}
