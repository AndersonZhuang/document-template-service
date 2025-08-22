package diit.service.document_template_service.config;

import org.springframework.boot.context.properties.ConfigurationProperties;
import org.springframework.context.annotation.Configuration;

/**
 * Office配置类
 */
@Configuration
@ConfigurationProperties(prefix = "office")
public class OfficeConfig {
    
    private boolean enableCom = true; // 是否启用COM接口
    private boolean enableDocuments4j = true; // 是否启用documents4j
    private String wordExecutablePath = ""; // Word可执行文件路径（可选）
    private int comTimeout = 30; // COM接口超时时间（秒）
    
    /**
     * 检查当前系统是否支持COM接口
     */
    public boolean isComSupported() {
        String osName = System.getProperty("os.name").toLowerCase();
        return osName.contains("windows") && enableCom;
    }
    
    /**
     * 检查系统是否安装了Microsoft Office
     */
    public boolean isOfficeInstalled() {
        if (!isComSupported()) {
            return false;
        }
        
        try {
            // 尝试检测Word应用程序
            ProcessBuilder pb = new ProcessBuilder("reg", "query", 
                "HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Office", "/s");
            Process process = pb.start();
            int exitCode = process.waitFor();
            return exitCode == 0;
        } catch (Exception e) {
            System.out.println("检测Office安装状态失败: " + e.getMessage());
            return false;
        }
    }
    
    // Getter and Setter methods
    public boolean isEnableCom() {
        return enableCom;
    }
    
    public void setEnableCom(boolean enableCom) {
        this.enableCom = enableCom;
    }
    
    public boolean isEnableDocuments4j() {
        return enableDocuments4j;
    }
    
    public void setEnableDocuments4j(boolean enableDocuments4j) {
        this.enableDocuments4j = enableDocuments4j;
    }
    
    public String getWordExecutablePath() {
        return wordExecutablePath;
    }
    
    public void setWordExecutablePath(String wordExecutablePath) {
        this.wordExecutablePath = wordExecutablePath;
    }
    
    public int getComTimeout() {
        return comTimeout;
    }
    
    public void setComTimeout(int comTimeout) {
        this.comTimeout = comTimeout;
    }
}
