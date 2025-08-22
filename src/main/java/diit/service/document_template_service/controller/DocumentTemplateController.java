package diit.service.document_template_service.controller;

import diit.service.document_template_service.service.DocumentTemplateService;
import diit.service.document_template_service.config.AppProperties;
import diit.service.document_template_service.config.FileOutputConfig;
import io.swagger.v3.oas.annotations.Operation;
import io.swagger.v3.oas.annotations.Parameter;
import io.swagger.v3.oas.annotations.media.Content;
import io.swagger.v3.oas.annotations.media.Schema;
import io.swagger.v3.oas.annotations.responses.ApiResponse;
import io.swagger.v3.oas.annotations.responses.ApiResponses;
import io.swagger.v3.oas.annotations.tags.Tag;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.context.ApplicationContext;

import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.util.HashMap;
import java.util.Map;
import java.io.File;
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.nio.file.Files;

@Tag(name = "文档模板服务", description = "提供模板填充和RTF导出功能")
@RestController
@RequestMapping("/api/template")
public class DocumentTemplateController {

    @Autowired
    private DocumentTemplateService documentTemplateService;

    @Autowired
    private AppProperties appProperties;

    @Autowired
    private ApplicationContext applicationContext;

    @Autowired
    private FileOutputConfig fileOutputConfig;

    @Operation(summary = "服务信息", description = "获取服务详细信息和已加载的组件")
    @GetMapping("/info")
    public Map<String, Object> getServiceInfo() {
        Map<String, Object> info = new HashMap<>();
        info.put("service", "Document Template Service");
        info.put("version", "1.0.0");
        info.put("status", "UP");
        info.put("storagePath", appProperties.getStoragePath());
        info.put("maxProcessingTime", appProperties.getMaxProcessingTime());
        
        // 获取已加载的Bean数量
        String[] beanNames = applicationContext.getBeanDefinitionNames();
        info.put("loadedBeans", beanNames.length);
        info.put("mainPackage", "diit.service.document_template_service");
        
        return info;
    }

    @Operation(summary = "模板填充并保存为Word文档", description = "使用JSON数据填充模板中的占位符，保存为Word文档到服务器")
    @ApiResponses(value = {
            @ApiResponse(responseCode = "200", description = "成功", content = @Content(
                    mediaType = "application/json",
                    schema = @Schema(type = "object")
            )),
            @ApiResponse(responseCode = "400", description = "请求参数错误或文件格式不支持"),
            @ApiResponse(responseCode = "500", description = "服务器内部错误")
    })
    @PostMapping("/fill/word/save")
    public ResponseEntity<Map<String, Object>> fillTemplateAndSaveAsWord(
            @Parameter(description = "模板文件（支持.txt、.md、.docx格式）", required = true)
            @RequestParam("template") MultipartFile templateFile,
            
            @Parameter(description = "JSON格式的数据，用于填充模板占位符", required = true,
                    example = "{\"question\":{\"type\":\"耕地\",\"content\":\"耕地保护\",\"user\":\"zzx\"},\"answer\":{\"user\":\"zzx1\",\"time\":\"2025/8/21\"}}")
            @RequestParam("data") String jsonData,
            
            @Parameter(description = "生成文件的名称（不包含扩展名）", required = true, example = "我的文档")
            @RequestParam("name") String fileName) throws Exception {
        
        // 1. 生成填充后的Word文档
        byte[] wordResult = documentTemplateService.fillTemplateAsWordDocument(templateFile, jsonData);
        
        // 2. 使用自定义文件名生成文件路径
        Path wordFilePath = fileOutputConfig.generateCustomWordFilePath(fileName);
        String wordFilename = wordFilePath.getFileName().toString();
        
        // 3. 保存Word文档到服务器
        try (FileOutputStream fos = new FileOutputStream(wordFilePath.toFile())) {
            fos.write(wordResult);
            fos.flush();
        }
        
        // 4. 验证生成的文件
        File savedWordFile = wordFilePath.toFile();
        Map<String, Object> response = new HashMap<>();
        response.put("success", true);
        response.put("message", "模板已成功填充，生成Word文档并保存到服务器");
        response.put("filePath", wordFilePath.toString());
        response.put("fileName", wordFilename);
        response.put("fileSize", savedWordFile.length());
        response.put("fileType", "Word Document");
        
        return ResponseEntity.ok(response);
    }

    @Operation(summary = "健康检查", description = "检查服务运行状态")
    @GetMapping("/health")
    public Map<String, String> health() {
        Map<String, String> status = new HashMap<>();
        status.put("status", "UP");
        status.put("service", "Document Template Service");
        status.put("format", "RTF");
        return status;
    }

    @Operation(summary = "模板填充并转换为PDF保存", description = "使用JSON数据填充模板中的占位符，转换为PDF格式并保存到服务器")
    @PostMapping("/test/libreoffice/pdf")
    public ResponseEntity<Map<String, Object>> testLibreOfficeConversion(
            @Parameter(description = "测试用的Word文档", required = true)
            @RequestParam("template") MultipartFile templateFile,
            
            @Parameter(description = "JSON格式的测试数据", required = true,
                    example = "{\"title\":\"LibreOffice测试\",\"content\":\"这是一个测试文档，用于验证LibreOffice的PDF转换功能\"}")
            @RequestParam("data") String jsonData,
            
            @Parameter(description = "生成文件的名称（不包含扩展名）", required = true, example = "我的文档")
            @RequestParam("name") String fileName) throws Exception {
        
        System.out.println("=== 开始PDF导出流程 ===");
        System.out.println("文件名: " + fileName);
        System.out.println("模板文件大小: " + templateFile.getSize() + " bytes");
        
        Map<String, Object> response = new HashMap<>();
        
        // 检查LibreOffice是否可用
        if (!documentTemplateService.isLibreOfficeAvailable()) {
            System.out.println("❌ LibreOffice不可用");
            response.put("success", false);
            response.put("error", "LibreOffice不可用，请确保已安装LibreOffice");
            response.put("suggestion", "请从 https://www.libreoffice.org/ 下载并安装LibreOffice");
            return ResponseEntity.ok()
                .header("Content-Type", "application/json; charset=utf-8")
                .body(response);
        }
        
        System.out.println("✓ LibreOffice可用");
        
        // 检查并处理同名文件
        Path pdfFilePath = fileOutputConfig.generateCustomPdfFilePath(fileName);
        if (Files.exists(pdfFilePath)) {
            System.out.println("⚠ 发现同名PDF文件，将删除旧文件: " + pdfFilePath);
            try {
                Files.deleteIfExists(pdfFilePath);
                System.out.println("✓ 旧文件已删除");
            } catch (Exception e) {
                System.err.println("❌ 删除旧文件失败: " + e.getMessage());
                response.put("success", false);
                response.put("error", "无法删除同名文件: " + e.getMessage());
                return ResponseEntity.ok()
                    .header("Content-Type", "application/json; charset=utf-8")
                    .body(response);
            }
        }
        
        Path tempWordFilePath = null;
        
        try {
            // 1. 生成填充后的Word文档
            System.out.println("1. 开始生成填充后的Word文档...");
            byte[] wordResult = documentTemplateService.fillTemplateAsWordDocument(templateFile, jsonData);
            System.out.println("✓ Word文档生成成功，大小: " + wordResult.length + " bytes");
            
            // 2. 使用自定义文件名生成PDF文件路径
            String pdfFilename = pdfFilePath.getFileName().toString();
            System.out.println("2. PDF文件路径: " + pdfFilePath);
            
            // 3. 将Word文档保存到temp目录，供LibreOffice读取
            tempWordFilePath = fileOutputConfig.generateTempFilePath(fileName + "_word", "docx");
            
            // 检查temp目录中是否已有同名文件
            if (Files.exists(tempWordFilePath)) {
                System.out.println("⚠ 发现同名临时Word文件，将删除: " + tempWordFilePath);
                Files.deleteIfExists(tempWordFilePath);
            }
            
            try (FileOutputStream fos = new FileOutputStream(tempWordFilePath.toFile())) {
                fos.write(wordResult);
                fos.flush();
            }
            
            System.out.println("3. Word文件已保存到temp目录: " + tempWordFilePath);
            
            // 4. 使用LibreOffice从temp目录读取Word文件并转换为PDF
            System.out.println("4. 开始LibreOffice转换...");
            byte[] pdfResult = null;
            
            // 验证Word文件确实存在
            if (!Files.exists(tempWordFilePath)) {
                throw new Exception("临时Word文件不存在: " + tempWordFilePath);
            }
            System.out.println("✓ 临时Word文件验证存在，大小: " + Files.size(tempWordFilePath) + " bytes");
            
            try {
                // 直接调用转换方法，不使用CompletableFuture
                pdfResult = documentTemplateService.convertWordFileToPdf(tempWordFilePath);
                System.out.println("✓ LibreOffice转换完成，PDF大小: " + pdfResult.length + " bytes");
            } catch (Exception e) {
                System.err.println("❌ LibreOffice转换异常: " + e.getMessage());
                throw e;
            }
            
            // 5. 保存PDF文件
            System.out.println("5. 保存PDF文件...");
            try (FileOutputStream fos = new FileOutputStream(pdfFilePath.toFile())) {
                fos.write(pdfResult);
                fos.flush();
            }
            System.out.println("✓ PDF文件已保存");
            
            // 6. 验证生成的文件
            System.out.println("6. 验证生成的文件...");
            File savedPdfFile = pdfFilePath.toFile();
            if (savedPdfFile.exists() && savedPdfFile.length() > 0) {
                System.out.println("✓ PDF文件验证成功，大小: " + savedPdfFile.length() + " bytes");
                response.put("success", true);
                response.put("message", "LibreOffice PDF转换成功");
                response.put("pdfFilePath", pdfFilePath.toString());
                response.put("pdfFileName", pdfFilename);
                response.put("pdfFileSize", savedPdfFile.length());
                response.put("qualityNote", "LibreOffice提供与Word原生导出完全一致的PDF质量，支持跨平台");
                response.put("libreOfficeStatus", "可用");
                response.put("tempFileNote", "Word文件已从temp目录读取并转换，转换完成后自动清理");
                response.put("timestamp", java.time.LocalDateTime.now().toString());
                
                // 转换成功后，现在可以安全地清理临时Word文件
                System.out.println("7. 转换成功，清理临时Word文件...");
                try {
                    fileOutputConfig.cleanupTempFile(tempWordFilePath);
                    System.out.println("✓ temp目录中的Word文件已清理: " + tempWordFilePath);
                } catch (Exception e) {
                    System.err.println("⚠ 清理临时文件失败: " + e.getMessage());
                }
            } else {
                System.out.println("❌ PDF文件验证失败");
                System.out.println("文件存在: " + savedPdfFile.exists());
                System.out.println("文件大小: " + (savedPdfFile.exists() ? savedPdfFile.length() : "N/A"));
                response.put("success", false);
                response.put("error", "生成的PDF文件无效");
                response.put("details", "文件存在: " + savedPdfFile.exists() + ", 文件大小: " + (savedPdfFile.exists() ? savedPdfFile.length() : "N/A"));
            }
            
        } catch (Exception e) {
            System.err.println("❌ PDF导出过程中发生异常: " + e.getMessage());
            e.printStackTrace();
            response.put("success", false);
            response.put("error", "LibreOffice转换失败: " + e.getMessage());
            response.put("exceptionType", e.getClass().getSimpleName());
            response.put("timestamp", java.time.LocalDateTime.now().toString());
            
            // 发生异常时，也要清理临时Word文件
            if (tempWordFilePath != null && Files.exists(tempWordFilePath)) {
                System.out.println("异常情况下清理临时Word文件...");
                try {
                    fileOutputConfig.cleanupTempFile(tempWordFilePath);
                    System.out.println("✓ 异常情况下临时Word文件已清理");
                } catch (Exception cleanupEx) {
                    System.err.println("⚠ 异常情况下清理临时文件失败: " + cleanupEx.getMessage());
                }
            }
        }
        
        System.out.println("=== PDF导出流程完成 ===");
        System.out.println("响应状态: " + response.get("success"));
        System.out.println("响应内容: " + response);
        
        // 确保响应包含必要的头信息
        return ResponseEntity.ok()
            .header("Content-Type", "application/json; charset=utf-8")
            .header("Cache-Control", "no-cache, no-store, must-revalidate")
            .header("Pragma", "no-cache")
            .header("Expires", "0")
            .body(response);
    }

    @Operation(summary = "LibreOffice连接测试", description = "测试LibreOffice是否正常工作")
    @GetMapping("/test/libreoffice/connection")
    public ResponseEntity<Map<String, Object>> testLibreOfficeConnection() {
        Map<String, Object> response = new HashMap<>();
        
        try {
            boolean isAvailable = documentTemplateService.isLibreOfficeAvailable();
            boolean connectionTest = documentTemplateService.testLibreOfficeConnection();
            
            response.put("success", true);
            response.put("libreOfficeAvailable", isAvailable);
            response.put("connectionTest", connectionTest);
            response.put("libreOfficeStatus", isAvailable ? "可用" : "不可用");
            response.put("message", "LibreOffice连接测试完成");
            response.put("timestamp", java.time.LocalDateTime.now().toString());
            
        } catch (Exception e) {
            response.put("success", false);
            response.put("error", "LibreOffice连接测试失败: " + e.getMessage());
            response.put("exceptionType", e.getClass().getSimpleName());
            response.put("timestamp", java.time.LocalDateTime.now().toString());
        }
        
        return ResponseEntity.ok()
            .header("Content-Type", "application/json; charset=utf-8")
            .body(response);
    }
}