# 文档模板服务 (Document Template Service)

基于Spring Boot的高性能文档模板处理服务，支持Word模板填充和高质量PDF转换功能。

## ✨ 核心功能

- **📝 Word模板填充**: 使用JSON数据填充Word模板中的占位符
- **📄 高质量PDF转换**: 基于LibreOffice的专业级PDF转换
- **🔧 文件管理**: 自动文件清理和路径管理
- **🌐 RESTful API**: 简洁易用的HTTP接口
- **📚 API文档**: 集成Knife4j，提供交互式API文档
- **🏷️ 自定义文件名**: 支持自定义生成文件名

## 🛠️ 技术栈

- **Spring Boot 3.5.4** - 主框架
- **Apache POI 5.2.3** - Word文档处理
- **LibreOffice** - 高质量PDF转换
- **iText 7** - PDF处理（备用方案）
- **documents4j** - 文档转换（备用方案）
- **Jackson** - JSON数据处理
- **Knife4j 4.3.0** - API文档和测试
- **Java 8+** - 运行环境

## 🚀 快速开始

### 环境要求
- **Java 8+** (推荐Java 11或更高版本)
- **Maven 3.6+** 
- **LibreOffice** (PDF转换功能必需)

### 本地开发

#### 1. 克隆项目
```bash
git clone <repository-url>
cd document-template-service
```

#### 2. 安装LibreOffice
- **Windows**: 从 [LibreOffice官网](https://www.libreoffice.org/download/download/) 下载安装
- **macOS**: `brew install --cask libreoffice` 或从官网下载
- **Linux**: `sudo apt-get install libreoffice` 或使用相应包管理器

#### 3. 构建项目
```bash
mvn clean package
```

#### 4. 运行服务
```bash
mvn spring-boot:run
```

或者运行打包后的jar文件：
```bash
java -jar target/document-template-service-1.0.0.jar
```

#### 5. 访问服务
- **服务地址**: http://localhost:8080
- **API文档**: http://localhost:8080/doc.html
- **健康检查**: http://localhost:8080/api/template/health

### Windows部署包

项目提供了完整的Windows部署包：`document-template-service-windows-simple-chinese.zip`

**包含内容：**
- `document-template-service.jar` - 主程序
- `start.bat` - Windows启动脚本
- `start.ps1` - PowerShell启动脚本  
- `test.bat` - API测试脚本
- `application.yml` - 配置文件
- `README.md` 和 `DEPLOY.md` - 中文使用文档

**使用方法：**
1. 解压到Windows机器
2. 确保已安装Java 8+和LibreOffice
3. 双击`start.bat`启动服务
4. 访问 http://localhost:8080

## 📚 API文档

启动服务后，访问Knife4j接口文档：http://localhost:8080/doc.html

## 🔌 API接口

### 主要接口

#### 1. Word文件导出
- **接口**: `POST /api/template/fill/word/save`
- **功能**: 填充模板并导出Word文件
- **参数**: 
  - `template` (file): Word模板文件
  - `data` (string): JSON格式的填充数据
  - `name` (string): 自定义文件名

#### 2. PDF文件导出
- **接口**: `POST /api/template/test/libreoffice/pdf`  
- **功能**: 填充模板并转换为PDF（模板填充并转换为PDF保存）
- **参数**:
  - `template` (file): Word模板文件
  - `data` (string): JSON格式的填充数据
  - `name` (string): 自定义文件名

#### 3. 健康检查
- **接口**: `GET /api/template/health`
- **功能**: 检查服务状态

#### 4. LibreOffice连接测试
- **接口**: `GET /api/template/test/libreoffice/connection`
- **功能**: 测试LibreOffice可用性

### 请求示例

```bash
# Word导出
curl -X POST "http://localhost:8080/api/template/fill/word/save" \
  -F "template=@template.docx" \
  -F "data={\"name\":\"张三\",\"age\":25}" \
  -F "name=我的文档"

# PDF导出  
curl -X POST "http://localhost:8080/api/template/test/libreoffice/pdf" \
  -F "template=@template.docx" \
  -F "data={\"name\":\"张三\",\"age\":25}" \
  -F "name=我的文档"
```

## ⚙️ 配置说明

### 应用配置 (application.yml)

```yaml
server:
  port: 8080

file:
  output:
    base-path: ./output      # 文件输出基础路径
    word-directory: word     # Word文件目录
    pdf-directory: pdf       # PDF文件目录
    temp-directory: temp     # 临时文件目录
    cleanup-temp-files: true # 自动清理临时文件

spring:
  servlet:
    multipart:
      max-file-size: 50MB    # 最大文件大小
      max-request-size: 50MB # 最大请求大小
```

## 🔧 故障排除

### 常见问题

#### PDF转换失败
**问题**: PDF转换接口返回错误
**解决方案**:
1. 确认LibreOffice已正确安装
2. 检查LibreOffice是否在系统PATH中
3. Windows系统重启后重试
4. 查看应用日志获取详细错误信息

#### 文件上传失败
**问题**: 文件上传时出现大小限制错误
**解决方案**:
1. 检查文件大小是否超过50MB限制
2. 在application.yml中调整`max-file-size`配置
3. 确认模板文件格式正确

#### 服务启动失败
**问题**: Java应用无法启动
**解决方案**:
1. 确认Java版本为8+
2. 检查8080端口是否被占用
3. 查看启动日志确认具体错误

## 💡 使用示例

### Word模板格式
在Word文档中使用 `${变量名}` 格式的占位符：

```
尊敬的 ${user.name}：

您的订单号是：${order.number}
订单金额：${order.amount} 元
订单日期：${order.date}

感谢您的购买！
```

### JSON数据格式
```json
{
  "user": {
    "name": "张三"
  },
  "order": {
    "number": "ORD-2024-001",
    "amount": 299.99,
    "date": "2024-01-15"
  }
}
```

## 🏗️ 项目架构

### 核心组件
- **DocumentTemplateController** - REST API控制器
- **DocumentTemplateService** - 核心业务服务
- **LibreOfficeService** - LibreOffice集成服务
- **FileOutputConfig** - 文件输出配置管理

### 转换策略
PDF转换采用多层级备用方案：
1. **LibreOffice** (主要) - 高质量转换
2. **documents4j** (备用) - 企业级转换
3. **iText** (最后备用) - 基础PDF生成

## 📁 项目结构

```
src/main/java/diit/service/document_template_service/
├── controller/           # REST API控制器
├── service/             # 业务服务层
├── config/              # 配置类
└── DocumentTemplateServiceApplication.java  # 启动类
```

## 🔄 版本历史

- **v1.0.0** - 初始版本
  - Word模板填充功能
  - 基于LibreOffice的PDF转换
  - 自定义文件名支持
  - 中文Windows部署包
  - 移除版本检测超时问题

## 📄 许可证

本项目采用MIT许可证 - 查看 [LICENSE](LICENSE) 文件获取详细信息。

## 🤝 贡献

欢迎提交问题和功能请求！

## 📞 技术支持

如遇到问题，请通过以下方式获取帮助：
1. 查看本README文档
2. 检查应用日志文件
3. 访问API文档进行接口测试
4. 联系技术团队获取支持
