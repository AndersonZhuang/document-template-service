package diit.service.document_template_service;

import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.boot.context.properties.EnableConfigurationProperties;
import org.springframework.context.annotation.ComponentScan;

@SpringBootApplication
@ComponentScan(basePackages = "diit.service.document_template_service")
@EnableConfigurationProperties
public class DocumentTemplateApplication {
    public static void main(String[] args) {
        SpringApplication.run(DocumentTemplateApplication.class, args);
    }
}
