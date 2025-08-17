package com.example.xlmerger;

import org.springframework.boot.CommandLineRunner;
import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;

@SpringBootApplication
public class XlmergerApplication implements CommandLineRunner {

	private final ExcelFileProcessorService excelFileProcessorService;

	public XlmergerApplication(ExcelFileProcessorService excelFileProcessorService) {
		this.excelFileProcessorService = excelFileProcessorService;
	}

	public static void main(String[] args) {
		SpringApplication.run(XlmergerApplication.class, args);
	}

	@Override
	public void run(String... args) throws Exception {
		String inputDirPath = "input_files";
		excelFileProcessorService.mergeFiles(inputDirPath);
	}
}
