package com.example.demo;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.Resource;
import org.springframework.core.io.ResourceLoader;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RestController;

import jakarta.servlet.http.HttpServletResponse;

@RestController
public class HomeController {
	@Autowired
	private ExcelToHtmlUtil excelToHtmlUtil;
	@Autowired
	private ResourceLoader resourceLoader;

	@GetMapping("/hello")
	public String hello(HttpServletResponse httpServletResponse) throws Exception {
		Resource resource = resourceLoader.getResource("classpath:static/template/test.xlsx");
		String css = """
				<style type="text/css">
					table { border: 0; }
					table tr { border: 0; }
					table td { border: 0; padding: 0; margin: 0; }
				</style>
				""";

		return css + excelToHtmlUtil
				.convertExcelToHtml(resource.getFile().getPath(), "20250501", "테스트", httpServletResponse, false).get(0);
	}

	@GetMapping("/hello/down")
	public String helloDown(HttpServletResponse httpServletResponse) throws Exception {
		Resource resource = resourceLoader.getResource("classpath:static/template/test.xlsx");
		String css = """
				<style type="text/css">
					table { border: 0; }
					table tr { border: 0; }
					table td { border: 0; padding: 0; margin: 0; }
				</style>
				""";

		return css + excelToHtmlUtil
				.convertExcelToHtml(resource.getFile().getPath(), "20250501", "테스트", httpServletResponse, true).get(0);
	}
}