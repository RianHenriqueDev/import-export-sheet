package br.com.rian.excel.controllers;

import br.com.rian.excel.entities.User;
import br.com.rian.excel.repositories.UserRepository;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.WorkbookUtil;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbookFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.core.io.ByteArrayResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.HttpStatus;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;

@RequestMapping("/plan")
@RestController
public class PlanilhaController {


    @Autowired
    private UserRepository userRepository;



    @PostMapping("/")
    public List<User> upload(@RequestParam("file") MultipartFile file) throws IOException {

        Workbook workbook = new XSSFWorkbookFactory().create(file.getInputStream());

        Sheet nossheet = workbook.getSheetAt(0);

        List <User> users = new ArrayList<>();
        for(Row row : nossheet) {

            if (row.getRowNum() == 0) {
                continue;
            }

          String nome = row.getCell(0).getStringCellValue();
          int idade = (int) row.getCell(1).getNumericCellValue();
          LocalDate dataNascimento =  row.getCell(2).getLocalDateTimeCellValue().toLocalDate();
          BigDecimal saldo = BigDecimal.valueOf(row.getCell(3).getNumericCellValue());

          nome = nome.toUpperCase();

          User newUser = new User();


          newUser.setNome(nome);
          newUser.setIdade(idade);
          newUser.setDataNascimento(dataNascimento);
          newUser.setSaldo(saldo);

          users.add(newUser);

        }

        return this.userRepository.saveAll(users);
    }


@GetMapping("/")
public ResponseEntity<ByteArrayResource> export() throws IOException {

        List<User> users = userRepository.findAll();

        Workbook workbook = new XSSFWorkbook();
        String nomeAba = WorkbookUtil.createSafeSheetName("[Relatório]");
        Sheet plan = workbook.createSheet(nomeAba);


    CellStyle style = workbook.createCellStyle();
    style.setFillForegroundColor(IndexedColors.GREEN.getIndex());
    style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

    style.setBorderBottom(BorderStyle.THIN);
    style.setBottomBorderColor(IndexedColors.BLACK.getIndex());

    style.setBorderBottom(BorderStyle.THIN);
    style.setBottomBorderColor(IndexedColors.BLACK.getIndex());

    style.setBorderBottom(BorderStyle.THIN);
    style.setBottomBorderColor(IndexedColors.BLACK.getIndex());

    style.setBorderBottom(BorderStyle.THIN);
    style.setBottomBorderColor(IndexedColors.BLACK.getIndex());

    style.setBorderBottom(BorderStyle.THIN);
    style.setBottomBorderColor(IndexedColors.BLACK.getIndex());

        var headerFields = Arrays.asList("Nome","Idade","Data Nascimento","Saldo","Taxa","Saldo Final");

        Row rowHeader = plan.createRow(0);

        headerFields.forEach((field)-> {
            Cell headerCell = rowHeader.createCell(field.indexOf(field));
            headerCell.setCellValue(field);
            headerCell.setCellStyle(style);
        });

        users.forEach((user)-> {
            var currentUser = user;
            int index = users.indexOf(user) + 1;

            Row userRow = plan.createRow(index);

            Cell columNome = userRow.createCell(0);
            columNome.setCellValue(currentUser.getNome());

            Cell  columnIdade = userRow.createCell(1);
            columnIdade.setCellValue(currentUser.getIdade());

            Cell columnNascimento = userRow.createCell(2);
            columnNascimento.setCellValue(currentUser.getDataNascimento());

            Cell columnSaldo = userRow.createCell(3);
            String saldoLetra = CellReference.convertNumToColString(3);
            columnSaldo.setCellValue(currentUser.getSaldo().doubleValue());

            Cell columTax = userRow.createCell(4);
            String taxLetra = CellReference.convertNumToColString(4);
            columTax.setCellValue(250);

            Cell columSaldoTotal = userRow.createCell(5);
            columSaldoTotal.setCellValue("("+saldoLetra+index+"-"+taxLetra+index+")");


        });

        HttpHeaders headers = new HttpHeaders();

        headers.setContentType(new MediaType("application", "force-download"));
        headers.set(HttpHeaders.CONTENT_DISPOSITION, "attachment; filename=ProductTemplate.xlsx");

        ByteArrayOutputStream out = new ByteArrayOutputStream();

        workbook.write(out);
        workbook.close();

        return new ResponseEntity<ByteArrayResource>(new ByteArrayResource(out.toByteArray()),headers, HttpStatus.OK);
}

}
