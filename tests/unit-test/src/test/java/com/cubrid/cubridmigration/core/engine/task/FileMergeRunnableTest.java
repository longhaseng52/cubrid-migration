/*
 * Copyright (C) 2016 CUBRID Corporation.
 *
 * Redistribution and use in source and binary forms, with or without modification,
 * are permitted provided that the following conditions are met:
 *
 * - Redistributions of source code must retain the above copyright notice,
 *   this list of conditions and the following disclaimer.
 *
 * - Redistributions in binary form must reproduce the above copyright notice,
 *   this list of conditions and the following disclaimer in the documentation
 *   and/or other materials provided with the distribution.
 *
 * - Neither the name of the copyright holder nor the names of its contributors
 *   may be used to endorse or promote products derived from this software without
 *   specific prior written permission.
 *
 * THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
 * ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
 * WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE DISCLAIMED.
 * IN NO EVENT SHALL THE COPYRIGHT OWNER OR CONTRIBUTORS BE LIABLE FOR ANY DIRECT,
 * INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES (INCLUDING,
 * BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES; LOSS OF USE, DATA,
 * OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND ON ANY THEORY OF LIABILITY,
 * WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT (INCLUDING NEGLIGENCE OR OTHERWISE)
 * ARISING IN ANY WAY OUT OF THE USE OF THIS SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY
 * OF SUCH DAMAGE.
 *
 */
package com.cubrid.cubridmigration.core.engine.task;

import static org.assertj.core.api.Assertions.assertThat;

import jxl.Workbook;
import jxl.write.Label;
import jxl.write.WritableWorkbook;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.api.Nested;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.NullAndEmptySource;

import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.List;

@DisplayName("FileMergeRunnable")
class FileMergeRunnableTest {

    @Nested
    @DisplayName("run()")
    class Run {

        @Test
        @DisplayName("merging XLSX files keeps literal _xHHHH_ text")
        void xlsxFile_keepsEscapeLikeText(@TempDir Path dir) throws Exception {
            Path source = dir.resolve("batch.xlsx");
            Path target = dir.resolve("merged.xlsx");
            try (XSSFWorkbook workbook = new XSSFWorkbook();
                    OutputStream out = Files.newOutputStream(source)) {
                Row row = workbook.createSheet("t").createRow(0);
                // POI writes the text as given, so this is the escaped form of a_x0041_b.
                row.createCell(0).setCellValue("a_x005F_x0041_b");
                row.createCell(1).setCellValue("plain text");
                workbook.write(out);
            }

            merge(source, target, false);
            FileMergeRunnable.flushAndCloseXLSX(target.toString());

            try (XSSFWorkbook workbook = new XSSFWorkbook(target.toFile())) {
                Row row = workbook.getSheetAt(0).getRow(0);
                assertThat(row.getCell(0).getStringCellValue()).isEqualTo("a_x0041_b");
                assertThat(row.getCell(1).getStringCellValue()).isEqualTo("plain text");
            }
        }

        @Test
        @DisplayName("every batch merged into one XLSX file keeps its rows, order and text")
        void severalXlsxBatches_keepEveryRow(@TempDir Path dir) throws Exception {
            Path target = dir.resolve("merged.xlsx");
            List<String> expected = new ArrayList<>();
            // More rows than the 100 the streaming workbook holds, so most are written early.
            for (int batch = 0; batch < 3; batch++) {
                Path source = dir.resolve("batch" + batch + ".xlsx");
                try (XSSFWorkbook workbook = new XSSFWorkbook();
                        OutputStream out = Files.newOutputStream(source)) {
                    Sheet sheet = workbook.createSheet("t");
                    for (int i = 0; i < 120; i++) {
                        String text = (i % 2 == 0 ? " _x0041_\n" : "plain ") + batch + "-" + i;
                        sheet.createRow(i)
                                .createCell(0)
                                .setCellValue(FileMergeRunnable.escapeXlsxText(text));
                        expected.add(text);
                    }
                    workbook.write(out);
                }
                merge(source, target, false);
            }
            FileMergeRunnable.flushAndCloseXLSX(target.toString());

            try (XSSFWorkbook workbook = new XSSFWorkbook(target.toFile())) {
                List<String> actual = new ArrayList<>();
                workbook.getSheetAt(0)
                        .forEach(row -> actual.add(row.getCell(0).getStringCellValue()));
                assertThat(actual).isEqualTo(expected);
            }
        }

        @Test
        @DisplayName("merging XLS files writes literal _xHHHH_ text without an escape")
        void xlsFile_keepsEscapeLikeTextUnescaped(@TempDir Path dir) throws Exception {
            Path source = dir.resolve("batch.xls");
            Path target = dir.resolve("merged.xls");
            WritableWorkbook batch = Workbook.createWorkbook(source.toFile());
            batch.createSheet("t", 0).addCell(new Label(0, 0, "a_x0041_b"));
            batch.write();
            batch.close();

            merge(source, target, false);

            Workbook merged = Workbook.getWorkbook(target.toFile());
            assertThat(merged.getSheet(0).getCell(0, 0).getContents()).isEqualTo("a_x0041_b");
            merged.close();
        }

        @Test
        @DisplayName(
                "merging text files, such as CSV and SQL, copies literal _xHHHH_ text as it is")
        void textFile_keepsEscapeLikeTextUnescaped(@TempDir Path dir) throws Exception {
            Path source = dir.resolve("batch.csv");
            Path target = dir.resolve("merged.csv");
            Files.writeString(source, "1,a_x0041_b\n");

            merge(source, target, true);

            assertThat(target).hasContent("1,a_x0041_b\n");
        }

        private void merge(Path source, Path target, boolean isTextFile) {
            new FileMergeRunnable(
                            source.toString(), target.toString(), "UTF-8", null, false, isTextFile)
                    .run();
        }
    }

    @Nested
    @DisplayName("escapeXlsxText()")
    class EscapeXlsxText {

        @ParameterizedTest(name = "[{index}] {0} -> {1}")
        @DisplayName("only complete _xHHHH_ sequences are escaped, and a reader restores the text")
        @CsvSource({
            // Complete sequences, in any hex case.
            "a_x0041_b,             a_x005F_x0041_b",
            "_x0000_t75,            _x005F_x0000_t75",
            "_x00e9_,               _x005F_x00e9_",
            "_x00Ef_,               _x005F_x00Ef_",
            // Sequences side by side, and sharing one underscore.
            "_x0041__x0042_,        _x005F_x0041__x005F_x0042_",
            "_x0041_x0042_,         _x005F_x0041_x005F_x0042_",
            // Text that is itself an escaped underscore.
            "_x005F_x0041_,         _x005F_x005F_x005F_x0041_",
            // Not an escape: too short, not hex, no closing underscore, upper case X.
            "_x041_,                _x041_",
            "_x00G1_,               _x00G1_",
            "_x0041,                _x0041",
            "_X0041_,               _X0041_",
            "plain text,            plain text",
        })
        void text_escapesOnlyCompleteSequences(String text, String expected) {
            String escaped = FileMergeRunnable.escapeXlsxText(text);

            assertThat(escaped).isEqualTo(expected);
            assertThat(new XSSFRichTextString(escaped).getString()).isEqualTo(text);
        }

        @ParameterizedTest(name = "[{index}] \"{0}\" -> unchanged")
        @DisplayName("null and empty text are returned as they are")
        @NullAndEmptySource
        void nullOrEmpty_returnsSameText(String text) {
            assertThat(FileMergeRunnable.escapeXlsxText(text)).isEqualTo(text);
        }
    }
}
