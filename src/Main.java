import java.sql.*;
import java.util.Scanner;
import java.util.regex.Pattern;
import java.io.FileOutputStream;

import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.usermodel.*;

public class Main {
    private static final String DEFAULT_DB = "dz3_numbers";
    private static final String DEFAULT_TABLE = "results_numbers";
    private static final Pattern VALID_TABLE_NAME = Pattern.compile("^[A-Za-z][A-Za-z0-9_]*$");

    public static void main(String[] args) {
        Scanner sc = new Scanner(System.in);

        System.out.println("=== Программа: Проверка чисел (целостность и четность) + MySQL/Excel ===");

        System.out.print("JDBC URL (пример jdbc:mysql://localhost:3306): ");
        String jdbcBase = sc.nextLine().trim();
        if (jdbcBase.isEmpty()) jdbcBase = "jdbc:mysql://localhost:3306";

        System.out.print("Пользователь БД (пример root): ");
        String dbUser = sc.nextLine().trim();
        if (dbUser.isEmpty()) dbUser = "root";

        System.out.print("Пароль БД (можно пустой): ");
        String dbPass = sc.nextLine();

        String url = jdbcBase + "/" + DEFAULT_DB + "?serverTimezone=UTC&useSSL=false";

        try (Connection conn = DriverManager.getConnection(url, dbUser, dbPass)) {
            System.out.println("Подключено к базе: " + DEFAULT_DB);

            while (true) {
                System.out.println("\nМеню:");
                System.out.println("1. Вывести все таблицы из MySQL");
                System.out.println("2. Создать таблицу в MySQL");
                System.out.println("3. Выполнение задачи базового варианта");
                System.out.println("4. Сохранить все данные из MySQL в Excel");
                System.out.println("0. Выход");
                System.out.print("Выберите пункт: ");

                String choiceLine = sc.nextLine().trim();
                if (choiceLine.isEmpty()) continue;

                int choice;
                try {
                    choice = Integer.parseInt(choiceLine);
                } catch (NumberFormatException e) {
                    System.out.println("Некорректный ввод. Введите число пункта меню.");
                    continue;
                }

                if (choice == 0) break;

                switch (choice) {
                    case 1:
                        showAllTables(conn);
                        break;
                    case 2:
                        System.out.print("Введите имя таблицы для создания (или Enter для '" + DEFAULT_TABLE + "'): ");
                        String tbl = sc.nextLine().trim();
                        if (tbl.isEmpty()) tbl = DEFAULT_TABLE;
                        if (!isValidTableName(tbl)) {
                            System.out.println("Недопустимое имя таблицы. Имя должно начинаться с буквы и содержать только буквы, цифры и _");
                        } else {
                            createResultsTableIfNotExists(conn, tbl);
                        }
                        break;
                    case 3:
                        System.out.println("Введите несколько чисел в одну строку, разделите пробелом:");
                        String line = sc.nextLine();
                        if (line.trim().isEmpty()) {
                            System.out.println("Пустая строка. Отмена.");
                            break;
                        }
                        createResultsTableIfNotExists(conn, DEFAULT_TABLE);
                        processAndSaveTokens(conn, DEFAULT_TABLE, line);
                        break;
                    case 4:
                        System.out.print("Введите имя таблицы для экспорта (или Enter для '" + DEFAULT_TABLE + "'): ");
                        String tblExport = sc.nextLine().trim();
                        if (tblExport.isEmpty()) tblExport = DEFAULT_TABLE;
                        if (!isValidTableName(tblExport)) {
                            System.out.println("Недопустимое имя таблицы.");
                        } else {
                            exportTableToExcel(conn, tblExport, "results_numbers.xlsx");
                        }
                        break;
                    default:
                        System.out.println("Пункт не распознан.");
                }
            }

            System.out.println("Работа завершена.");
        } catch (SQLException e) {
            System.out.println("Ошибка при работе с БД: " + e.getMessage());
            e.printStackTrace();
        }
    }


    private static void showAllTables(Connection conn) {
        System.out.println("Список таблиц:");
        try (Statement st = conn.createStatement();
             ResultSet rs = st.executeQuery("SHOW TABLES")) {
            boolean any = false;
            while (rs.next()) {
                System.out.println(rs.getString(1));
                any = true;
            }
            if (!any) System.out.println("(таблиц нет)");
        } catch (SQLException e) {
            System.out.println("Ошибка при получении списка таблиц: " + e.getMessage());
        }
    }


    private static void createResultsTableIfNotExists(Connection conn, String tableName) {
        if (!isValidTableName(tableName)) {
            System.out.println("Недопустимое имя таблицы: " + tableName);
            return;
        }

        String sql = "CREATE TABLE IF NOT EXISTS `" + tableName + "` (" +
                "id INT AUTO_INCREMENT PRIMARY KEY, " +
                "input_string TEXT, " +
                "token VARCHAR(200), " +
                "is_number BOOLEAN, " +
                "is_integer BOOLEAN, " +
                "int_value BIGINT, " +
                "is_even BOOLEAN, " +
                "note VARCHAR(255), " +
                "created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP" +
                ")";
        try (Statement st = conn.createStatement()) {
            st.execute(sql);
            System.out.println("Таблица '" + tableName + "' создана или уже существует.");
        } catch (SQLException e) {
            System.out.println("Не удалось создать таблицу: " + e.getMessage());
        }
    }


    private static boolean isValidTableName(String name) {
        return VALID_TABLE_NAME.matcher(name).matches();
    }


    private static void processAndSaveTokens(Connection conn, String tableName, String inputLine) {
        String[] tokens = inputLine.trim().split("\\s+");
        if (tokens.length == 0) {
            System.out.println("Нет данных для обработки.");
            return;
        }

        String insertSql = "INSERT INTO `" + tableName + "` " +
                "(input_string, token, is_number, is_integer, int_value, is_even, note) " +
                "VALUES (?, ?, ?, ?, ?, ?, ?)";
        try (PreparedStatement ps = conn.prepareStatement(insertSql)) {
            System.out.println("\nРезультаты проверки:");
            for (String tok : tokens) {
                boolean isNumber = true;
                boolean isInteger = false;
                Long intValue = null;
                Boolean isEven = null;
                String note = "";

                String trimmed = tok.trim();
                if (trimmed.isEmpty()) {
                    note = "Пустой число";
                    isNumber = false;
                } else {

                    try {
                        Double.parseDouble(trimmed);
                        isNumber = true;
                    } catch (NumberFormatException e) {
                        isNumber = false;
                    }


                    if (trimmed.matches("^[+-]?\\d+$")) {
                        isInteger = true;
                        try {

                            intValue = Long.parseLong(trimmed);
                            isEven = (intValue % 2 == 0);
                        } catch (NumberFormatException ex) {

                            note = "Целое, но выходит за пределы LONG";
                        }
                    } else {
                        if (isNumber) {
                            note = "Число, но не целое";
                        } else {
                            note = "Не число";
                        }
                    }
                }

                StringBuilder out = new StringBuilder();
                out.append("Число='").append(trimmed).append("' -> ");
                if (!isNumber) out.append("Не число");
                else if (!isInteger) out.append("Число, но не целое");
                else out.append("Целое: ").append(intValue).append(", ").append(isEven ? "Четное" : "Нечетное");
                if (!note.isEmpty()) out.append(" (").append(note).append(")");
                System.out.println(out.toString());

                ps.setString(1, inputLine);
                ps.setString(2, trimmed);
                ps.setBoolean(3, isNumber);
                ps.setBoolean(4, isInteger);
                if (intValue != null) ps.setLong(5, intValue);
                else ps.setNull(5, Types.BIGINT);
                if (isEven != null) ps.setBoolean(6, isEven);
                else ps.setNull(6, Types.BOOLEAN);
                ps.setString(7, note.isEmpty() ? null : note);
                ps.executeUpdate();
            }
            System.out.println("\nСохранение завершено в таблицу '" + tableName + "'.");
        } catch (SQLException e) {
            System.out.println("Ошибка при сохранении результатов: " + e.getMessage());
            e.printStackTrace();
        }
    }

    private static void exportTableToExcel(Connection conn, String tableName, String outputFile) {
        if (!isValidTableName(tableName)) {
            System.out.println("Недопустимое имя таблицы.");
            return;
        }

        String query = "SELECT id, input_string, token, is_number, is_integer, int_value, is_even, note, created_at FROM `" + tableName + "`";
        try (Statement st = conn.createStatement();
             ResultSet rs = st.executeQuery(query)) {

            XSSFWorkbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("Results");

            Row header = sheet.createRow(0);
            header.createCell(0).setCellValue("ID");
            header.createCell(1).setCellValue("InputString");
            header.createCell(2).setCellValue("Token");
            header.createCell(3).setCellValue("IsNumber");
            header.createCell(4).setCellValue("IsInteger");
            header.createCell(5).setCellValue("IntValue");
            header.createCell(6).setCellValue("IsEven");
            header.createCell(7).setCellValue("Note");
            header.createCell(8).setCellValue("CreatedAt");

            int rowNum = 1;
            boolean any = false;
            System.out.println("\nСодержимое таблицы '" + tableName + "':");
            while (rs.next()) {
                any = true;
                int id = rs.getInt("id");
                String inputString = rs.getString("input_string");
                String token = rs.getString("token");
                Boolean isNumber = rs.getObject("is_number") == null ? null : rs.getBoolean("is_number");
                Boolean isInteger = rs.getObject("is_integer") == null ? null : rs.getBoolean("is_integer");
                Long intValue = rs.getObject("int_value") == null ? null : rs.getLong("int_value");
                Boolean isEven = rs.getObject("is_even") == null ? null : rs.getBoolean("is_even");
                String note = rs.getString("note");
                Timestamp createdAt = rs.getTimestamp("created_at");

                System.out.printf("ID=%d | token='%s' | isNumber=%s | isInteger=%s | intValue=%s | isEven=%s | note=%s | createdAt=%s\n",
                        id, token, String.valueOf(isNumber), String.valueOf(isInteger),
                        (intValue == null ? "null" : String.valueOf(intValue)),
                        (isEven == null ? "null" : String.valueOf(isEven)),
                        (note == null ? "-" : note),
                        (createdAt == null ? "-" : createdAt.toString())
                );

                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(id);
                row.createCell(1).setCellValue(inputString == null ? "" : inputString);
                row.createCell(2).setCellValue(token == null ? "" : token);
                row.createCell(3).setCellValue(isNumber == null ? "" : isNumber.toString());
                row.createCell(4).setCellValue(isInteger == null ? "" : isInteger.toString());
                row.createCell(5).setCellValue(intValue == null ? "" : intValue.toString());
                row.createCell(6).setCellValue(isEven == null ? "" : isEven.toString());
                row.createCell(7).setCellValue(note == null ? "" : note);
                row.createCell(8).setCellValue(createdAt == null ? "" : createdAt.toString());
            }

            if (!any) {
                System.out.println("(таблица пуста или нет записей)");
            }

            try (FileOutputStream out = new FileOutputStream(outputFile)) {
                workbook.write(out);
                System.out.println("\nДанные сохранены в файл: " + outputFile);
            } catch (Exception e) {
                System.out.println("Ошибка при сохранении Excel: " + e.getMessage());
            } finally {
                workbook.close();
            }
        } catch (SQLException e) {
            System.out.println("Ошибка при чтении таблицы: " + e.getMessage());
        } catch (Exception ex) {
            System.out.println("Ошибка при экспорте: " + ex.getMessage());
        }
    }
}
