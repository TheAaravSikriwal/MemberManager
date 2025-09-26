import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import javax.mail.*;
import javax.mail.internet.InternetAddress;
import javax.mail.internet.MimeMessage;
import java.io.FileInputStream;
import java.io.IOException;
import java.time.LocalDate;
import java.time.ZoneId;
import java.time.temporal.ChronoUnit;
import java.util.*;
import java.util.stream.Collectors;

import java.util.Map;
import java.util.Arrays;

/**
 * Member Renewal System for IC Annual Members
 * Processes Excel files and sends renewal reminder emails
 */
public class MemberRenewalSystem {

  // Email configuration
  private static final String SMTP_HOST = "smtp.gmail.com";
  private static final String SMTP_PORT = "587";
  private static String EMAIL_USERNAME = "your-email@gmail.com";
  private static String EMAIL_PASSWORD = "your-app-password";

  private List<Member> members;
  private Session emailSession;

  public MemberRenewalSystem() {
    this.members = new ArrayList<>();
    this.emailSession = createEmailSession();
  }

  /**
   * Enhanced Member data class
   */
  public static class Member {
    private String lastName;
    private String firstName;
    private String address;
    private String city;
    private String state;
    private String zip;
    private String phone;
    private String primaryEmail;
    private String[] allEmails;
    private LocalDate renewalDate;
    private LocalDate lastPaymentDate;
    private double amountPaid;
    private String paymentType;

    // Constructor
    public Member(String lastName, String firstName, String address, String city,
                  String state, String zip, String phone, String primaryEmail,
                  String[] allEmails, String paymentType, LocalDate lastPaymentDate,
                  double amountPaid) {
      this.lastName = lastName;
      this.firstName = firstName;
      this.address = address;
      this.city = city;
      this.state = state;
      this.zip = zip;
      this.phone = phone;
      this.primaryEmail = primaryEmail;
      this.allEmails = allEmails;
      this.paymentType = paymentType;
      this.lastPaymentDate = lastPaymentDate;
      this.amountPaid = amountPaid;

      // Calculate renewal date: Date Paid + 1 year (only for Annual)
      if ("Annual".equalsIgnoreCase(paymentType) && lastPaymentDate != null) {
        this.renewalDate = lastPaymentDate.plusYears(1);
      } else {
        this.renewalDate = null; // One-Time payments have no renewal date
      }
    }

    public String getFullName() {
      return (firstName + " " + lastName).trim();
    }

    public String getFullAddress() {
      StringBuilder addr = new StringBuilder();
      if (address != null && !address.isEmpty()) {
        addr.append(address);
      }
      if (city != null && !city.isEmpty()) {
        if (addr.length() > 0) addr.append(", ");
        addr.append(city);
      }
      if (state != null && !state.isEmpty()) {
        if (addr.length() > 0) addr.append(", ");
        addr.append(state);
      }
      if (zip != null && !zip.isEmpty()) {
        if (addr.length() > 0) addr.append(" ");
        addr.append(zip);
      }
      return addr.toString();
    }

    public long getDaysUntilRenewal() {
      if (renewalDate == null) return Long.MAX_VALUE;
      return ChronoUnit.DAYS.between(LocalDate.now(), renewalDate);
    }

    // Check if member has multiple emails
    public boolean hasMultipleEmails() {
      return allEmails != null && allEmails.length > 1;
    }

    // Get all emails as formatted string
    public String getAllEmailsString() {
      if (allEmails == null) return primaryEmail;
      return String.join(", ", allEmails);
    }

    // Getters
    public String getLastName() { return lastName; }
    public String getFirstName() { return firstName; }
    public String getAddress() { return address; }
    public String getCity() { return city; }
    public String getState() { return state; }
    public String getZip() { return zip; }
    public String getPhone() { return phone; }
    public String getEmail() { return primaryEmail; }
    public String getPrimaryEmail() { return primaryEmail; }
    public String[] getAllEmails() { return allEmails; }
    public String getPaymentType() { return paymentType; }
    public LocalDate getRenewalDate() { return renewalDate; }
    public LocalDate getLastPaymentDate() { return lastPaymentDate; }
    public double getAmountPaid() { return amountPaid; }
  }

  /**
   * Email template class
   */
  public static class EmailTemplate {
    private String subject;
    private String body;

    public EmailTemplate(String subject, String body) {
      this.subject = subject;
      this.body = body;
    }

    public String getSubject() { return subject; }
    public String getBody() { return body; }
  }

  /**
   * Email templates for different categories
   */
  private static final Map<Integer, EmailTemplate> EMAIL_TEMPLATES = new HashMap<>();

  static {
    EMAIL_TEMPLATES.put(0, new EmailTemplate(
            "URGENT: Your IC Annual Membership Has Expired",
            "Dear {fullName},\n\n" +
                    "We hope this message finds you well. Our records indicate that your IC Annual Membership has expired and requires immediate renewal.\n\n" +
                    "Your membership details:\n" +
                    "Name: {fullName}\n" +
                    "Address: {address}\n" +
                    "Last Payment Date: {lastPaymentDate}\n" +
                    "Renewal Due Date: {renewalDate}\n\n" +
                    "Please renew your membership at your earliest convenience to continue enjoying all member benefits.\n\n" +
                    "To renew, please visit our website or contact us directly.\n\n" +
                    "Best regards,\n" +
                    "IC Annual Membership Team"
    ));

    EMAIL_TEMPLATES.put(30, new EmailTemplate(
            "Reminder: Your IC Annual Membership Expires in 30 Days",
            "Dear {fullName},\n\n" +
                    "We hope this message finds you well. This is a friendly reminder that your IC Annual Membership will expire in approximately 30 days.\n\n" +
                    "Your membership details:\n" +
                    "Name: {fullName}\n" +
                    "Address: {address}\n" +
                    "Last Payment Date: {lastPaymentDate}\n" +
                    "Renewal Due Date: {renewalDate}\n\n" +
                    "To ensure uninterrupted access to all member benefits, please renew your membership before the expiration date.\n\n" +
                    "To renew, please visit our website or contact us directly.\n\n" +
                    "Best regards,\n" +
                    "IC Annual Membership Team"
    ));

    EMAIL_TEMPLATES.put(60, new EmailTemplate(
            "Your IC Annual Membership Expires in 60 Days",
            "Dear {fullName},\n\n" +
                    "We hope this message finds you well. Your IC Annual Membership will expire in approximately 60 days.\n\n" +
                    "Your membership details:\n" +
                    "Name: {fullName}\n" +
                    "Address: {address}\n" +
                    "Last Payment Date: {lastPaymentDate}\n" +
                    "Renewal Due Date: {renewalDate}\n\n" +
                    "We wanted to give you advance notice so you can plan for renewal at your convenience.\n\n" +
                    "To renew, please visit our website or contact us directly.\n\n" +
                    "Best regards,\n" +
                    "IC Annual Membership Team"
    ));

    EMAIL_TEMPLATES.put(90, new EmailTemplate(
            "Early Renewal Notice: Your IC Annual Membership Expires in 90 Days",
            "Dear {fullName},\n\n" +
                    "We hope this message finds you well. Your IC Annual Membership will expire in approximately 90 days.\n\n" +
                    "Your membership details:\n" +
                    "Name: {fullName}\n" +
                    "Address: {address}\n" +
                    "Last Payment Date: {lastPaymentDate}\n" +
                    "Renewal Due Date: {renewalDate}\n\n" +
                    "This is an early reminder to help you plan ahead for your membership renewal.\n\n" +
                    "To renew, please visit our website or contact us directly.\n\n" +
                    "Best regards,\n" +
                    "IC Annual Membership Team"
    ));
  }

  /**
   * Create email session
   */
  private Session createEmailSession() {
    Properties props = new Properties();
    props.put("mail.smtp.auth", "true");
    props.put("mail.smtp.starttls.enable", "true");
    props.put("mail.smtp.host", SMTP_HOST);
    props.put("mail.smtp.port", SMTP_PORT);

    return Session.getInstance(props, new Authenticator() {
      @Override
      protected PasswordAuthentication getPasswordAuthentication() {
        return new PasswordAuthentication(EMAIL_USERNAME, EMAIL_PASSWORD);
      }
    });
  }

  /**
   * Load member data from Excel file
   */
  public List<Member> loadMemberData(String filename) throws IOException {
    members.clear();

    try (FileInputStream fis = new FileInputStream(filename)) {
      Workbook workbook;

      // Determine file type and create appropriate workbook
      if (filename.toLowerCase().endsWith(".xlsx")) {
        workbook = new XSSFWorkbook(fis);
      } else if (filename.toLowerCase().endsWith(".xls")) {
        workbook = new HSSFWorkbook(fis);
      } else {
        throw new IllegalArgumentException("Unsupported file format. Use .xlsx or .xls");
      }

      // Find the appropriate sheet
      Sheet sheet = null;
      String selectedSheetName = "";

      // First priority: Look for "Members" sheet
      for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
        String sheetName = workbook.getSheetName(i);
        if (sheetName.equalsIgnoreCase("Members")) {
          sheet = workbook.getSheetAt(i);
          selectedSheetName = sheetName;
          System.out.println("Found 'Members' sheet - using it");
          break;
        }
      }

      // Second priority: Look for the first visible sheet with data
      if (sheet == null) {
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
          String sheetName = workbook.getSheetName(i);
          if (!workbook.isSheetHidden(i)) {
            Sheet testSheet = workbook.getSheetAt(i);
            if (testSheet.getPhysicalNumberOfRows() > 1) { // Has more than just header
              sheet = testSheet;
              selectedSheetName = sheetName;
              System.out.println("Using visible sheet: " + sheetName);
              break;
            }
          }
        }
      }

      // Third priority: Look for hidden sheets with most data
      if (sheet == null) {
        int maxRows = 0;
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
          String sheetName = workbook.getSheetName(i);
          Sheet testSheet = workbook.getSheetAt(i);
          int rowCount = testSheet.getPhysicalNumberOfRows();
          if (rowCount > maxRows) {
            maxRows = rowCount;
            sheet = testSheet;
            selectedSheetName = sheetName;
          }
        }
        System.out.println("Using hidden sheet with most data: " + selectedSheetName + " (" + maxRows + " rows)");
      }

      // Last resort: Use first sheet
      if (sheet == null) {
        sheet = workbook.getSheetAt(0);
        selectedSheetName = workbook.getSheetName(0);
        System.out.println("Using first sheet as fallback: " + selectedSheetName);
      }

      System.out.println("Reading from sheet: '" + selectedSheetName + "'");
      System.out.println("Sheet has " + sheet.getPhysicalNumberOfRows() + " rows (including header)");

      // Read header row
      Row headerRow = sheet.getRow(0);
      if (headerRow == null) {
        throw new IllegalArgumentException("No header row found in Excel file");
      }

      Map<String, Integer> columnMap = createColumnMap(headerRow);

      // Process data rows
      for (int i = 1; i <= sheet.getLastRowNum(); i++) {
        Row row = sheet.getRow(i);
        if (row == null) continue;

        try {
          Member member = createMemberFromRow(row, columnMap);
          if (member != null && member.getPrimaryEmail() != null && !member.getPrimaryEmail().isEmpty()) {
            members.add(member);
          }
        } catch (Exception e) {
          System.err.println("Error processing row " + (i + 1) + ": " + e.getMessage());
        }
      }

      workbook.close();
    }

    System.out.println("Loaded " + members.size() + " members from " + filename);
    return members;
  }

  /**
   * Get all sheet names from Excel file
   */
  public List<String> getSheetNames(String filename) throws IOException {
    List<String> sheetNames = new ArrayList<>();

    try (FileInputStream fis = new FileInputStream(filename)) {
      Workbook workbook;

      if (filename.toLowerCase().endsWith(".xlsx")) {
        workbook = new XSSFWorkbook(fis);
      } else if (filename.toLowerCase().endsWith(".xls")) {
        workbook = new HSSFWorkbook(fis);
      } else {
        throw new IllegalArgumentException("Unsupported file format. Use .xlsx or .xls");
      }

      for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
        String sheetName = workbook.getSheetName(i);
        boolean isHidden = workbook.isSheetHidden(i);

        // Add sheet info to name for user clarity
        String displayName = sheetName;
        if (isHidden) {
          displayName += " (Hidden)";
        }

        sheetNames.add(displayName);
      }

      workbook.close();
    }

    return sheetNames;
  }

  /**
   * Load member data from specific sheet
   */
  public List<Member> loadMemberDataFromSheet(String filename, String sheetDisplayName) throws IOException {
    members.clear();

    // Extract actual sheet name (remove the display info)
    String actualSheetName = sheetDisplayName.split(" \\(")[0].split(" - ")[0];

    try (FileInputStream fis = new FileInputStream(filename)) {
      Workbook workbook;

      if (filename.toLowerCase().endsWith(".xlsx")) {
        workbook = new XSSFWorkbook(fis);
      } else if (filename.toLowerCase().endsWith(".xls")) {
        workbook = new HSSFWorkbook(fis);
      } else {
        throw new IllegalArgumentException("Unsupported file format. Use .xlsx or .xls");
      }

      // Find the sheet by name
      Sheet sheet = workbook.getSheet(actualSheetName);
      if (sheet == null) {
        throw new IllegalArgumentException("Sheet '" + actualSheetName + "' not found");
      }

      System.out.println("Loading from selected sheet: '" + actualSheetName + "'");
      System.out.println("Sheet has " + sheet.getPhysicalNumberOfRows() + " rows (including header)");

      // Read header row
      Row headerRow = sheet.getRow(0);
      if (headerRow == null) {
        throw new IllegalArgumentException("No header row found in sheet '" + actualSheetName + "'");
      }

      Map<String, Integer> columnMap = createColumnMap(headerRow);

      // Process data rows
      for (int i = 1; i <= sheet.getLastRowNum(); i++) {
        Row row = sheet.getRow(i);
        if (row == null) continue;

        try {
          Member member = createMemberFromRow(row, columnMap);
          if (member != null && member.getPrimaryEmail() != null && !member.getPrimaryEmail().isEmpty()) {
            members.add(member);
          }
        } catch (Exception e) {
          System.err.println("Error processing row " + (i + 1) + ": " + e.getMessage());
        }
      }

      workbook.close();
    }

    System.out.println("Loaded " + members.size() + " members from sheet '" + actualSheetName + "'");
    return members;
  }

  /**
   * Load member data from specific sheet with custom column mappings
   */
  public List<Member> loadMemberDataFromSheet(String filename, String sheetDisplayName, Map<String, String> customMappings) throws IOException {
    members.clear();

    // Extract actual sheet name (remove the display info)
    String actualSheetName = sheetDisplayName.split(" \\(")[0].split(" - ")[0];

    try (FileInputStream fis = new FileInputStream(filename)) {
      Workbook workbook;

      if (filename.toLowerCase().endsWith(".xlsx")) {
        workbook = new XSSFWorkbook(fis);
      } else if (filename.toLowerCase().endsWith(".xls")) {
        workbook = new HSSFWorkbook(fis);
      } else {
        throw new IllegalArgumentException("Unsupported file format. Use .xlsx or .xls");
      }

      // Find the sheet by name
      Sheet sheet = workbook.getSheet(actualSheetName);
      if (sheet == null) {
        throw new IllegalArgumentException("Sheet '" + actualSheetName + "' not found");
      }

      System.out.println("Loading from selected sheet with custom mappings: '" + actualSheetName + "'");
      System.out.println("Sheet has " + sheet.getPhysicalNumberOfRows() + " rows (including header)");

      // Read header row
      Row headerRow = sheet.getRow(0);
      if (headerRow == null) {
        throw new IllegalArgumentException("No header row found in sheet '" + actualSheetName + "'");
      }

      Map<String, Integer> columnMap = createCustomColumnMap(headerRow, customMappings);

      // Process data rows
      for (int i = 1; i <= sheet.getLastRowNum(); i++) {
        Row row = sheet.getRow(i);
        if (row == null) continue;

        try {
          Member member = createMemberFromRowWithCustomMapping(row, columnMap);
          if (member != null && member.getPrimaryEmail() != null && !member.getPrimaryEmail().isEmpty()) {
            members.add(member);
          }
        } catch (Exception e) {
          System.err.println("Error processing row " + (i + 1) + ": " + e.getMessage());
        }
      }

      workbook.close();
    }

    System.out.println("Loaded " + members.size() + " members from sheet '" + actualSheetName + "' with custom mappings");
    return members;
  }

  /**
   * Create custom column mapping from header row and user mappings
   */
  private Map<String, Integer> createCustomColumnMap(Row headerRow, Map<String, String> customMappings) {
    Map<String, Integer> columnMap = new HashMap<>();

    for (int i = 0; i < headerRow.getLastCellNum(); i++) {
      Cell cell = headerRow.getCell(i);
      if (cell != null) {
        String header = cell.getStringCellValue().trim();
        String systemField = customMappings.get(header);

        if (systemField != null && !systemField.equals("-- Select Field --") && !systemField.equals("Ignore Column")) {
          // Map system field to column index
          switch (systemField) {
            case "Name":
              columnMap.put("NAME", i);
              break;
            case "Email":
              columnMap.put("EMAIL", i);
              break;
            case "Phone":
              columnMap.put("PHONE", i);
              break;
            case "Address":
              columnMap.put("ADDRESS", i);
              break;
            case "Payment Type":
              columnMap.put("PAYMENT_TYPE", i);
              break;
            case "Date Paid":
              columnMap.put("DATE_PAID", i);
              break;
            case "Amount":
              columnMap.put("AMOUNT", i);
              break;
          }
          System.out.println("Mapped '" + header + "' to '" + systemField + "' at column " + i);
        }
      }
    }

    return columnMap;
  }

  /**
   * Create Member object from Excel row using custom mappings
   */
  private Member createMemberFromRowWithCustomMapping(Row row, Map<String, Integer> columnMap) {
    String fullName = getCellValueByMapping(row, columnMap, "NAME");
    String email = getCellValueByMapping(row, columnMap, "EMAIL");
    String phone = getCellValueByMapping(row, columnMap, "PHONE");
    String address = getCellValueByMapping(row, columnMap, "ADDRESS");
    String paymentType = getCellValueByMapping(row, columnMap, "PAYMENT_TYPE");

    // Handle multiple emails
    String primaryEmail = "";
    String[] allEmails = new String[0];

    if (!email.isEmpty()) {
      // Split emails by comma and clean them up
      String[] emailArray = email.split(",");
      allEmails = new String[emailArray.length];

      for (int i = 0; i < emailArray.length; i++) {
        allEmails[i] = emailArray[i].trim();
      }

      primaryEmail = allEmails[0]; // First email is primary
    }

    // Get payment date
    LocalDate paymentDate = getDateValueByMapping(row, columnMap, "DATE_PAID");

    // Amount paid
    double amountPaid = getNumericValueByMapping(row, columnMap, "AMOUNT");

    // Parse full name into first and last name
    String firstName = "";
    String lastName = "";
    if (!fullName.isEmpty()) {
      String[] nameParts = fullName.split("\\s+");
      if (nameParts.length >= 2) {
        firstName = nameParts[0];
        lastName = String.join(" ", Arrays.copyOfRange(nameParts, 1, nameParts.length));
      } else if (nameParts.length == 1) {
        firstName = nameParts[0];
        lastName = "";
      }
    }

    return new Member(lastName, firstName, address, "", "", "", // city, state, zip empty since address is combined
            phone, primaryEmail, allEmails, paymentType, paymentDate, amountPaid);
  }

  /**
   * Get cell value using custom mapping
   */
  private String getCellValueByMapping(Row row, Map<String, Integer> columnMap, String fieldName) {
    Integer colIndex = columnMap.get(fieldName);
    if (colIndex != null) {
      Cell cell = row.getCell(colIndex);
      if (cell != null) {
        switch (cell.getCellType()) {
          case STRING:
            String value = cell.getStringCellValue().trim();
            // Clean up payment type values
            if (fieldName.equals("PAYMENT_TYPE")) {
              if (value.toLowerCase().contains("annual")) {
                return "Annual";
              } else if (value.toLowerCase().contains("one-time")) {
                return "One-Time";
              }
            }
            return value;
          case NUMERIC:
            return String.valueOf((long) cell.getNumericCellValue());
          default:
            return "";
        }
      }
    }
    return "";
  }

  /**
   * Get date value using custom mapping
   */
  private LocalDate getDateValueByMapping(Row row, Map<String, Integer> columnMap, String fieldName) {
    Integer colIndex = columnMap.get(fieldName);
    if (colIndex != null) {
      Cell cell = row.getCell(colIndex);
      if (cell != null && cell.getCellType() == CellType.NUMERIC) {
        if (DateUtil.isCellDateFormatted(cell)) {
          Date date = cell.getDateCellValue();
          return date.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
        }
      }
    }
    return null;
  }

  /**
   * Get numeric value using custom mapping
   */
  private double getNumericValueByMapping(Row row, Map<String, Integer> columnMap, String fieldName) {
    Integer colIndex = columnMap.get(fieldName);
    if (colIndex != null) {
      Cell cell = row.getCell(colIndex);
      if (cell != null && cell.getCellType() == CellType.NUMERIC) {
        return cell.getNumericCellValue();
      }
    }
    return 0.0;
  }

  /**
   * Create column mapping from header row
   */
  private Map<String, Integer> createColumnMap(Row headerRow) {
    Map<String, Integer> columnMap = new HashMap<>();

    for (int i = 0; i < headerRow.getLastCellNum(); i++) {
      Cell cell = headerRow.getCell(i);
      if (cell != null) {
        String header = cell.getStringCellValue().trim().toUpperCase();
        columnMap.put(header, i);
        System.out.println("Found column: '" + header + "' at position " + i);
      }
    }

    return columnMap;
  }

  /**
   * Create Member object from Excel row
   */
  private Member createMemberFromRow(Row row, Map<String, Integer> columnMap) {
    String firstName = getCellValue(row, columnMap, "FIRST NAME");
    String lastName = getCellValue(row, columnMap, "LAST NAME");
    String address = getCellValue(row, columnMap, "ADDRESS");
    String phone = getCellValue(row, columnMap, "TEL NUMBER", "PHONE");
    String paymentType = getCellValue(row, columnMap, "PAYMENT TYPE");

    // Handle multiple emails
    String emailString = getCellValue(row, columnMap, "EMAIL");
    String primaryEmail = "";
    String[] allEmails = new String[0];

    if (!emailString.isEmpty()) {
      // Split emails by comma and clean them up
      String[] emailArray = emailString.split(",");
      allEmails = new String[emailArray.length];

      for (int i = 0; i < emailArray.length; i++) {
        allEmails[i] = emailArray[i].trim();
      }

      primaryEmail = allEmails[0]; // First email is primary
    }

    // Get payment date
    LocalDate paymentDate = getDateValue(row, columnMap, "DATE PAYED", "DATE PAID");

    // Amount paid - default to 0 since not in new format
    double amountPaid = getNumericValue(row, columnMap, "AMT PAID", "AMOUNT");

    return new Member(lastName, firstName, address, "", "", "", // city, state, zip empty since address is combined
            phone, primaryEmail, allEmails, paymentType, paymentDate, amountPaid);
  }

  /**
   * Get string value from cell
   */
  private String getCellValue(Row row, Map<String, Integer> columnMap, String... possibleHeaders) {
    for (String header : possibleHeaders) {
      Integer colIndex = columnMap.get(header);
      if (colIndex != null) {
        Cell cell = row.getCell(colIndex);
        if (cell != null) {
          switch (cell.getCellType()) {
            case STRING:
              String value = cell.getStringCellValue().trim();
              // Clean up payment type values
              if (value.toLowerCase().contains("annual")) {
                return "Annual";
              } else if (value.toLowerCase().contains("one-time")) {
                return "One-Time";
              }
              return value;
            case NUMERIC:
              return String.valueOf((long) cell.getNumericCellValue());
            default:
              return "";
          }
        }
      }
    }
    return "";
  }

  /**
   * Get date value from cell
   */
  private LocalDate getDateValue(Row row, Map<String, Integer> columnMap, String... possibleHeaders) {
    for (String header : possibleHeaders) {
      Integer colIndex = columnMap.get(header);
      if (colIndex != null) {
        Cell cell = row.getCell(colIndex);
        if (cell != null && cell.getCellType() == CellType.NUMERIC) {
          if (DateUtil.isCellDateFormatted(cell)) {
            Date date = cell.getDateCellValue();
            return date.toInstant().atZone(ZoneId.systemDefault()).toLocalDate();
          }
        }
      }
    }
    return null;
  }

  /**
   * Get numeric value from cell
   */
  private double getNumericValue(Row row, Map<String, Integer> columnMap, String... possibleHeaders) {
    for (String header : possibleHeaders) {
      Integer colIndex = columnMap.get(header);
      if (colIndex != null) {
        Cell cell = row.getCell(colIndex);
        if (cell != null && cell.getCellType() == CellType.NUMERIC) {
          return cell.getNumericCellValue();
        }
      }
    }
    return 0.0;
  }

  /**
   * Filter members by renewal category
   */
  public List<Member> filterMembersByCategory(int category) {
    return members.stream()
            .filter(member -> {
              long daysUntilRenewal = member.getDaysUntilRenewal();
              switch (category) {
                case 0: return daysUntilRenewal < 0; // Past due
                case 30: return daysUntilRenewal >= 0 && daysUntilRenewal <= 30;
                case 60: return daysUntilRenewal >= 31 && daysUntilRenewal <= 60;
                case 90: return daysUntilRenewal >= 61 && daysUntilRenewal <= 90;
                default: return false;
              }
            })
            .collect(Collectors.toList());
  }

  /**
   * Generate personalized email content
   */
  public String[] generateEmailContent(Member member, int category) {
    EmailTemplate template = EMAIL_TEMPLATES.get(category);
    if (template == null) {
      throw new IllegalArgumentException("Invalid category: " + category);
    }

    String subject = template.getSubject();
    String body = template.getBody()
            .replace("{fullName}", member.getFullName())
            .replace("{address}", member.getFullAddress())
            .replace("{lastPaymentDate}", member.getLastPaymentDate() != null ?
                    member.getLastPaymentDate().toString() : "N/A")
            .replace("{renewalDate}", member.getRenewalDate() != null ?
                    member.getRenewalDate().toString() : "N/A");

    return new String[]{subject, body};
  }

  /**
   * Send email to member
   */
  public boolean sendEmail(Member member, int category) {
    try {
      String[] emailContent = generateEmailContent(member, category);
      String subject = emailContent[0];
      String body = emailContent[1];

      Message message = new MimeMessage(emailSession);
      message.setFrom(new InternetAddress(EMAIL_USERNAME));
      message.setRecipients(Message.RecipientType.TO, InternetAddress.parse(member.getPrimaryEmail()));
      message.setSubject(subject);
      message.setText(body);

      Transport.send(message);
      System.out.println("Email sent to " + member.getFullName() + " (" + member.getPrimaryEmail() + ")");
      return true;

    } catch (Exception e) {
      System.err.println("Failed to send email to " + member.getFullName() + ": " + e.getMessage());
      return false;
    }
  }

  /**
   * Process renewals for specific category
   */
  public Map<String, Object> processRenewals(int category) {
    if (!Arrays.asList(0, 30, 60, 90).contains(category)) {
      throw new IllegalArgumentException("Invalid category. Must be 0, 30, 60, or 90");
    }

    List<Member> membersToNotify = filterMembersByCategory(category);
    System.out.println("Found " + membersToNotify.size() + " members in category " + category);

    List<Map<String, Object>> results = new ArrayList<>();
    int successCount = 0;

    for (Member member : membersToNotify) {
      Map<String, Object> result = new HashMap<>();
      result.put("member", member.getFullName());

      if (sendEmail(member, category)) {
        result.put("status", "sent");
        successCount++;
      } else {
        result.put("status", "failed");
      }

      results.add(result);
    }

    Map<String, Object> summary = new HashMap<>();
    summary.put("category", category);
    summary.put("totalMembers", membersToNotify.size());
    summary.put("successCount", successCount);
    summary.put("failureCount", membersToNotify.size() - successCount);
    summary.put("results", results);

    return summary;
  }

  /**
   * Update email credentials (for GUI)
   */
  public void updateEmailCredentials(String username, String password) {
    EMAIL_USERNAME = username;
    EMAIL_PASSWORD = password;
    this.emailSession = createEmailSession(); // Recreate session with new credentials
  }

  /**
   * Get loaded members (for GUI)
   */
  public List<Member> getMembers() {
    return members;
  }

  /**
   * Generate comprehensive renewal report
   */
  public void generateReport() {
    System.out.println("\n=== MEMBERSHIP RENEWAL REPORT ===");

    int[] categories = {0, 30, 60, 90};
    String[] categoryNames = {"Past Due", "Within 30 days", "Within 60 days", "Within 90 days"};

    for (int i = 0; i < categories.length; i++) {
      List<Member> categoryMembers = filterMembersByCategory(categories[i]);
      System.out.println("\n" + categoryNames[i] + ": " + categoryMembers.size() + " members");

      for (Member member : categoryMembers) {
        System.out.printf("  - %s (%s) - %d days%n",
                member.getFullName(),
                member.getPrimaryEmail(),
                member.getDaysUntilRenewal());
      }
    }
  }

  /**
   * Main method
   */
  public static void main(String[] args) {
    if (args.length != 2) {
      System.out.println("Usage: java MemberRenewalSystem <excel_file> <category>");
      System.out.println("Categories: 0 (past due), 30 (within 30 days), 60 (within 60 days), 90 (within 90 days)");
      System.exit(1);
    }

    String filename = args[0];
    int category;

    try {
      category = Integer.parseInt(args[1]);
    } catch (NumberFormatException e) {
      System.err.println("Invalid category. Must be a number (0, 30, 60, or 90)");
      System.exit(1);
      return;
    }

    if (!Arrays.asList(0, 30, 60, 90).contains(category)) {
      System.err.println("Invalid category. Must be 0, 30, 60, or 90");
      System.exit(1);
    }

    try {
      MemberRenewalSystem system = new MemberRenewalSystem();

      // Load member data
      system.loadMemberData(filename);

      // Process renewals
      Map<String, Object> results = system.processRenewals(category);

      // Print results
      System.out.println("\n=== RENEWAL PROCESSING RESULTS ===");
      System.out.println("Category: " + category);
      System.out.println("Total members: " + results.get("totalMembers"));
      System.out.println("Emails sent: " + results.get("successCount"));
      System.out.println("Failures: " + results.get("failureCount"));

      @SuppressWarnings("unchecked")
      List<Map<String, Object>> resultList = (List<Map<String, Object>>) results.get("results");
      for (Map<String, Object> result : resultList) {
        System.out.println(result.get("member") + ": " + result.get("status"));
      }

      // Generate comprehensive report
      system.generateReport();

    } catch (Exception e) {
      System.err.println("Error: " + e.getMessage());
      e.printStackTrace();
      System.exit(1);
    }
  }
}