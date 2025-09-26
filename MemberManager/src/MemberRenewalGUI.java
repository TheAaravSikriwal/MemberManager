// DELETE all your current imports and replace with these EXACT imports:

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.border.TitledBorder;
import javax.swing.filechooser.FileNameExtensionFilter;
import javax.swing.table.DefaultTableCellRenderer;
import javax.swing.table.DefaultTableModel;
import javax.swing.table.TableCellEditor;

// THESE ARE THE KEY IMPORTS YOU NEED:
import java.awt.Color;
import java.awt.Font;
import java.awt.BorderLayout;
import java.awt.FlowLayout;
import java.awt.GridLayout;
import java.awt.GridBagLayout;
import java.awt.GridBagConstraints;
import java.awt.Insets;
import java.awt.Dimension;
import java.awt.Component;
import java.awt.Container;
import java.awt.Desktop;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;

import java.io.*;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.*;
import java.util.List;
import java.util.Map;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.prefs.Preferences;
/**
 * Updated GUI Application for Member Renewal System
 */
public class MemberRenewalGUI extends JFrame {

  private MemberRenewalSystem renewalSystem;
  // Add this with your other instance variables (near the top of the class)
  private Map<String, String> customColumnMappings = null;
  // Excel Import Tab components
  private JTextField excelFileField;
  private JComboBox<String> sheetComboBox;
  private JTextField emailField;
  private JPasswordField passwordField;
  private JTextArea outputArea;
  private JRadioButton[] categoryButtons;
  private JLabel memberCountLabel;
  private JProgressBar progressBar;
  private JCheckBox testModeCheckBox;

  // Manual Management Tab components
  private JTable memberTable;
  private DefaultTableModel tableModel;
  private JTextField newMemberName;
  private JTextField newMemberEmail;
  private JTextField newMemberPhone;
  private JTextField newMemberAddress;
  private JTextField newRenewalDate;
  private JCheckBox newPaidStatus;
  private JRadioButton annualPaymentRadio;
  private JRadioButton oneTimePaymentRadio;

  // Search functionality components
  private JTextField searchField;
  private JButton searchButton;
  private JButton clearSearchButton;
  private JLabel searchResultsLabel;
  private JComboBox<String> paymentTypeFilter;
  private DefaultTableModel originalTableModel;
  private boolean isSearchActive = false;

  // Dataset management
  private String currentDatasetName = "New Dataset";
  private String currentDatasetPath = null;
  private boolean hasUnsavedChanges = false;
  private JLabel datasetLabel;
  private JLabel statusLabel;
  private JLabel importSourceLabel;

  private Preferences prefs;

  private List<FormatEditorDialog.CustomColumn> customColumns = new ArrayList<>();
  private Set<String> hiddenStandardColumns = new HashSet<>();
  private String[] currentTableStructure = null;

  public MemberRenewalGUI() {
    prefs = Preferences.userNodeForPackage(MemberRenewalGUI.class);
    renewalSystem = new MemberRenewalSystem();
    initializeGUI();
    loadSettings();
  }

  private void initializeGUI() {
    setTitle("IC Annual Member Renewal System");
    setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
    setSize(1200, 900);
    setLocationRelativeTo(null);

    // Create tabbed pane
    JTabbedPane tabbedPane = new JTabbedPane();
    tabbedPane.addTab("Excel Import", createExcelImportTab());
    tabbedPane.addTab("Manual Management", createManualManagementTab());

    add(tabbedPane);
  }

  private JPanel createExcelImportTab() {
    JPanel panel = new JPanel(new BorderLayout());
    panel.setBorder(new EmptyBorder(10, 10, 10, 10));

    // File selection
    JPanel filePanel = new JPanel(new BorderLayout());
    filePanel.setBorder(new TitledBorder("Excel File Selection"));

    excelFileField = new JTextField();
    excelFileField.setEditable(false);

    JButton selectFileButton = new JButton("Select Excel File");
    selectFileButton.addActionListener(this::selectExcelFile);

    filePanel.add(excelFileField, BorderLayout.CENTER);
    filePanel.add(selectFileButton, BorderLayout.EAST);

    // Sheet selection
    JPanel sheetPanel = new JPanel(new BorderLayout());
    sheetPanel.setBorder(new TitledBorder("Sheet Selection"));

    sheetComboBox = new JComboBox<>();
    sheetComboBox.setEnabled(false);
    sheetComboBox.addActionListener(this::onSheetSelected);

    sheetPanel.add(sheetComboBox, BorderLayout.CENTER);

    // Email config
    JPanel emailPanel = new JPanel(new GridLayout(2, 2, 5, 5));
    emailPanel.setBorder(new TitledBorder("Email Configuration"));

    emailField = new JTextField();
    passwordField = new JPasswordField();

    emailPanel.add(new JLabel("Email:"));
    emailPanel.add(emailField);
    emailPanel.add(new JLabel("Password:"));
    emailPanel.add(passwordField);

    // Categories - UPDATED SECTION
    JPanel categoryPanel = new JPanel(new GridLayout(3, 2, 10, 10));
    categoryPanel.setBorder(new TitledBorder("Select Category"));

    categoryButtons = new JRadioButton[5];
    ButtonGroup categoryGroup = new ButtonGroup();

    // Add "All Members" option first
    categoryButtons[0] = new JRadioButton("All Members", true);
    categoryButtons[1] = new JRadioButton("Past Due");
    categoryButtons[2] = new JRadioButton("Within 30 Days");
    categoryButtons[3] = new JRadioButton("Within 60 Days");
    categoryButtons[4] = new JRadioButton("Within 90 Days");

    for (JRadioButton button : categoryButtons) {
      categoryGroup.add(button);
      categoryPanel.add(button);
      button.addActionListener(e -> updateMemberCount());
    }

    // Controls
    JPanel controlPanel = new JPanel(new FlowLayout());
    controlPanel.setBorder(new TitledBorder("Actions"));

    memberCountLabel = new JLabel("Members found: 0");
    testModeCheckBox = new JCheckBox("Test Mode", true);

    JButton previewButton = new JButton("Preview");
    previewButton.addActionListener(this::previewMembers);

    JButton sendButton = new JButton("Send Emails");
    sendButton.addActionListener(this::sendEmails);

    JButton importToManualButton = new JButton("Import to Manual Management");
    importToManualButton.addActionListener(this::importExcelToManual);
    importToManualButton.setBackground(new Color(0, 150, 0));
    importToManualButton.setForeground(Color.WHITE);
    importToManualButton.setToolTipText("Import Excel data to Manual Management tab for editing");

    JButton formatSettingsButton = new JButton("Format Settings");
    formatSettingsButton.addActionListener(this::openFormatEditor);
    formatSettingsButton.setBackground(new Color(155, 89, 182));
    formatSettingsButton.setForeground(Color.WHITE);
    formatSettingsButton.setToolTipText("Configure how Excel columns map to system fields");

    controlPanel.add(formatSettingsButton);


    controlPanel.add(memberCountLabel);
    controlPanel.add(testModeCheckBox);
    controlPanel.add(previewButton);
    controlPanel.add(sendButton);
    controlPanel.add(importToManualButton);

    // Output
    JPanel outputPanel = new JPanel(new BorderLayout());
    outputPanel.setBorder(new TitledBorder("Output"));

    outputArea = new JTextArea(10, 50);
    outputArea.setEditable(false);
    outputArea.setFont(new Font(Font.MONOSPACED, Font.PLAIN, 12));

    JScrollPane scrollPane = new JScrollPane(outputArea);
    outputPanel.add(scrollPane, BorderLayout.CENTER);

    // Progress
    progressBar = new JProgressBar();
    progressBar.setStringPainted(true);
    progressBar.setString("Ready");

    // Layout
    JPanel topPanel = new JPanel(new GridLayout(3, 1, 5, 5));
    topPanel.add(filePanel);
    topPanel.add(sheetPanel);
    topPanel.add(emailPanel);

    JPanel middlePanel = new JPanel(new BorderLayout());
    middlePanel.add(categoryPanel, BorderLayout.NORTH);
    middlePanel.add(controlPanel, BorderLayout.CENTER);

    panel.add(topPanel, BorderLayout.NORTH);
    panel.add(middlePanel, BorderLayout.CENTER);
    panel.add(outputPanel, BorderLayout.SOUTH);

    return panel;
  }

  private JPanel createManualManagementTab() {
    JPanel panel = new JPanel(new BorderLayout());
    panel.setBorder(new EmptyBorder(10, 10, 10, 10));

    // Dataset management
    JPanel datasetPanel = new JPanel(new BorderLayout());
    datasetPanel.setBorder(new TitledBorder("Dataset Management"));

    JPanel infoPanel = new JPanel(new FlowLayout(FlowLayout.LEFT));
    datasetLabel = new JLabel("Dataset: " + currentDatasetName);
    statusLabel = new JLabel("●");
    statusLabel.setForeground(Color.GREEN);

    infoPanel.add(datasetLabel);
    infoPanel.add(statusLabel);

    JPanel buttonPanel = new JPanel(new FlowLayout(FlowLayout.RIGHT));

    JButton newButton = new JButton("New");
    newButton.addActionListener(this::newDataset);

    JButton openButton = new JButton("Open");
    openButton.addActionListener(this::openDataset);

    JButton saveButton = new JButton("Save");
    saveButton.addActionListener(this::saveDataset);

    JButton saveAsButton = new JButton("Save As");
    saveAsButton.addActionListener(this::saveAsDataset);

    JButton recentFilesButton = new JButton("Recent Files");
    recentFilesButton.addActionListener(this::showRecentFiles);
    recentFilesButton.setBackground(new Color(100, 150, 200));
    recentFilesButton.setForeground(Color.WHITE);

    buttonPanel.add(newButton);
    buttonPanel.add(openButton);
    buttonPanel.add(saveButton);
    buttonPanel.add(saveAsButton);
    buttonPanel.add(recentFilesButton);

    datasetPanel.add(infoPanel, BorderLayout.WEST);
    datasetPanel.add(buttonPanel, BorderLayout.EAST);

    // Search panel
    JPanel searchPanel = new JPanel(new BorderLayout());
    searchPanel.setBorder(new TitledBorder("Search & Filter Members"));

    JPanel searchInputPanel = new JPanel(new FlowLayout(FlowLayout.LEFT));

    searchField = new JTextField(20);
    searchField.setToolTipText("Enter name to search for");
    searchField.addActionListener(this::searchMembers);

    searchButton = new JButton("Search");
    searchButton.addActionListener(this::searchMembers);
    searchButton.setBackground(new Color(0, 120, 200));
    searchButton.setForeground(Color.WHITE);

    clearSearchButton = new JButton("Clear Search");
    clearSearchButton.addActionListener(this::clearSearch);
    clearSearchButton.setEnabled(false);

    paymentTypeFilter = new JComboBox<>(new String[]{"All Payment Types", "Annual", "One-Time"});
    paymentTypeFilter.addActionListener(this::filterByPaymentType);
    paymentTypeFilter.setToolTipText("Filter by payment type");

    searchResultsLabel = new JLabel("Showing all members");
    searchResultsLabel.setFont(new Font(Font.SANS_SERIF, Font.ITALIC, 12));

    searchInputPanel.add(new JLabel("Search:"));
    searchInputPanel.add(searchField);
    searchInputPanel.add(searchButton);
    searchInputPanel.add(new JLabel("  Filter:"));
    searchInputPanel.add(paymentTypeFilter);
    searchInputPanel.add(clearSearchButton);

    searchPanel.add(searchInputPanel, BorderLayout.WEST);
    searchPanel.add(searchResultsLabel, BorderLayout.EAST);

    // Add member form
    JPanel addPanel = new JPanel(new GridBagLayout());
    addPanel.setBorder(new TitledBorder("Add New Member"));

    GridBagConstraints gbc = new GridBagConstraints();
    gbc.insets = new Insets(5, 5, 5, 5);
    gbc.anchor = GridBagConstraints.WEST;

    newMemberName = new JTextField(15);
    newMemberEmail = new JTextField(15);
    newMemberPhone = new JTextField(15);
    newMemberAddress = new JTextField(15);
    newRenewalDate = new JTextField(15);
    newPaidStatus = new JCheckBox("Paid");

    annualPaymentRadio = new JRadioButton("Annual Payment", true);
    oneTimePaymentRadio = new JRadioButton("One-Time Payment", false);
    ButtonGroup paymentTypeGroup = new ButtonGroup();
    paymentTypeGroup.add(annualPaymentRadio);
    paymentTypeGroup.add(oneTimePaymentRadio);

    annualPaymentRadio.addActionListener(e -> {
      newRenewalDate.setEnabled(true);
      newRenewalDate.setBackground(Color.WHITE);
    });

    oneTimePaymentRadio.addActionListener(e -> {
      newRenewalDate.setEnabled(false);
      newRenewalDate.setBackground(Color.LIGHT_GRAY);
      newRenewalDate.setText("");
    });

    // Layout components
    gbc.gridx = 0; gbc.gridy = 0;
    addPanel.add(new JLabel("Full Name:"), gbc);
    gbc.gridx = 1;
    addPanel.add(newMemberName, gbc);

    gbc.gridx = 2;
    addPanel.add(new JLabel("Email:"), gbc);
    gbc.gridx = 3;
    addPanel.add(newMemberEmail, gbc);

    gbc.gridx = 0; gbc.gridy = 1;
    addPanel.add(new JLabel("Phone:"), gbc);
    gbc.gridx = 1;
    addPanel.add(newMemberPhone, gbc);

    gbc.gridx = 2;
    addPanel.add(new JLabel("Address:"), gbc);
    gbc.gridx = 3;
    addPanel.add(newMemberAddress, gbc);

    gbc.gridx = 0; gbc.gridy = 2;
    addPanel.add(new JLabel("Payment Type:"), gbc);
    gbc.gridx = 1;
    JPanel paymentTypePanel = new JPanel(new FlowLayout(FlowLayout.LEFT, 0, 0));
    paymentTypePanel.add(annualPaymentRadio);
    paymentTypePanel.add(oneTimePaymentRadio);
    addPanel.add(paymentTypePanel, gbc);

    gbc.gridx = 2;
    addPanel.add(new JLabel("Renewal Date (YYYY-MM-DD):"), gbc);
    gbc.gridx = 3;
    addPanel.add(newRenewalDate, gbc);

    gbc.gridx = 0; gbc.gridy = 3;
    addPanel.add(newPaidStatus, gbc);

    JButton addButton = new JButton("Add Member");
    addButton.addActionListener(this::addMember);
    gbc.gridx = 1;
    addButton.setBackground(new Color(0, 120, 0));
    addButton.setForeground(Color.WHITE);
    addPanel.add(addButton, gbc);

    // Member table
    String[] columns = {"Name", "Email", "Phone", "Address", "Payment Type", "Renewal Date", "Paid", "Days Until Renewal", "Status"};
    tableModel = new DefaultTableModel(columns, 0) {
      @Override
      public boolean isCellEditable(int row, int column) {
        return column != 7 && column != 8;
      }

      @Override
      public Class<?> getColumnClass(int column) {
        if (column == 6) return Boolean.class;
        return String.class;
      }

      @Override
      public void setValueAt(Object value, int row, int column) {
        super.setValueAt(value, row, column);

        if (column == 4 || column == 5 || column == 6) {
          if (column == 4) {
            String paymentType = (String) value;
            if ("One-Time".equals(paymentType)) {
              super.setValueAt("", row, 5);
            }
          }
          recalculateRow(row);
          markAsModified();
        }
      }
    };

    memberTable = new JTable(tableModel);
    memberTable.setRowHeight(25);
    memberTable.setDefaultRenderer(String.class, new StatusTableCellRenderer());

    setupTableEditors();

    JScrollPane tableScrollPane = new JScrollPane(memberTable);
    tableScrollPane.setPreferredSize(new Dimension(0, 300));

    JPanel tablePanel = new JPanel(new BorderLayout());
    tablePanel.setBorder(new TitledBorder("Members"));
    tablePanel.add(tableScrollPane, BorderLayout.CENTER);

    // Table buttons
    JPanel tableButtonPanel = new JPanel(new FlowLayout());

    JButton deleteButton = new JButton("Delete Selected");
    deleteButton.addActionListener(this::deleteMember);

    JButton clearButton = new JButton("Clear All");
    clearButton.addActionListener(this::clearAll);

    JButton exportExcelButton = new JButton("Export to Excel");
    exportExcelButton.addActionListener(this::exportToExcel);
    exportExcelButton.setBackground(new Color(0, 120, 0));
    exportExcelButton.setForeground(Color.WHITE);

    JButton openInExcelButton = new JButton("Open in Excel");
    openInExcelButton.addActionListener(this::openInExcel);
    openInExcelButton.setBackground(new Color(0, 100, 200));
    openInExcelButton.setForeground(Color.WHITE);

    tableButtonPanel.add(deleteButton);
    tableButtonPanel.add(clearButton);
    tableButtonPanel.add(exportExcelButton);
    tableButtonPanel.add(openInExcelButton);

    tablePanel.add(tableButtonPanel, BorderLayout.SOUTH);

    // Layout
    JPanel topPanel = new JPanel(new BorderLayout());
    topPanel.add(datasetPanel, BorderLayout.NORTH);
    topPanel.add(searchPanel, BorderLayout.CENTER);
    topPanel.add(addPanel, BorderLayout.SOUTH);

    panel.add(topPanel, BorderLayout.NORTH);
    panel.add(tablePanel, BorderLayout.CENTER);

    return panel;
  }

  /**
   * Email dropdown editor class
   */
  class EmailDropdownEditor extends AbstractCellEditor implements TableCellEditor {
    private JComboBox<String> comboBox;
    private JTextField textField;
    private boolean isMultipleEmails;

    @Override
    public Component getTableCellEditorComponent(JTable table, Object value, boolean isSelected, int row, int column) {
      String currentEmail = (String) value;

      if (currentEmail != null && currentEmail.contains(",")) {
        isMultipleEmails = true;
        String[] emails = currentEmail.split(",");
        for (int i = 0; i < emails.length; i++) {
          emails[i] = emails[i].trim();
        }

        comboBox = new JComboBox<>(emails);
        comboBox.setSelectedItem(emails[0]);
        return comboBox;
      } else {
        isMultipleEmails = false;
        textField = new JTextField(currentEmail);
        return textField;
      }
    }

    @Override
    public Object getCellEditorValue() {
      if (isMultipleEmails && comboBox != null) {
        return comboBox.getSelectedItem();
      } else if (textField != null) {
        return textField.getText();
      }
      return null;
    }
  }

  private void setupTableEditors() {
    if (memberTable == null || memberTable.getColumnModel() == null) return;

    JComboBox<String> paymentTypeCombo = new JComboBox<>(new String[]{"Annual", "One-Time"});
    memberTable.getColumnModel().getColumn(4).setCellEditor(new DefaultCellEditor(paymentTypeCombo));

    memberTable.getColumnModel().getColumn(1).setCellEditor(new EmailDropdownEditor());

    memberTable.getColumnModel().getColumn(6).setCellRenderer(new DefaultTableCellRenderer() {
      @Override
      public Component getTableCellRendererComponent(JTable table, Object value, boolean isSelected, boolean hasFocus, int row, int column) {
        JCheckBox checkBox = new JCheckBox();
        checkBox.setSelected(value != null && (Boolean) value);
        checkBox.setHorizontalAlignment(JCheckBox.CENTER);
        checkBox.setOpaque(true);

        if (isSelected) {
          checkBox.setBackground(table.getSelectionBackground());
          checkBox.setForeground(table.getSelectionForeground());
        } else {
          checkBox.setBackground(table.getBackground());
          checkBox.setForeground(table.getForeground());
        }

        return checkBox;
      }
    });

    memberTable.getColumnModel().getColumn(6).setCellEditor(new DefaultCellEditor(new JCheckBox()));
  }

  class StatusTableCellRenderer extends DefaultTableCellRenderer {
    @Override
    public Component getTableCellRendererComponent(JTable table, Object value, boolean isSelected, boolean hasFocus, int row, int column) {
      Component c = super.getTableCellRendererComponent(table, value, isSelected, hasFocus, row, column);

      if (column == 8) {
        String status = (String) value;
        if (status != null) {
          if (status.contains("One-Time")) {
            if (status.contains("UNPAID")) {
              c.setBackground(isSelected ? Color.RED.darker() : new Color(255, 180, 180));
            } else {
              c.setBackground(isSelected ? Color.GREEN.darker() : new Color(180, 255, 180));
            }
            c.setForeground(Color.BLACK);
          } else if (status.contains("OVERDUE") && status.contains("UNPAID")) {
            c.setBackground(isSelected ? Color.RED.darker() : new Color(255, 200, 200));
            c.setForeground(Color.BLACK);
          } else if (status.contains("OVERDUE") && status.contains("PAID")) {
            c.setBackground(isSelected ? Color.ORANGE.darker() : new Color(255, 230, 150));
            c.setForeground(Color.BLACK);
          } else if (status.contains("DUE TODAY")) {
            c.setBackground(isSelected ? Color.YELLOW.darker() : new Color(255, 255, 150));
            c.setForeground(Color.BLACK);
          } else if (status.contains("DUE IN") && status.contains("UNPAID")) {
            c.setBackground(isSelected ? Color.CYAN.darker() : new Color(200, 240, 255));
            c.setForeground(Color.BLACK);
          } else if (status.contains("CURRENT") && status.contains("PAID")) {
            c.setBackground(isSelected ? Color.GREEN.darker() : new Color(200, 255, 200));
            c.setForeground(Color.BLACK);
          } else {
            c.setBackground(isSelected ? table.getSelectionBackground() : table.getBackground());
            c.setForeground(isSelected ? table.getSelectionForeground() : table.getForeground());
          }
        }
      } else if (column == 7) {
        if (value instanceof Long || value instanceof Integer) {
          long days = ((Number) value).longValue();
          if (days < 0) {
            c.setForeground(Color.RED);
            setText(days + " (OVERDUE)");
          } else if (days == 0) {
            c.setForeground(Color.ORANGE);
            setText(days + " (DUE TODAY)");
          } else if (days <= 30) {
            c.setForeground(new Color(255, 140, 0));
            setText(days + " (DUE SOON)");
          } else {
            c.setForeground(Color.GREEN.darker());
            setText(days + " (CURRENT)");
          }
        } else {
          c.setForeground(Color.BLACK);
        }

        if (!isSelected) {
          c.setBackground(table.getBackground());
        }
      } else {
        c.setBackground(isSelected ? table.getSelectionBackground() : table.getBackground());
        c.setForeground(isSelected ? table.getSelectionForeground() : table.getForeground());
      }

      return c;
    }
  }

  // Excel Import Event Handlers
  private void selectExcelFile(ActionEvent e) {
    JFileChooser fileChooser = new JFileChooser();
    fileChooser.setFileFilter(new FileNameExtensionFilter("Excel Files", "xlsx", "xls"));

    if (fileChooser.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
      File selectedFile = fileChooser.getSelectedFile();
      excelFileField.setText(selectedFile.getAbsolutePath());
      loadExcelSheets();
    }
  }

  private void loadExcelSheets() {
    String filePath = excelFileField.getText();
    if (filePath.isEmpty()) return;

    try {
      List<String> sheetNames = renewalSystem.getSheetNames(filePath);
      sheetComboBox.removeAllItems();
      sheetComboBox.addItem("-- Select Sheet --");

      for (String sheetName : sheetNames) {
        sheetComboBox.addItem(sheetName);
      }

      sheetComboBox.setEnabled(true);
      appendOutput("Excel sheets loaded.");
    } catch (Exception ex) {
      appendOutput("Error loading Excel sheets: " + ex.getMessage());
    }
  }

  private void onSheetSelected(ActionEvent e) {
    String selectedSheet = (String) sheetComboBox.getSelectedItem();
    if (selectedSheet != null && !selectedSheet.equals("-- Select Sheet --")) {
      try {
        if (customColumnMappings != null) {
          renewalSystem.loadMemberDataFromSheet(excelFileField.getText(), selectedSheet, customColumnMappings);
          appendOutput("Sheet loaded with custom mappings: " + selectedSheet);
        } else {
          renewalSystem.loadMemberDataFromSheet(excelFileField.getText(), selectedSheet);
          appendOutput("Sheet loaded: " + selectedSheet);
        }
        updateMemberCount();
      } catch (Exception ex) {
        appendOutput("Error loading sheet: " + ex.getMessage());
      }
    }
  }

  private int getSelectedCategory() {
    for (int i = 0; i < categoryButtons.length; i++) {
      if (categoryButtons[i].isSelected()) {
        if (i == 0) return -1;
        if (i == 1) return 0;
        if (i == 2) return 30;
        if (i == 3) return 60;
        if (i == 4) return 90;
      }
    }
    return -1;
  }

  private void updateMemberCount() {
    if (renewalSystem.getMembers().isEmpty()) {
      memberCountLabel.setText("Members found: 0");
      return;
    }

    int category = getSelectedCategory();

    if (category == -1) {
      int totalCount = renewalSystem.getMembers().size();
      memberCountLabel.setText("Members found: " + totalCount + " (All Members)");
    } else {
      List<MemberRenewalSystem.Member> members = renewalSystem.filterMembersByCategory(category);
      String categoryName = getCategoryDisplayName(category);
      memberCountLabel.setText("Members found: " + members.size() + " (" + categoryName + ")");
    }
  }

  private String getCategoryDisplayName(int category) {
    switch (category) {
      case 0: return "Past Due";
      case 30: return "Within 30 Days";
      case 60: return "Within 60 Days";
      case 90: return "Within 90 Days";
      default: return "All Members";
    }
  }

  private void previewMembers(ActionEvent e) {
    if (renewalSystem.getMembers().isEmpty()) {
      appendOutput("No members loaded.");
      return;
    }

    int category = getSelectedCategory();
    List<MemberRenewalSystem.Member> members;

    if (category == -1) {
      members = renewalSystem.getMembers();
      appendOutput("=== PREVIEW - ALL MEMBERS ===");
    } else {
      members = renewalSystem.filterMembersByCategory(category);
      appendOutput("=== PREVIEW - " + getCategoryDisplayName(category).toUpperCase() + " ===");
    }

    if (members.isEmpty()) {
      appendOutput("No members found for selected category.");
      return;
    }

    members.sort((m1, m2) -> Long.compare(m1.getDaysUntilRenewal(), m2.getDaysUntilRenewal()));

    for (MemberRenewalSystem.Member member : members) {
      long daysUntilRenewal = member.getDaysUntilRenewal();
      boolean assumedPaid = daysUntilRenewal > -30;
      String status = getStatusString(daysUntilRenewal, assumedPaid);

      appendOutput(String.format("- %s (%s) - %d days - %s",
              member.getFullName(),
              member.getPrimaryEmail(),
              daysUntilRenewal,
              status));
    }
    appendOutput("=== END PREVIEW ===");
  }

  private void sendEmails(ActionEvent e) {
    if (renewalSystem.getMembers().isEmpty()) {
      appendOutput("No members loaded.");
      return;
    }

    if (emailField.getText().isEmpty()) {
      appendOutput("Please enter email credentials.");
      return;
    }

    int category = getSelectedCategory();

    if (category == -1) {
      JOptionPane.showMessageDialog(this,
              "Cannot send emails to 'All Members'.\n\n" +
                      "Please select a specific category (Past Due, Within 30 Days, etc.)\n" +
                      "so the system knows which email template to use.\n\n" +
                      "Different categories use different email templates:\n" +
                      "• Past Due: Urgent renewal notice\n" +
                      "• Within 30 Days: Friendly reminder\n" +
                      "• Within 60-90 Days: Advance notice",
              "Select Specific Category",
              JOptionPane.WARNING_MESSAGE);
      return;
    }

    List<MemberRenewalSystem.Member> members = renewalSystem.filterMembersByCategory(category);

    if (members.isEmpty()) {
      appendOutput("No members found for selected category.");
      return;
    }

    if (testModeCheckBox.isSelected()) {
      appendOutput("TEST MODE: Would send " + members.size() + " emails (" + getCategoryDisplayName(category) + ")");
      for (MemberRenewalSystem.Member member : members) {
        appendOutput("TEST: " + member.getFullName() + " (" + member.getPrimaryEmail() + ")");
      }
    } else {
      renewalSystem.updateEmailCredentials(emailField.getText(),
              new String(passwordField.getPassword()));

      try {
        Map<String, Object> results = renewalSystem.processRenewals(category);

        appendOutput("\n=== EMAIL SENDING RESULTS ===");
        appendOutput("Category: " + getCategoryDisplayName(category));
        appendOutput("Total members: " + results.get("totalMembers"));
        appendOutput("Emails sent: " + results.get("successCount"));
        appendOutput("Failures: " + results.get("failureCount"));

        @SuppressWarnings("unchecked")
        List<Map<String, Object>> resultList = (List<Map<String, Object>>) results.get("results");
        for (Map<String, Object> result : resultList) {
          appendOutput(result.get("member") + ": " + result.get("status"));
        }
        appendOutput("=== END RESULTS ===");

      } catch (Exception ex) {
        appendOutput("Error sending emails: " + ex.getMessage());
        JOptionPane.showMessageDialog(this,
                "Error sending emails: " + ex.getMessage(),
                "Email Error",
                JOptionPane.ERROR_MESSAGE);
      }
    }
  }

  private void importExcelToManual(ActionEvent e) {
    if (renewalSystem.getMembers().isEmpty()) {
      JOptionPane.showMessageDialog(this,
              "No Excel data loaded. Please select and load an Excel sheet first.",
              "No Data",
              JOptionPane.WARNING_MESSAGE);
      return;
    }

    if (tableModel.getRowCount() > 0) {
      int result = JOptionPane.showConfirmDialog(this,
              "Manual Management already has " + tableModel.getRowCount() + " members.\n" +
                      "How would you like to import the Excel data?",
              "Import Excel Data",
              JOptionPane.YES_NO_CANCEL_OPTION,
              JOptionPane.QUESTION_MESSAGE);

      if (result == JOptionPane.CANCEL_OPTION) {
        return;
      } else if (result == JOptionPane.YES_OPTION) {
        importExcelDataToManual(false);
      } else {
        importExcelDataToManual(true);
      }
    } else {
      importExcelDataToManual(false);
    }
  }

  private void importExcelDataToManual(boolean clearExisting) {
    if (clearExisting) {
      tableModel.setRowCount(0);
      appendOutput("Cleared existing manual management data");
    }

    String excelFileName = new File(excelFileField.getText()).getName();
    String selectedSheet = (String) sheetComboBox.getSelectedItem();
    String sourceInfo = "Excel: " + excelFileName;
    if (selectedSheet != null && !selectedSheet.equals("-- Select Sheet --")) {
      String cleanSheetName = selectedSheet.split(" - ")[0];
      sourceInfo += " → " + cleanSheetName;
    }

    int importedCount = 0;
    int skippedCount = 0;

    for (MemberRenewalSystem.Member member : renewalSystem.getMembers()) {
      if (!clearExisting && memberExistsInManual(member.getPrimaryEmail())) {
        skippedCount++;
        continue;
      }

      long daysUntilRenewal = member.getDaysUntilRenewal();
      boolean assumedPaid = daysUntilRenewal > -30;
      String status = getStatusString(daysUntilRenewal, assumedPaid);

      String displayEmail = member.getPrimaryEmail();
      if (member.hasMultipleEmails()) {
        displayEmail = member.getAllEmailsString();
      }

      Object[] rowData = {
              member.getFullName(),
              displayEmail,
              member.getPhone() != null ? member.getPhone() : "",
              member.getFullAddress(),
              member.getPaymentType(),
              member.getRenewalDate() != null ? member.getRenewalDate().toString() : "",
              assumedPaid,
              "One-Time".equals(member.getPaymentType()) ? "" : daysUntilRenewal,
              status
      };

      tableModel.addRow(rowData);
      importedCount++;
    }

    markAsModified();
    updateImportSourceLabel(sourceInfo);

    String message = String.format("Import complete!\nImported: %d members\nSkipped (duplicates): %d members",
            importedCount, skippedCount);

    appendOutput(message);
    JOptionPane.showMessageDialog(this, message, "Import Complete", JOptionPane.INFORMATION_MESSAGE);

    Container parent = this.getContentPane();
    if (parent instanceof JTabbedPane) {
      ((JTabbedPane) parent).setSelectedIndex(1);
    } else {
      Component[] components = parent.getComponents();
      for (Component comp : components) {
        if (comp instanceof JTabbedPane) {
          ((JTabbedPane) comp).setSelectedIndex(1);
          break;
        }
      }
    }
  }

  private boolean memberExistsInManual(String email) {
    for (int i = 0; i < tableModel.getRowCount(); i++) {
      String existingEmail = (String) tableModel.getValueAt(i, 1);
      if (existingEmail != null) {
        if (existingEmail.contains(",")) {
          String[] emails = existingEmail.split(",");
          for (String e : emails) {
            if (e.trim().equalsIgnoreCase(email)) {
              return true;
            }
          }
        } else if (existingEmail.equalsIgnoreCase(email)) {
          return true;
        }
      }
    }
    return false;
  }

  private void recalculateRow(int row) {
    String paymentType = (String) tableModel.getValueAt(row, 4);
    String renewalDateStr = (String) tableModel.getValueAt(row, 5);
    Boolean paid = (Boolean) tableModel.getValueAt(row, 6);

    if (paid == null) paid = false;

    if ("One-Time".equals(paymentType)) {
      tableModel.setValueAt("", row, 7);
      String status = paid ? "PAID - One-Time" : "UNPAID - One-Time";
      tableModel.setValueAt(status, row, 8);
    } else {
      if (!renewalDateStr.isEmpty()) {
        try {
          LocalDate renewalDate = LocalDate.parse(renewalDateStr);
          long daysUntilRenewal = java.time.temporal.ChronoUnit.DAYS.between(LocalDate.now(), renewalDate);
          String status = getStatusString(daysUntilRenewal, paid);

          tableModel.setValueAt(daysUntilRenewal, row, 7);
          tableModel.setValueAt(status, row, 8);
        } catch (Exception ex) {
          tableModel.setValueAt("Invalid Date", row, 7);
          tableModel.setValueAt("ERROR - Invalid Date", row, 8);
        }
      } else {
        tableModel.setValueAt("", row, 7);
        tableModel.setValueAt(paid ? "PAID - No Date" : "UNPAID - No Date", row, 8);
      }
    }

    memberTable.repaint();
  }

  private String getStatusString(long daysUntilRenewal, boolean paid) {
    if (daysUntilRenewal < 0) {
      if (paid) {
        return "PAID - OVERDUE (" + Math.abs(daysUntilRenewal) + " days)";
      } else {
        return "UNPAID - OVERDUE (" + Math.abs(daysUntilRenewal) + " days)";
      }
    } else if (daysUntilRenewal == 0) {
      if (paid) {
        return "PAID - DUE TODAY";
      } else {
        return "UNPAID - DUE TODAY";
      }
    } else if (daysUntilRenewal <= 30) {
      if (paid) {
        return "PAID - DUE IN " + daysUntilRenewal + " DAYS";
      } else {
        return "UNPAID - DUE IN " + daysUntilRenewal + " DAYS";
      }
    } else {
      if (paid) {
        return "PAID - CURRENT (" + daysUntilRenewal + " days)";
      } else {
        return "UNPAID - CURRENT (" + daysUntilRenewal + " days)";
      }
    }
  }

  // Search functionality methods
  private void searchMembers(ActionEvent e) {
    String searchTerm = searchField.getText().trim();

    if (searchTerm.isEmpty()) {
      JOptionPane.showMessageDialog(this,
              "Please enter a name to search for.",
              "Empty Search",
              JOptionPane.INFORMATION_MESSAGE);
      return;
    }

    applyFilters(searchTerm, (String) paymentTypeFilter.getSelectedItem());
  }

  private void filterByPaymentType(ActionEvent e) {
    String searchTerm = searchField.getText().trim();
    String paymentTypeFilter = (String) this.paymentTypeFilter.getSelectedItem();

    applyFilters(searchTerm, paymentTypeFilter);
  }

  private void applyFilters(String searchTerm, String paymentTypeFilter) {
    if (!isSearchActive) {
      originalTableModel = new DefaultTableModel(
              new String[]{"Name", "Email", "Phone", "Address", "Payment Type", "Renewal Date", "Paid", "Days Until Renewal", "Status"}, 0);

      for (int i = 0; i < tableModel.getRowCount(); i++) {
        Object[] row = new Object[tableModel.getColumnCount()];
        for (int j = 0; j < tableModel.getColumnCount(); j++) {
          row[j] = tableModel.getValueAt(i, j);
        }
        originalTableModel.addRow(row);
      }
    }

    DefaultTableModel filteredModel = new DefaultTableModel(
            new String[]{"Name", "Email", "Phone", "Address", "Payment Type", "Renewal Date", "Paid", "Days Until Renewal", "Status"}, 0) {

      // ADD THIS OVERRIDE to maintain column types
      @Override
      public Class<?> getColumnClass(int column) {
        if (column == 6) return Boolean.class; // "Paid" column
        return String.class;
      }

      @Override
      public boolean isCellEditable(int row, int column) {
        return column != 7 && column != 8; // Days and Status columns not editable
      }

      @Override
      public void setValueAt(Object value, int row, int column) {
        super.setValueAt(value, row, column);

        // SYNC CHANGES BACK TO ORIGINAL MODEL
        if (isSearchActive && originalTableModel != null) {
          // Find the corresponding row in the original model by matching email (unique identifier)
          String currentEmail = (String) getValueAt(row, 1); // Email column

          for (int i = 0; i < originalTableModel.getRowCount(); i++) {
            String originalEmail = (String) originalTableModel.getValueAt(i, 1);
            if (originalEmail != null && originalEmail.equals(currentEmail)) {
              // Update the corresponding cell in the original model
              originalTableModel.setValueAt(value, i, column);

              // If it's a change that affects calculations, recalculate in original model too
              if (column == 4 || column == 5 || column == 6) {
                if (column == 4) { // Payment type changed
                  String paymentType = (String) value;
                  if ("One-Time".equals(paymentType)) {
                    originalTableModel.setValueAt("", i, 5);
                    super.setValueAt("", row, 5); // Also update filtered model
                  }
                }

                // Recalculate the row in original model
                recalculateOriginalRow(i);

                // Update the filtered model with recalculated values
                Object daysValue = originalTableModel.getValueAt(i, 7);
                Object statusValue = originalTableModel.getValueAt(i, 8);
                super.setValueAt(daysValue, row, 7);
                super.setValueAt(statusValue, row, 8);
              }
              break;
            }
          }
        }

        // Handle direct edits when not filtered
        if (!isSearchActive && (column == 4 || column == 5 || column == 6)) {
          if (column == 4) {
            String paymentType = (String) value;
            if ("One-Time".equals(paymentType)) {
              super.setValueAt("", row, 5);
            }
          }
          recalculateRow(row);
        }

        markAsModified();
      }
    };

    int matchCount = 0;
    String searchTermLower = searchTerm.toLowerCase();
    boolean hasNameSearch = !searchTerm.isEmpty();
    boolean hasPaymentTypeFilter = !paymentTypeFilter.equals("All Payment Types");

    for (int i = 0; i < (isSearchActive ? originalTableModel.getRowCount() : tableModel.getRowCount()); i++) {
      DefaultTableModel sourceModel = isSearchActive ? originalTableModel : tableModel;
      String name = (String) sourceModel.getValueAt(i, 0);
      String memberPaymentType = (String) sourceModel.getValueAt(i, 4);

      boolean nameMatches = !hasNameSearch || (name != null && name.toLowerCase().contains(searchTermLower));
      boolean paymentTypeMatches = !hasPaymentTypeFilter || paymentTypeFilter.equals(memberPaymentType);

      if (nameMatches && paymentTypeMatches) {
        Object[] row = new Object[sourceModel.getColumnCount()];
        for (int j = 0; j < sourceModel.getColumnCount(); j++) {
          row[j] = sourceModel.getValueAt(i, j);
        }
        filteredModel.addRow(row);
        matchCount++;
      }
    }


    memberTable.setModel(filteredModel);
    memberTable.setDefaultRenderer(String.class, new StatusTableCellRenderer());

    // RESTORE ALL TABLE EDITORS AND RENDERERS
    setupTableEditors(); // This will restore the checkbox editor/renderer

    tableModel = filteredModel;

    isSearchActive = hasNameSearch || hasPaymentTypeFilter;
    clearSearchButton.setEnabled(isSearchActive);

    String resultsText = "";
    if (hasNameSearch && hasPaymentTypeFilter) {
      resultsText = String.format("Found %d member(s) matching '%s' with %s payment",
              matchCount, searchTerm, paymentTypeFilter);
    } else if (hasNameSearch) {
      resultsText = String.format("Found %d member(s) matching '%s'", matchCount, searchTerm);
    } else if (hasPaymentTypeFilter) {
      resultsText = String.format("Showing %d member(s) with %s payment", matchCount, paymentTypeFilter);
    } else {
      resultsText = "Showing all members";
    }

    searchResultsLabel.setText(resultsText);
    searchResultsLabel.setForeground(matchCount > 0 ? new Color(0, 120, 0) : Color.RED);

    String logMessage = "";
    if (hasNameSearch && hasPaymentTypeFilter) {
      logMessage = String.format("Applied filters: Found %d member(s) matching '%s' with %s payment",
              matchCount, searchTerm, paymentTypeFilter);
    } else if (hasNameSearch) {
      logMessage = String.format("Search completed: Found %d member(s) matching '%s'", matchCount, searchTerm);
    } else if (hasPaymentTypeFilter) {
      logMessage = String.format("Filter applied: Showing %d member(s) with %s payment", matchCount, paymentTypeFilter);
    }

    if (!logMessage.isEmpty()) {
      appendOutput(logMessage);
    }

    if (matchCount == 0 && (hasNameSearch || hasPaymentTypeFilter)) {
      String noResultsMessage = "";
      if (hasNameSearch && hasPaymentTypeFilter) {
        noResultsMessage = String.format("No members found matching '%s' with %s payment", searchTerm, paymentTypeFilter);
      } else if (hasNameSearch) {
        noResultsMessage = String.format("No members found matching '%s'", searchTerm);
      } else if (hasPaymentTypeFilter) {
        noResultsMessage = String.format("No members found with %s payment", paymentTypeFilter);
      }

      JOptionPane.showMessageDialog(this, noResultsMessage, "No Results", JOptionPane.INFORMATION_MESSAGE);
    }
  }

  private void clearSearch(ActionEvent e) {
    if (!isSearchActive) return;

    memberTable.setModel(originalTableModel);
    memberTable.setDefaultRenderer(String.class, new StatusTableCellRenderer());

    setupTableEditors();

    tableModel = originalTableModel;
    originalTableModel = null;

    isSearchActive = false;
    clearSearchButton.setEnabled(false);
    searchField.setText("");
    paymentTypeFilter.setSelectedIndex(0);
    searchResultsLabel.setText("Showing all members");
    searchResultsLabel.setForeground(Color.BLACK);

    appendOutput("Search and filters cleared - showing all members");
  }

  // Manual Management Event Handlers
  private void addMember(ActionEvent e) {
    String fullName = newMemberName.getText().trim();
    String email = newMemberEmail.getText().trim();
    String phone = newMemberPhone.getText().trim();
    String address = newMemberAddress.getText().trim();
    String renewalDateStr = newRenewalDate.getText().trim();
    boolean paid = newPaidStatus.isSelected();
    boolean isAnnualPayment = annualPaymentRadio.isSelected();

    if (fullName.isEmpty() || email.isEmpty()) {
      JOptionPane.showMessageDialog(this, "Name and Email are required!");
      return;
    }

    String paymentType = isAnnualPayment ? "Annual" : "One-Time";
    LocalDate renewalDate = null;
    long daysUntilRenewal = 0;
    String status;

    if (isAnnualPayment) {
      if (!renewalDateStr.isEmpty()) {
        try {
          renewalDate = LocalDate.parse(renewalDateStr);
          daysUntilRenewal = java.time.temporal.ChronoUnit.DAYS.between(LocalDate.now(), renewalDate);
          status = getStatusString(daysUntilRenewal, paid);
        } catch (Exception ex) {
          JOptionPane.showMessageDialog(this, "Invalid date format. Use YYYY-MM-DD");
          return;
        }
      } else {
        status = paid ? "PAID - No Date" : "UNPAID - No Date";
      }
    } else {
      renewalDateStr = "";
      daysUntilRenewal = 0;
      status = paid ? "PAID - One-Time" : "UNPAID - One-Time";
    }

    Object[] rowData = {fullName, email, phone, address, paymentType, renewalDateStr, paid,
            isAnnualPayment ? daysUntilRenewal : "", status};

    if (isSearchActive) {
      originalTableModel.addRow(rowData);
      String currentSearch = searchField.getText().trim();
      String currentPaymentFilter = (String) paymentTypeFilter.getSelectedItem();
      applyFilters(currentSearch, currentPaymentFilter);
    } else {
      tableModel.addRow(rowData);
      setupTableEditors();
    }

    newMemberName.setText("");
    newMemberEmail.setText("");
    newMemberPhone.setText("");
    newMemberAddress.setText("");
    newRenewalDate.setText("");
    newPaidStatus.setSelected(false);
    annualPaymentRadio.setSelected(true);
    newRenewalDate.setEnabled(true);
    newRenewalDate.setBackground(Color.WHITE);

    markAsModified();
    appendOutput("Added member: " + fullName + " (" + paymentType + " payment)");
  }

  private void deleteMember(ActionEvent e) {
    int selectedRow = memberTable.getSelectedRow();
    if (selectedRow == -1) {
      JOptionPane.showMessageDialog(this, "Please select a member to delete.");
      return;
    }

    String memberName = (String) tableModel.getValueAt(selectedRow, 0);
    int confirm = JOptionPane.showConfirmDialog(this,
            "Delete " + memberName + "?",
            "Confirm Delete",
            JOptionPane.YES_NO_OPTION);

    if (confirm == JOptionPane.YES_OPTION) {
      if (isSearchActive) {
        String memberEmail = (String) tableModel.getValueAt(selectedRow, 1);
        for (int i = 0; i < originalTableModel.getRowCount(); i++) {
          if (memberEmail.equals(originalTableModel.getValueAt(i, 1))) {
            originalTableModel.removeRow(i);
            break;
          }
        }
        String currentSearch = searchField.getText().trim();
        String currentPaymentFilter = (String) paymentTypeFilter.getSelectedItem();
        applyFilters(currentSearch, currentPaymentFilter);
      } else {
        tableModel.removeRow(selectedRow);
        setupTableEditors();
      }

      markAsModified();
      appendOutput("Deleted member: " + memberName);
    }
  }
  private void recalculateOriginalRow(int row) {
    if (originalTableModel == null) return;

    String paymentType = (String) originalTableModel.getValueAt(row, 4);
    String renewalDateStr = (String) originalTableModel.getValueAt(row, 5);
    Boolean paid = (Boolean) originalTableModel.getValueAt(row, 6);

    if (paid == null) paid = false;

    if ("One-Time".equals(paymentType)) {
      originalTableModel.setValueAt("", row, 7);
      String status = paid ? "PAID - One-Time" : "UNPAID - One-Time";
      originalTableModel.setValueAt(status, row, 8);
    } else {
      if (!renewalDateStr.isEmpty()) {
        try {
          LocalDate renewalDate = LocalDate.parse(renewalDateStr);
          long daysUntilRenewal = java.time.temporal.ChronoUnit.DAYS.between(LocalDate.now(), renewalDate);
          String status = getStatusString(daysUntilRenewal, paid);

          originalTableModel.setValueAt(daysUntilRenewal, row, 7);
          originalTableModel.setValueAt(status, row, 8);
        } catch (Exception ex) {
          originalTableModel.setValueAt("Invalid Date", row, 7);
          originalTableModel.setValueAt("ERROR - Invalid Date", row, 8);
        }
      } else {
        originalTableModel.setValueAt("", row, 7);
        originalTableModel.setValueAt(paid ? "PAID - No Date" : "UNPAID - No Date", row, 8);
      }
    }
  }

  private void clearAll(ActionEvent e) {
    if (tableModel.getRowCount() == 0) {
      JOptionPane.showMessageDialog(this,
              "No members to clear.",
              "No Data",
              JOptionPane.INFORMATION_MESSAGE);
      return;
    }

    int memberCount = tableModel.getRowCount();
    String message = String.format(
            "Are you sure you want to clear all %d members?\n\n" +
                    "This action cannot be undone and will remove all member data\n" +
                    "from the current dataset.",
            memberCount
    );

    int confirm = JOptionPane.showConfirmDialog(this,
            message,
            "Confirm Clear All Members",
            JOptionPane.YES_NO_OPTION,
            JOptionPane.WARNING_MESSAGE);

    if (confirm == JOptionPane.YES_OPTION) {
      if (isSearchActive) {
        originalTableModel.setRowCount(0);
        clearSearch(e);
      } else {
        tableModel.setRowCount(0);
      }

      markAsModified();
      appendOutput("Cleared all " + memberCount + " members");

      JOptionPane.showMessageDialog(this,
              "All members have been cleared successfully.",
              "Clear Complete",
              JOptionPane.INFORMATION_MESSAGE);
    } else {
      appendOutput("Clear operation cancelled by user");
    }
  }

  private void exportToExcel(ActionEvent e) {
    if (tableModel.getRowCount() == 0) {
      JOptionPane.showMessageDialog(this, "No data to export!", "No Data", JOptionPane.WARNING_MESSAGE);
      return;
    }

    JFileChooser fileChooser = new JFileChooser();
    fileChooser.setFileFilter(new FileNameExtensionFilter("Excel Compatible Files (*.csv)", "csv"));
    fileChooser.setSelectedFile(new File(currentDatasetName + ".csv"));

    if (fileChooser.showSaveDialog(this) == JFileChooser.APPROVE_OPTION) {
      File file = fileChooser.getSelectedFile();
      if (!file.getName().toLowerCase().endsWith(".csv")) {
        file = new File(file.getAbsolutePath() + ".csv");
      }

      try {
        exportTableToCSV(file);
        appendOutput("Excel-compatible file exported: " + file.getName());

        int result = JOptionPane.showConfirmDialog(this,
                "Excel-compatible file exported successfully!\nWould you like to open it now?",
                "Export Complete",
                JOptionPane.YES_NO_OPTION);

        if (result == JOptionPane.YES_OPTION) {
          openExcelFile(file);
        }

      } catch (Exception ex) {
        JOptionPane.showMessageDialog(this,
                "Error exporting file: " + ex.getMessage(),
                "Export Error",
                JOptionPane.ERROR_MESSAGE);
        appendOutput("Error exporting file: " + ex.getMessage());
      }
    }
  }

  private void openInExcel(ActionEvent e) {
    if (tableModel.getRowCount() == 0) {
      JOptionPane.showMessageDialog(this, "No data to open in Excel!", "No Data", JOptionPane.WARNING_MESSAGE);
      return;
    }

    try {
      File tempFile = File.createTempFile(currentDatasetName + "_", ".csv");
      tempFile.deleteOnExit();

      exportTableToCSV(tempFile);
      openExcelFile(tempFile);

      appendOutput("Opened dataset in Excel: " + tempFile.getName());

    } catch (Exception ex) {
      JOptionPane.showMessageDialog(this,
              "Error opening in Excel: " + ex.getMessage(),
              "Excel Error",
              JOptionPane.ERROR_MESSAGE);
      appendOutput("Error opening in Excel: " + ex.getMessage());
    }
  }

  private void exportTableToCSV(File file) throws Exception {
    try (PrintWriter writer = new PrintWriter(new FileWriter(file))) {
      writer.println("Name,Email,Phone,Address,Payment Type,Renewal Date,Paid Status,Days Until Renewal,Status");

      for (int i = 0; i < tableModel.getRowCount(); i++) {
        String name = escapeCSV((String) tableModel.getValueAt(i, 0));
        String email = escapeCSV((String) tableModel.getValueAt(i, 1));
        String phone = escapeCSV((String) tableModel.getValueAt(i, 2));
        String address = escapeCSV((String) tableModel.getValueAt(i, 3));
        String paymentType = escapeCSV((String) tableModel.getValueAt(i, 4));
        String renewalDate = escapeCSV((String) tableModel.getValueAt(i, 5));
        Boolean paid = (Boolean) tableModel.getValueAt(i, 6);
        Object days = tableModel.getValueAt(i, 7);
        String status = escapeCSV((String) tableModel.getValueAt(i, 8));

        writer.printf("%s,%s,%s,%s,%s,%s,%s,%s,%s%n",
                name, email, phone, address, paymentType, renewalDate,
                paid ? "Yes" : "No",
                days != null ? days.toString() : "",
                status != null ? status : "");
      }
    }
  }

  private String escapeCSV(String value) {
    if (value == null) return "";

    if (value.contains(",") || value.contains("\"") || value.contains("\n")) {
      return "\"" + value.replace("\"", "\"\"") + "\"";
    }
    return value;
  }

  private void openExcelFile(File file) {
    try {
      if (Desktop.isDesktopSupported()) {
        Desktop desktop = Desktop.getDesktop();
        if (desktop.isSupported(Desktop.Action.OPEN)) {
          desktop.open(file);
          return;
        }
      }

      String os = System.getProperty("os.name").toLowerCase();

      if (os.contains("windows")) {
        Runtime.getRuntime().exec("cmd /c start \"\" \"" + file.getAbsolutePath() + "\"");
      } else if (os.contains("mac")) {
        Runtime.getRuntime().exec("open \"" + file.getAbsolutePath() + "\"");
      } else if (os.contains("linux")) {
        Runtime.getRuntime().exec("xdg-open \"" + file.getAbsolutePath() + "\"");
      } else {
        throw new UnsupportedOperationException("Cannot open files on this operating system");
      }

    } catch (Exception ex) {
      JOptionPane.showMessageDialog(this,
              "Could not open Excel file automatically.\nFile saved to: " + file.getAbsolutePath(),
              "Cannot Open File",
              JOptionPane.INFORMATION_MESSAGE);
    }
  }

  // Dataset Management
  private void newDataset(ActionEvent e) {
    if (hasUnsavedChanges && !confirmDiscard()) return;

    String name = JOptionPane.showInputDialog(this, "Enter dataset name:", "New Dataset");
    if (name != null && !name.trim().isEmpty()) {
      currentDatasetName = name.trim();
      currentDatasetPath = null;
      hasUnsavedChanges = false;
      tableModel.setRowCount(0);
      updateImportSourceLabel("Manual Entry");
      updateUI();
      appendOutput("Created new dataset: " + currentDatasetName);
    }
  }

  private void openDataset(ActionEvent e) {
    if (hasUnsavedChanges && !confirmDiscard()) return;

    JFileChooser fileChooser = new JFileChooser();
    fileChooser.setFileFilter(new FileNameExtensionFilter("Member Dataset (*.mds)", "mds"));

    if (fileChooser.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
      File file = fileChooser.getSelectedFile();
      loadDataset(file);
    }
  }

  private void saveDataset(ActionEvent e) {
    if (currentDatasetPath == null) {
      saveAsDataset(e);
    } else {
      saveDatasetToFile(new File(currentDatasetPath));
    }
  }

  private void saveAsDataset(ActionEvent e) {
    JFileChooser fileChooser = new JFileChooser();
    fileChooser.setFileFilter(new FileNameExtensionFilter("Member Dataset (*.mds)", "mds"));
    fileChooser.setSelectedFile(new File(currentDatasetName + ".mds"));

    if (fileChooser.showSaveDialog(this) == JFileChooser.APPROVE_OPTION) {
      File file = fileChooser.getSelectedFile();
      if (!file.getName().endsWith(".mds")) {
        file = new File(file.getAbsolutePath() + ".mds");
      }
      saveDatasetToFile(file);
    }
  }

  private void showRecentFiles(ActionEvent e) {
    String recentFilesStr = prefs.get("recentFiles", "");
    if (recentFilesStr.isEmpty()) {
      JOptionPane.showMessageDialog(this,
              "No recent files found.",
              "Recent Files",
              JOptionPane.INFORMATION_MESSAGE);
      return;
    }

    String[] recentFiles = recentFilesStr.split(";");

    java.util.List<String> existingFiles = new java.util.ArrayList<>();
    for (String filePath : recentFiles) {
      if (new File(filePath).exists()) {
        existingFiles.add(filePath);
      }
    }

    if (existingFiles.isEmpty()) {
      JOptionPane.showMessageDialog(this,
              "No recent files found.",
              "Recent Files",
              JOptionPane.INFORMATION_MESSAGE);
      return;
    }

    JDialog recentDialog = new JDialog(this, "Recent Files", true);
    recentDialog.setSize(500, 300);
    recentDialog.setLocationRelativeTo(this);

    JPanel panel = new JPanel(new BorderLayout());
    panel.setBorder(new EmptyBorder(10, 10, 10, 10));

    DefaultListModel<String> listModel = new DefaultListModel<>();
    for (String filePath : existingFiles) {
      File file = new File(filePath);
      listModel.addElement(file.getName() + " - " + file.getParent());
    }

    JList<String> fileList = new JList<>(listModel);
    fileList.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);
    fileList.setFont(new Font(Font.MONOSPACED, Font.PLAIN, 12));

    JScrollPane scrollPane = new JScrollPane(fileList);
    panel.add(scrollPane, BorderLayout.CENTER);

    JPanel buttonPanel = new JPanel(new FlowLayout());

    JButton openButton = new JButton("Open Selected");
    openButton.setBackground(new Color(0, 150, 0));
    openButton.setForeground(Color.WHITE);
    openButton.addActionListener(ev -> {
      int selectedIndex = fileList.getSelectedIndex();
      if (selectedIndex != -1) {
        if (hasUnsavedChanges && !confirmDiscard()) return;

        String filePath = existingFiles.get(selectedIndex);
        loadDataset(new File(filePath));
        recentDialog.dispose();
      } else {
        JOptionPane.showMessageDialog(recentDialog, "Please select a file to open.");
      }
    });

    JButton removeButton = new JButton("Remove from List");
    removeButton.addActionListener(ev -> {
      int selectedIndex = fileList.getSelectedIndex();
      if (selectedIndex != -1) {
        existingFiles.remove(selectedIndex);
        listModel.remove(selectedIndex);

        String updatedRecentFiles = String.join(";", existingFiles);
        prefs.put("recentFiles", updatedRecentFiles);

        appendOutput("Removed file from recent list");
      } else {
        JOptionPane.showMessageDialog(recentDialog, "Please select a file to remove.");
      }
    });

    JButton clearAllButton = new JButton("Clear All");
    clearAllButton.addActionListener(ev -> {
      int confirm = JOptionPane.showConfirmDialog(recentDialog,
              "Clear all recent files?",
              "Confirm Clear",
              JOptionPane.YES_NO_OPTION);
      if (confirm == JOptionPane.YES_OPTION) {
        prefs.put("recentFiles", "");
        listModel.clear();
        appendOutput("Cleared all recent files");
      }
    });

    JButton cancelButton = new JButton("Cancel");
    cancelButton.addActionListener(ev -> recentDialog.dispose());

    buttonPanel.add(openButton);
    buttonPanel.add(removeButton);
    buttonPanel.add(clearAllButton);
    buttonPanel.add(cancelButton);

    panel.add(buttonPanel, BorderLayout.SOUTH);

    recentDialog.add(panel);
    recentDialog.setVisible(true);
  }

  private void addToRecentFiles(String filePath) {
    String recentFilesStr = prefs.get("recentFiles", "");
    java.util.List<String> recentFiles = new java.util.ArrayList<>();

    if (!recentFilesStr.isEmpty()) {
      recentFiles.addAll(java.util.Arrays.asList(recentFilesStr.split(";")));
    }

    // Remove if already exists (to move to top)
    recentFiles.remove(filePath);

    // Add to beginning
    recentFiles.add(0, filePath);

    // Keep only last 10 files
    if (recentFiles.size() > 10) {
      recentFiles = recentFiles.subList(0, 10);
    }

    // Save to preferences
    String updatedRecentFiles = String.join(";", recentFiles);
    prefs.put("recentFiles", updatedRecentFiles);
  }

  private void updateImportSourceLabel(String sourceInfo) {
    if (importSourceLabel == null) {
      importSourceLabel = new JLabel("Source: " + sourceInfo);
    } else {
      importSourceLabel.setText("Source: " + sourceInfo);
    }

    // Color code based on source
    if (sourceInfo.startsWith("Excel:")) {
      importSourceLabel.setForeground(new Color(0, 120, 0)); // Green for Excel import
    } else if (sourceInfo.equals("Manual Entry")) {
      importSourceLabel.setForeground(Color.GRAY); // Gray for manual
    } else {
      importSourceLabel.setForeground(Color.BLUE); // Blue for loaded files
    }
  }

  // Helper Methods
  private void appendOutput(String message) {
    outputArea.append(message + "\n");
    outputArea.setCaretPosition(outputArea.getDocument().getLength());
  }

  private void markAsModified() {
    hasUnsavedChanges = true;
    updateUI();
  }

  private void updateUI() {
    datasetLabel.setText("Dataset: " + currentDatasetName);
    statusLabel.setForeground(hasUnsavedChanges ? Color.RED : Color.GREEN);

    String title = "IC Member Renewal System - " + currentDatasetName;
    if (hasUnsavedChanges) title += " *";
    setTitle(title);
  }

  private boolean confirmDiscard() {
    int result = JOptionPane.showConfirmDialog(this,
            "Discard unsaved changes?",
            "Unsaved Changes",
            JOptionPane.YES_NO_OPTION);
    return result == JOptionPane.YES_OPTION;
  }

  private void saveDatasetToFile(File file) {
    try (PrintWriter writer = new PrintWriter(new FileWriter(file))) {
      writer.println("# IC Member Dataset");
      writer.println("Name,Email,Phone,Address,PaymentType,RenewalDate,Paid,Status");

      for (int i = 0; i < tableModel.getRowCount(); i++) {
        String name = (String) tableModel.getValueAt(i, 0);
        String email = (String) tableModel.getValueAt(i, 1);
        String phone = (String) tableModel.getValueAt(i, 2);
        String address = (String) tableModel.getValueAt(i, 3);
        String paymentType = (String) tableModel.getValueAt(i, 4);
        String renewalDate = (String) tableModel.getValueAt(i, 5);
        Boolean paid = (Boolean) tableModel.getValueAt(i, 6);
        String status = (String) tableModel.getValueAt(i, 8);

        writer.printf("%s,%s,%s,%s,%s,%s,%s,%s%n",
                name, email, phone, address, paymentType, renewalDate, paid.toString(), status);
      }

      currentDatasetPath = file.getAbsolutePath();
      currentDatasetName = file.getName().replace(".mds", "");
      hasUnsavedChanges = false;
      updateUI();

      // Add to recent files
      addToRecentFiles(file.getAbsolutePath());

      appendOutput("Dataset saved: " + file.getName());

    } catch (IOException ex) {
      JOptionPane.showMessageDialog(this, "Error saving: " + ex.getMessage());
    }
  }

  private void loadDataset(File file) {
    try (BufferedReader reader = new BufferedReader(new FileReader(file))) {
      tableModel.setRowCount(0);

      String line;
      boolean headerSkipped = false;

      while ((line = reader.readLine()) != null) {
        if (line.startsWith("#") || line.trim().isEmpty()) continue;

        if (!headerSkipped) {
          headerSkipped = true;
          continue;
        }

        String[] parts = line.split(",");
        if (parts.length >= 7) {
          String name = parts[0];
          String email = parts[1];
          String phone = parts.length >= 8 ? parts[2] : "";
          String address = parts.length >= 8 ? parts[3] : parts[2];
          String paymentType = parts.length >= 8 ? parts[4] : parts[3];
          String renewalDate = parts.length >= 8 ? parts[5] : parts[4];
          boolean paid = Boolean.parseBoolean(parts.length >= 8 ? parts[6] : parts[5]);

          // Calculate days until renewal
          long daysUntilRenewal = 0;
          if ("Annual".equals(paymentType) && !renewalDate.isEmpty()) {
            try {
              LocalDate renewal = LocalDate.parse(renewalDate);
              daysUntilRenewal = java.time.temporal.ChronoUnit.DAYS.between(LocalDate.now(), renewal);
            } catch (Exception ex) {
              daysUntilRenewal = 0;
            }
          }

          String status;
          if ("One-Time".equals(paymentType)) {
            status = paid ? "PAID - One-Time" : "UNPAID - One-Time";
          } else {
            status = getStatusString(daysUntilRenewal, paid);
          }

          Object[] rowData = {
                  name, email, phone, address, paymentType, renewalDate,
                  paid, "One-Time".equals(paymentType) ? "" : daysUntilRenewal, status
          };
          tableModel.addRow(rowData);
        }
      }

      currentDatasetPath = file.getAbsolutePath();
      currentDatasetName = file.getName().replace(".mds", "");
      hasUnsavedChanges = false;

      // Check if this dataset came from Excel import
      String sourceInfo = "Manual Entry";
      if (tableModel.getRowCount() > 0) {
        // Try to detect if this was from Excel import (this is a simplification)
        sourceInfo = "Loaded from MDS file";
      }
      updateImportSourceLabel(sourceInfo);

      updateUI();

      // Add to recent files
      addToRecentFiles(file.getAbsolutePath());

      appendOutput("Dataset loaded: " + file.getName());

    } catch (IOException ex) {
      JOptionPane.showMessageDialog(this, "Error loading: " + ex.getMessage());
    }
  }

  private void saveSettings() {
    prefs.put("email", emailField.getText());
    prefs.putBoolean("testMode", testModeCheckBox.isSelected());
  }

  private void loadSettings() {
    emailField.setText(prefs.get("email", ""));
    testModeCheckBox.setSelected(prefs.getBoolean("testMode", true));

    // Don't automatically load Excel file - let user choose
    excelFileField.setText("");
    sheetComboBox.removeAllItems();
    sheetComboBox.setEnabled(false);

    updateUI();
    appendOutput("Application started. Please select an Excel file to begin.");
  }

  @Override
  public void dispose() {
    if (hasUnsavedChanges) {
      int result = JOptionPane.showConfirmDialog(this,
              "Save changes before closing?",
              "Unsaved Changes",
              JOptionPane.YES_NO_CANCEL_OPTION);

      if (result == JOptionPane.YES_OPTION) {
        saveDataset(new ActionEvent(this, ActionEvent.ACTION_PERFORMED, "save"));
      } else if (result == JOptionPane.CANCEL_OPTION) {
        return;
      }
    }

    saveSettings();
    super.dispose();
  }


  public static void main(String[] args) {
    SwingUtilities.invokeLater(() -> {
      new MemberRenewalGUI().setVisible(true);
    });
  }

  /**
   * Open the Format Editor dialog
   */
  private void openFormatEditor(ActionEvent e) {
    String filePath = excelFileField.getText();
    if (filePath.isEmpty()) {
      JOptionPane.showMessageDialog(this,
              "Please select an Excel file first.",
              "No File Selected",
              JOptionPane.WARNING_MESSAGE);
      return;
    }

    try {
      // Get column headers from the Excel file
      List<String> columnHeaders = getExcelColumnHeaders(filePath);
      if (columnHeaders.isEmpty()) {
        JOptionPane.showMessageDialog(this,
                "Could not read column headers from Excel file.",
                "Error Reading File",
                JOptionPane.ERROR_MESSAGE);
        return;
      }

      // Open the enhanced format editor
      FormatEditorDialog dialog = new FormatEditorDialog(this, columnHeaders);
      if (dialog.showDialog()) {
        customColumnMappings = dialog.getColumnMappings();
        customColumns = dialog.getCustomColumns();
        hiddenStandardColumns = dialog.getHiddenStandardColumns();

        appendOutput("Custom column mappings and table structure applied.");

        // Update the Manual Management table structure
        updateTableStructure();

        // If a sheet is already selected, reload it with new mappings
        String selectedSheet = (String) sheetComboBox.getSelectedItem();
        if (selectedSheet != null && !selectedSheet.equals("-- Select Sheet --")) {
          try {
            renewalSystem.loadMemberDataFromSheet(filePath, selectedSheet, customColumnMappings);
            appendOutput("Sheet reloaded with custom mappings: " + selectedSheet);
            updateMemberCount();
          } catch (Exception ex) {
            appendOutput("Error reloading sheet with custom mappings: " + ex.getMessage());
          }
        }
      }

    } catch (Exception ex) {
      JOptionPane.showMessageDialog(this,
              "Error opening format editor: " + ex.getMessage(),
              "Error",
              JOptionPane.ERROR_MESSAGE);
      appendOutput("Error opening format editor: " + ex.getMessage());
    }
  }

  private void updateTableStructure() {
    // Calculate new table structure
    List<String> newColumns = new ArrayList<>();

    // Add visible standard columns
    String[] standardColumns = {"Name", "Email", "Phone", "Address", "Payment Type", "Renewal Date", "Paid", "Days Until Renewal", "Status"};
    for (String column : standardColumns) {
      if (!hiddenStandardColumns.contains(column)) {
        newColumns.add(column);
      }
    }

    // Add custom columns
    for (FormatEditorDialog.CustomColumn customCol : customColumns) {
      newColumns.add(customCol.getName());
    }

    currentTableStructure = newColumns.toArray(new String[0]);

    // Recreate the table model with new structure
    recreateTableModel();

    appendOutput("Table structure updated: " + newColumns.size() + " columns");
  }

  private void recreateTableModel() {
    // Save current data
    List<Object[]> currentData = new ArrayList<>();
    for (int i = 0; i < tableModel.getRowCount(); i++) {
      Object[] row = new Object[Math.min(tableModel.getColumnCount(), currentTableStructure.length)];
      for (int j = 0; j < row.length; j++) {
        if (j < tableModel.getColumnCount()) {
          row[j] = tableModel.getValueAt(i, j);
        }
      }
      currentData.add(row);
    }

    // Create new table model
    DefaultTableModel newTableModel = new DefaultTableModel(currentTableStructure, 0) {
      @Override
      public boolean isCellEditable(int row, int column) {
        // Make custom columns editable, keep calculated columns read-only
        String columnName = getColumnName(column);
        return !columnName.equals("Days Until Renewal") && !columnName.equals("Status");
      }

      @Override
      public Class<?> getColumnClass(int column) {
        String columnName = getColumnName(column);
        if ("Paid".equals(columnName)) return Boolean.class;

        // Check if it's a custom Yes/No column
        for (FormatEditorDialog.CustomColumn customCol : customColumns) {
          if (customCol.getName().equals(columnName) && customCol.getType().equals("Yes/No")) {
            return Boolean.class;
          }
        }

        return String.class;
      }

      @Override
      public void setValueAt(Object value, int row, int column) {
        super.setValueAt(value, row, column);

        // Handle standard column logic
        String columnName = getColumnName(column);
        if (Arrays.asList("Payment Type", "Renewal Date", "Paid").contains(columnName)) {
          if ("Payment Type".equals(columnName)) {
            String paymentType = (String) value;
            if ("One-Time".equals(paymentType)) {
              int renewalCol = findColumnIndex("Renewal Date");
              if (renewalCol != -1) {
                super.setValueAt("", row, renewalCol);
              }
            }
          }
          recalculateRowWithCustomStructure(row);
          markAsModified();
        }
      }
    };

    // Restore data to new table structure
    for (Object[] rowData : currentData) {
      Object[] newRowData = new Object[currentTableStructure.length];
      System.arraycopy(rowData, 0, newRowData, 0, Math.min(rowData.length, newRowData.length));

      // Initialize custom columns with default values
      for (int i = rowData.length; i < newRowData.length; i++) {
        String columnName = currentTableStructure[i];
        for (FormatEditorDialog.CustomColumn customCol : customColumns) {
          if (customCol.getName().equals(columnName)) {
            switch (customCol.getType()) {
              case "Text":
                newRowData[i] = "";
                break;
              case "Date":
                newRowData[i] = "";
                break;
              case "Number":
                newRowData[i] = "0";
                break;
              case "Yes/No":
                newRowData[i] = false;
                break;
            }
            break;
          }
        }
      }

      newTableModel.addRow(newRowData);
    }

    // Replace the table model
    tableModel = newTableModel;
    memberTable.setModel(tableModel);
    memberTable.setDefaultRenderer(String.class, new StatusTableCellRenderer());

    // Setup editors for the new structure
    setupTableEditorsWithCustomStructure();
  }

  private int findColumnIndex(String columnName) {
    for (int i = 0; i < currentTableStructure.length; i++) {
      if (currentTableStructure[i].equals(columnName)) {
        return i;
      }
    }
    return -1;
  }

  private void setupTableEditorsWithCustomStructure() {
    if (memberTable == null || memberTable.getColumnModel() == null) return;

    for (int i = 0; i < currentTableStructure.length; i++) {
      String columnName = currentTableStructure[i];

      // Standard column editors
      if ("Payment Type".equals(columnName)) {
        JComboBox<String> paymentTypeCombo = new JComboBox<>(new String[]{"Annual", "One-Time"});
        memberTable.getColumnModel().getColumn(i).setCellEditor(new DefaultCellEditor(paymentTypeCombo));
      } else if ("Email".equals(columnName)) {
        memberTable.getColumnModel().getColumn(i).setCellEditor(new EmailDropdownEditor());
      } else if ("Paid".equals(columnName)) {
        memberTable.getColumnModel().getColumn(i).setCellEditor(new DefaultCellEditor(new JCheckBox()));
      }

      // Custom column editors
      for (FormatEditorDialog.CustomColumn customCol : customColumns) {
        if (customCol.getName().equals(columnName)) {
          switch (customCol.getType()) {
            case "Yes/No":
              memberTable.getColumnModel().getColumn(i).setCellEditor(new DefaultCellEditor(new JCheckBox()));
              break;
            // Text, Date, and Number use default text field editor
          }
          break;
        }
      }
    }
  }

  private void recalculateRowWithCustomStructure(int row) {
    int paymentTypeCol = findColumnIndex("Payment Type");
    int renewalDateCol = findColumnIndex("Renewal Date");
    int paidCol = findColumnIndex("Paid");
    int daysCol = findColumnIndex("Days Until Renewal");
    int statusCol = findColumnIndex("Status");

    if (paymentTypeCol == -1 || renewalDateCol == -1 || paidCol == -1) return;

    String paymentType = (String) tableModel.getValueAt(row, paymentTypeCol);
    String renewalDateStr = (String) tableModel.getValueAt(row, renewalDateCol);
    Boolean paid = (Boolean) tableModel.getValueAt(row, paidCol);

    if (paid == null) paid = false;

    if ("One-Time".equals(paymentType)) {
      if (daysCol != -1) tableModel.setValueAt("", row, daysCol);
      if (statusCol != -1) {
        String status = paid ? "PAID - One-Time" : "UNPAID - One-Time";
        tableModel.setValueAt(status, row, statusCol);
      }
    } else {
      if (!renewalDateStr.isEmpty()) {
        try {
          LocalDate renewalDate = LocalDate.parse(renewalDateStr);
          long daysUntilRenewal = java.time.temporal.ChronoUnit.DAYS.between(LocalDate.now(), renewalDate);
          String status = getStatusString(daysUntilRenewal, paid);

          if (daysCol != -1) tableModel.setValueAt(daysUntilRenewal, row, daysCol);
          if (statusCol != -1) tableModel.setValueAt(status, row, statusCol);
        } catch (Exception ex) {
          if (daysCol != -1) tableModel.setValueAt("Invalid Date", row, daysCol);
          if (statusCol != -1) tableModel.setValueAt("ERROR - Invalid Date", row, statusCol);
        }
      } else {
        if (daysCol != -1) tableModel.setValueAt("", row, daysCol);
        if (statusCol != -1) tableModel.setValueAt(paid ? "PAID - No Date" : "UNPAID - No Date", row, statusCol);
      }
    }

    memberTable.repaint();
  }



  /**
   * Get column headers from Excel file
   */
  private List<String> getExcelColumnHeaders(String filename) throws Exception {
    List<String> headers = new ArrayList<>();

    try (FileInputStream fis = new FileInputStream(filename)) {
      Workbook workbook;

      if (filename.toLowerCase().endsWith(".xlsx")) {
        workbook = new XSSFWorkbook(fis);
      } else if (filename.toLowerCase().endsWith(".xls")) {
        workbook = new HSSFWorkbook(fis);
      } else {
        throw new IllegalArgumentException("Unsupported file format");
      }

      // Get the first sheet or currently selected sheet
      Sheet sheet = null;
      String selectedSheet = (String) sheetComboBox.getSelectedItem();

      if (selectedSheet != null && !selectedSheet.equals("-- Select Sheet --")) {
        String actualSheetName = selectedSheet.split(" \\(")[0];
        sheet = workbook.getSheet(actualSheetName);
      }

      if (sheet == null) {
        sheet = workbook.getSheetAt(0); // Use first sheet as fallback
      }

      // Read header row
      Row headerRow = sheet.getRow(0);
      if (headerRow != null) {
        for (int i = 0; i < headerRow.getLastCellNum(); i++) {
          Cell cell = headerRow.getCell(i);
          if (cell != null) {
            String header = cell.getStringCellValue().trim();
            if (!header.isEmpty()) {
              headers.add(header);
            }
          }
        }
      }

      workbook.close();
    }

    return headers;
  }
}