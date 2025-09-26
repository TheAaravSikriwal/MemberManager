import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.border.TitledBorder;
import java.awt.*;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.io.*;
import java.util.*;
import java.util.List;
import java.util.prefs.Preferences;

/**
 * Enhanced Excel Format Editor Dialog with Column Management
 * Tab 1: Excel Mapping
 * Tab 2: Manage Columns
 * Tab 3: Templates
 */
public class FormatEditorDialog extends JDialog {

  // System fields that can be mapped to
  private static final String[] SYSTEM_FIELDS = {
          "-- Select Field --",
          "Name",
          "Email",
          "Phone",
          "Address",
          "Payment Type",
          "Date Paid",
          "Amount",
          "Ignore Column"
  };

  private static final String[] COLUMN_TYPES = {
          "Text",
          "Date",
          "Number",
          "Yes/No"
  };

  private static final String[] CONFIDENCE_LEVELS = {"High", "Medium", "Low", "None"};
  private static final Color[] CONFIDENCE_COLORS = {
          new Color(212, 244, 230), // High - Green
          new Color(255, 243, 205), // Medium - Yellow
          new Color(248, 215, 218), // Low - Red
          new Color(248, 249, 250)  // None - Gray
  };

  private final JFrame parent;
  private final List<String> excelColumns;
  private final Map<String, String> columnMappings;
  private final Map<String, Integer> confidenceScores;

  // Tab components
  private JTabbedPane tabbedPane;
  private JPanel excelMappingTab;
  private JPanel manageColumnsTab;
  private JPanel templatesTab;

  // Excel Mapping tab components
  private JPanel mappingPanel;
  private JComboBox<String> profileComboBox;
  private java.util.List<MappingRow> mappingRows;
  private JLabel statusLabel;

  // Manage Columns tab components
  private DefaultListModel<CustomColumn> customColumnsModel;
  private JList<CustomColumn> customColumnsList;
  private JTextField newColumnNameField;
  private JComboBox<String> newColumnTypeCombo;
  private JCheckBox[] standardColumnCheckboxes;
  private String[] standardColumnNames = {
          "Name", "Email", "Phone", "Address", "Payment Type", "Renewal Date", "Paid", "Days Until Renewal", "Status"
  };

  // Templates tab components
  private DefaultListModel<String> templatesModel;
  private JList<String> templatesList;

  // Custom column data structure
  private List<CustomColumn> customColumns;
  private Set<String> hiddenStandardColumns;

  private boolean dialogResult = false;
  private Preferences prefs;

  /**
   * Custom column data class
   */
  public static class CustomColumn {
    private String name;
    private String type;
    private int position;

    public CustomColumn(String name, String type, int position) {
      this.name = name;
      this.type = type;
      this.position = position;
    }

    public String getName() { return name; }
    public String getType() { return type; }
    public int getPosition() { return position; }
    public void setPosition(int position) { this.position = position; }

    @Override
    public String toString() {
      return name + " (" + type + ")";
    }
  }

  /**
   * Constructor
   */
  public FormatEditorDialog(JFrame parent, List<String> excelColumns) {
    super(parent, "📊 Format & Column Manager", true);
    this.parent = parent;
    this.excelColumns = new ArrayList<>(excelColumns);
    this.columnMappings = new HashMap<>();
    this.confidenceScores = new HashMap<>();
    this.mappingRows = new ArrayList<>();
    this.customColumns = new ArrayList<>();
    this.hiddenStandardColumns = new HashSet<>();
    this.prefs = Preferences.userNodeForPackage(FormatEditorDialog.class);

    initializeGUI();
    performAutoDetection();
    updateExcelMappingDisplay();
    updateManageColumnsDisplay();
    updateTemplatesDisplay();
    updateStatus();
  }

  /**
   * Initialize the GUI components
   */
  private void initializeGUI() {
    setSize(900, 700);
    setLocationRelativeTo(parent);
    setDefaultCloseOperation(DISPOSE_ON_CLOSE);

    // Main panel
    JPanel mainPanel = new JPanel(new BorderLayout());
    mainPanel.setBorder(new EmptyBorder(20, 20, 20, 20));

    // Header
    JPanel headerPanel = createHeaderPanel();
    mainPanel.add(headerPanel, BorderLayout.NORTH);

    // Tabbed pane
    tabbedPane = new JTabbedPane();
    tabbedPane.addTab("📋 Excel Mapping", createExcelMappingTab());
    tabbedPane.addTab("⚙️ Manage Columns", createManageColumnsTab());
    tabbedPane.addTab("💾 Templates", createTemplatesTab());

    mainPanel.add(tabbedPane, BorderLayout.CENTER);

    // Status and controls
    JPanel bottomPanel = createBottomPanel();
    mainPanel.add(bottomPanel, BorderLayout.SOUTH);

    add(mainPanel);
  }

  /**
   * Create header panel
   */
  private JPanel createHeaderPanel() {
    JPanel panel = new JPanel(new FlowLayout(FlowLayout.CENTER));
    panel.setBorder(new EmptyBorder(0, 0, 20, 0));

    JLabel titleLabel = new JLabel("📊 Format & Column Manager");
    titleLabel.setFont(new Font(Font.SANS_SERIF, Font.BOLD, 18));
    titleLabel.setForeground(new Color(44, 62, 80));

    JLabel subtitleLabel = new JLabel("Map Excel columns and customize your table structure");
    subtitleLabel.setFont(new Font(Font.SANS_SERIF, Font.PLAIN, 12));
    subtitleLabel.setForeground(new Color(127, 140, 141));

    JPanel titlePanel = new JPanel();
    titlePanel.setLayout(new BoxLayout(titlePanel, BoxLayout.Y_AXIS));
    titleLabel.setAlignmentX(Component.CENTER_ALIGNMENT);
    subtitleLabel.setAlignmentX(Component.CENTER_ALIGNMENT);
    titlePanel.add(titleLabel);
    titlePanel.add(Box.createVerticalStrut(5));
    titlePanel.add(subtitleLabel);

    panel.add(titlePanel);
    return panel;
  }

  /**
   * Create Excel Mapping tab
   */
  private JPanel createExcelMappingTab() {
    excelMappingTab = new JPanel(new BorderLayout());

    // Profile selection
    JPanel profilePanel = new JPanel(new FlowLayout());
    profilePanel.add(new JLabel("Format Profile:"));

    profileComboBox = new JComboBox<>();
    loadFormatProfiles();
    profileComboBox.addActionListener(e -> loadSelectedProfile());
    profilePanel.add(profileComboBox);

    JButton saveProfileButton = new JButton("Save Profile");
    saveProfileButton.addActionListener(this::saveCurrentProfile);
    profilePanel.add(saveProfileButton);

    excelMappingTab.add(profilePanel, BorderLayout.NORTH);

    // Mapping panel (scrollable)
    mappingPanel = new JPanel();
    mappingPanel.setLayout(new BoxLayout(mappingPanel, BoxLayout.Y_AXIS));
    JScrollPane scrollPane = new JScrollPane(mappingPanel);
    scrollPane.setPreferredSize(new Dimension(750, 400));
    scrollPane.setBorder(new TitledBorder("Excel Column Mappings"));
    excelMappingTab.add(scrollPane, BorderLayout.CENTER);

    return excelMappingTab;
  }

  /**
   * Create Manage Columns tab
   */
  private JPanel createManageColumnsTab() {
    manageColumnsTab = new JPanel(new BorderLayout());

    // Standard columns panel
    JPanel standardPanel = new JPanel(new BorderLayout());
    standardPanel.setBorder(new TitledBorder("Standard Columns"));

    JPanel checkboxPanel = new JPanel(new GridLayout(0, 3, 5, 5));
    standardColumnCheckboxes = new JCheckBox[standardColumnNames.length];

    for (int i = 0; i < standardColumnNames.length; i++) {
      standardColumnCheckboxes[i] = new JCheckBox(standardColumnNames[i], true);
      standardColumnCheckboxes[i].addActionListener(e -> updateColumnVisibility());
      checkboxPanel.add(standardColumnCheckboxes[i]);
    }

    standardPanel.add(new JLabel("Select which standard columns to include:"), BorderLayout.NORTH);
    standardPanel.add(checkboxPanel, BorderLayout.CENTER);

    // Custom columns panel
    JPanel customPanel = new JPanel(new BorderLayout());
    customPanel.setBorder(new TitledBorder("Custom Columns"));

    // Add custom column section
    JPanel addCustomPanel = new JPanel(new FlowLayout());
    addCustomPanel.add(new JLabel("Column Name:"));
    newColumnNameField = new JTextField(15);
    addCustomPanel.add(newColumnNameField);

    addCustomPanel.add(new JLabel("Type:"));
    newColumnTypeCombo = new JComboBox<>(COLUMN_TYPES);
    addCustomPanel.add(newColumnTypeCombo);

    JButton addColumnButton = new JButton("Add Column");
    addColumnButton.setBackground(new Color(39, 174, 96));
    addColumnButton.setForeground(Color.WHITE);
    addColumnButton.addActionListener(this::addCustomColumn);
    addCustomPanel.add(addColumnButton);

    // Custom columns list
    customColumnsModel = new DefaultListModel<>();
    customColumnsList = new JList<>(customColumnsModel);
    customColumnsList.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);
    customColumnsList.setCellRenderer(new CustomColumnRenderer());

    JScrollPane customScrollPane = new JScrollPane(customColumnsList);
    customScrollPane.setPreferredSize(new Dimension(400, 150));

    // Custom column controls
    JPanel customControlsPanel = new JPanel(new FlowLayout());

    JButton moveUpButton = new JButton("Move Up");
    moveUpButton.addActionListener(e -> moveCustomColumn(-1));
    customControlsPanel.add(moveUpButton);

    JButton moveDownButton = new JButton("Move Down");
    moveDownButton.addActionListener(e -> moveCustomColumn(1));
    customControlsPanel.add(moveDownButton);

    JButton removeColumnButton = new JButton("Remove");
    removeColumnButton.setBackground(new Color(231, 76, 60));
    removeColumnButton.setForeground(Color.WHITE);
    removeColumnButton.addActionListener(this::removeCustomColumn);
    customControlsPanel.add(removeColumnButton);

    customPanel.add(addCustomPanel, BorderLayout.NORTH);
    customPanel.add(customScrollPane, BorderLayout.CENTER);
    customPanel.add(customControlsPanel, BorderLayout.SOUTH);

    // Layout
    JPanel topPanel = new JPanel(new GridLayout(2, 1, 5, 5));
    topPanel.add(standardPanel);
    topPanel.add(customPanel);

    manageColumnsTab.add(topPanel, BorderLayout.CENTER);

    // Preview panel
    JPanel previewPanel = new JPanel(new BorderLayout());
    previewPanel.setBorder(new TitledBorder("Table Preview"));

    JButton previewTableButton = new JButton("Preview Table Structure");
    previewTableButton.addActionListener(this::previewTableStructure);
    previewTableButton.setBackground(new Color(52, 152, 219));
    previewTableButton.setForeground(Color.WHITE);

    previewPanel.add(previewTableButton, BorderLayout.CENTER);
    manageColumnsTab.add(previewPanel, BorderLayout.SOUTH);

    return manageColumnsTab;
  }

  /**
   * Create Templates tab
   */
  private JPanel createTemplatesTab() {
    templatesTab = new JPanel(new BorderLayout());

    // Templates list
    templatesModel = new DefaultListModel<>();
    templatesList = new JList<>(templatesModel);
    templatesList.setSelectionMode(ListSelectionModel.SINGLE_SELECTION);

    JScrollPane templatesScrollPane = new JScrollPane(templatesList);
    templatesScrollPane.setBorder(new TitledBorder("Saved Templates"));
    templatesScrollPane.setPreferredSize(new Dimension(400, 300));

    // Template controls
    JPanel templateControlsPanel = new JPanel(new GridLayout(0, 1, 5, 5));

    JButton loadTemplateButton = new JButton("Load Template");
    loadTemplateButton.setBackground(new Color(52, 152, 219));
    loadTemplateButton.setForeground(Color.WHITE);
    loadTemplateButton.addActionListener(this::loadTemplate);
    templateControlsPanel.add(loadTemplateButton);

    JButton saveTemplateButton = new JButton("Save Current as Template");
    saveTemplateButton.setBackground(new Color(39, 174, 96));
    saveTemplateButton.setForeground(Color.WHITE);
    saveTemplateButton.addActionListener(this::saveTemplate);
    templateControlsPanel.add(saveTemplateButton);

    JButton deleteTemplateButton = new JButton("Delete Template");
    deleteTemplateButton.setBackground(new Color(231, 76, 60));
    deleteTemplateButton.setForeground(Color.WHITE);
    deleteTemplateButton.addActionListener(this::deleteTemplate);
    templateControlsPanel.add(deleteTemplateButton);

    JButton exportTemplateButton = new JButton("Export Template");
    exportTemplateButton.addActionListener(this::exportTemplate);
    templateControlsPanel.add(exportTemplateButton);

    JButton importTemplateButton = new JButton("Import Template");
    importTemplateButton.addActionListener(this::importTemplate);
    templateControlsPanel.add(importTemplateButton);

    // Default templates
    JPanel defaultTemplatesPanel = new JPanel(new GridLayout(0, 1, 5, 5));
    defaultTemplatesPanel.setBorder(new TitledBorder("Quick Templates"));

    JButton basicTemplateButton = new JButton("Basic Membership");
    basicTemplateButton.addActionListener(e -> loadBasicTemplate());
    defaultTemplatesPanel.add(basicTemplateButton);

    JButton extendedTemplateButton = new JButton("Extended Membership");
    extendedTemplateButton.addActionListener(e -> loadExtendedTemplate());
    defaultTemplatesPanel.add(extendedTemplateButton);

    JButton fullContactTemplateButton = new JButton("Full Contact Info");
    fullContactTemplateButton.addActionListener(e -> loadFullContactTemplate());
    defaultTemplatesPanel.add(fullContactTemplateButton);

    // Layout
    JPanel leftPanel = new JPanel(new BorderLayout());
    leftPanel.add(templatesScrollPane, BorderLayout.CENTER);
    leftPanel.add(templateControlsPanel, BorderLayout.EAST);

    JPanel rightPanel = new JPanel(new BorderLayout());
    rightPanel.add(defaultTemplatesPanel, BorderLayout.NORTH);

    templatesTab.add(leftPanel, BorderLayout.CENTER);
    templatesTab.add(rightPanel, BorderLayout.EAST);

    return templatesTab;
  }

  /**
   * Create bottom panel with status and controls
   */
  private JPanel createBottomPanel() {
    JPanel panel = new JPanel(new BorderLayout());
    panel.setBorder(new EmptyBorder(20, 0, 0, 0));

    // Status
    statusLabel = new JLabel();
    statusLabel.setHorizontalAlignment(SwingConstants.CENTER);
    panel.add(statusLabel, BorderLayout.NORTH);

    // Buttons
    JPanel buttonPanel = new JPanel(new FlowLayout());

    JButton resetButton = new JButton("Reset All");
    resetButton.addActionListener(e -> resetAllSettings());

    JButton previewButton = new JButton("Preview Changes");
    previewButton.addActionListener(this::previewAllChanges);
    previewButton.setBackground(new Color(52, 152, 219));
    previewButton.setForeground(Color.WHITE);

    JButton cancelButton = new JButton("Cancel");
    cancelButton.addActionListener(e -> {
      dialogResult = false;
      dispose();
    });

    JButton applyButton = new JButton("Apply All Changes");
    applyButton.addActionListener(e -> {
      dialogResult = true;
      dispose();
    });
    applyButton.setBackground(new Color(39, 174, 96));
    applyButton.setForeground(Color.WHITE);

    buttonPanel.add(resetButton);
    buttonPanel.add(previewButton);
    buttonPanel.add(cancelButton);
    buttonPanel.add(applyButton);

    panel.add(buttonPanel, BorderLayout.SOUTH);
    return panel;
  }

  /**
   * Custom column list cell renderer
   */
  private class CustomColumnRenderer extends DefaultListCellRenderer {
    @Override
    public Component getListCellRendererComponent(JList<?> list, Object value, int index, boolean isSelected, boolean cellHasFocus) {
      super.getListCellRendererComponent(list, value, index, isSelected, cellHasFocus);

      if (value instanceof CustomColumn) {
        CustomColumn col = (CustomColumn) value;
        setText(String.format("%d. %s (%s)", col.getPosition() + 1, col.getName(), col.getType()));

        // Color code by type
        switch (col.getType()) {
          case "Text":
            setForeground(new Color(52, 73, 94));
            break;
          case "Date":
            setForeground(new Color(142, 68, 173));
            break;
          case "Number":
            setForeground(new Color(39, 174, 96));
            break;
          case "Yes/No":
            setForeground(new Color(231, 76, 60));
            break;
        }
      }

      return this;
    }
  }

  // Event handlers and methods would continue here...
  // [The rest of the Excel mapping functionality from the original dialog]
  // [Plus new methods for column management and templates]

  /**
   * Add custom column
   */
  private void addCustomColumn(ActionEvent e) {
    String columnName = newColumnNameField.getText().trim();
    if (columnName.isEmpty()) {
      JOptionPane.showMessageDialog(this, "Please enter a column name.", "Empty Name", JOptionPane.WARNING_MESSAGE);
      return;
    }

    // Check for duplicates
    for (CustomColumn col : customColumns) {
      if (col.getName().equalsIgnoreCase(columnName)) {
        JOptionPane.showMessageDialog(this, "Column name already exists!", "Duplicate Name", JOptionPane.WARNING_MESSAGE);
        return;
      }
    }

    String columnType = (String) newColumnTypeCombo.getSelectedItem();
    CustomColumn newColumn = new CustomColumn(columnName, columnType, customColumns.size());
    customColumns.add(newColumn);
    customColumnsModel.addElement(newColumn);

    newColumnNameField.setText("");
    newColumnTypeCombo.setSelectedIndex(0);

    updateStatus();
  }

  /**
   * Remove custom column
   */
  private void removeCustomColumn(ActionEvent e) {
    int selectedIndex = customColumnsList.getSelectedIndex();
    if (selectedIndex == -1) {
      JOptionPane.showMessageDialog(this, "Please select a column to remove.", "No Selection", JOptionPane.WARNING_MESSAGE);
      return;
    }

    CustomColumn selectedColumn = customColumnsModel.getElementAt(selectedIndex);
    customColumns.remove(selectedColumn);
    customColumnsModel.remove(selectedIndex);

    // Reorder remaining columns
    for (int i = 0; i < customColumns.size(); i++) {
      customColumns.get(i).setPosition(i);
    }

    updateStatus();
  }

  /**
   * Move custom column up or down
   */
  private void moveCustomColumn(int direction) {
    int selectedIndex = customColumnsList.getSelectedIndex();
    if (selectedIndex == -1) return;

    int newIndex = selectedIndex + direction;
    if (newIndex < 0 || newIndex >= customColumnsModel.getSize()) return;

    CustomColumn selectedColumn = customColumnsModel.remove(selectedIndex);
    customColumnsModel.add(newIndex, selectedColumn);
    customColumnsList.setSelectedIndex(newIndex);

    // Update positions
    for (int i = 0; i < customColumnsModel.getSize(); i++) {
      customColumnsModel.getElementAt(i).setPosition(i);
    }
  }

  /**
   * Update column visibility
   */
  private void updateColumnVisibility() {
    hiddenStandardColumns.clear();
    for (int i = 0; i < standardColumnCheckboxes.length; i++) {
      if (!standardColumnCheckboxes[i].isSelected()) {
        hiddenStandardColumns.add(standardColumnNames[i]);
      }
    }
    updateStatus();
  }

  /**
   * Preview table structure
   */
  private void previewTableStructure(ActionEvent e) {
    StringBuilder preview = new StringBuilder();
    preview.append("Table Structure Preview:\n\n");

    int columnIndex = 1;

    // Standard columns
    preview.append("Standard Columns:\n");
    for (int i = 0; i < standardColumnNames.length; i++) {
      if (standardColumnCheckboxes[i].isSelected()) {
        preview.append(String.format("%d. %s\n", columnIndex++, standardColumnNames[i]));
      }
    }

    // Custom columns
    if (!customColumns.isEmpty()) {
      preview.append("\nCustom Columns:\n");
      for (CustomColumn col : customColumns) {
        preview.append(String.format("%d. %s (%s)\n", columnIndex++, col.getName(), col.getType()));
      }
    }

    preview.append(String.format("\nTotal Columns: %d", columnIndex - 1));

    JTextArea textArea = new JTextArea(preview.toString());
    textArea.setFont(new Font(Font.MONOSPACED, Font.PLAIN, 12));
    textArea.setEditable(false);

    JScrollPane scrollPane = new JScrollPane(textArea);
    scrollPane.setPreferredSize(new Dimension(400, 300));

    JOptionPane.showMessageDialog(this, scrollPane, "Table Structure Preview", JOptionPane.INFORMATION_MESSAGE);
  }

  /**
   * Inner class representing a mapping row for Excel columns
   */
  private class MappingRow {
    private final String excelColumn;
    private final JPanel panel;
    private final JComboBox<String> systemFieldCombo;
    private final JLabel confidenceLabel;

    public MappingRow(String excelColumn) {
      this.excelColumn = excelColumn;
      this.panel = new JPanel(new BorderLayout());

      // Create components
      JLabel excelLabel = new JLabel(excelColumn);
      excelLabel.setOpaque(true);
      excelLabel.setBackground(new Color(232, 245, 232));
      excelLabel.setForeground(new Color(39, 174, 96));
      excelLabel.setFont(new Font(Font.SANS_SERIF, Font.BOLD, 12));
      excelLabel.setBorder(new EmptyBorder(8, 12, 8, 12));
      excelLabel.setPreferredSize(new Dimension(200, 35));

      JLabel arrowLabel = new JLabel("→");
      arrowLabel.setFont(new Font(Font.SANS_SERIF, Font.BOLD, 16));
      arrowLabel.setForeground(new Color(52, 152, 219));
      arrowLabel.setHorizontalAlignment(SwingConstants.CENTER);
      arrowLabel.setPreferredSize(new Dimension(30, 35));

      systemFieldCombo = new JComboBox<>(SYSTEM_FIELDS);
      systemFieldCombo.setPreferredSize(new Dimension(180, 35));
      systemFieldCombo.addActionListener(e -> {
        String selected = (String) systemFieldCombo.getSelectedItem();
        columnMappings.put(excelColumn, selected);
        updateConfidenceDisplay();
        updateStatus();
      });

      confidenceLabel = new JLabel();
      confidenceLabel.setOpaque(true);
      confidenceLabel.setBorder(new EmptyBorder(5, 10, 5, 10));
      confidenceLabel.setPreferredSize(new Dimension(100, 35));
      confidenceLabel.setHorizontalAlignment(SwingConstants.CENTER);
      confidenceLabel.setFont(new Font(Font.SANS_SERIF, Font.BOLD, 10));

      // Layout
      JPanel leftPanel = new JPanel(new FlowLayout(FlowLayout.LEFT, 0, 0));
      leftPanel.add(excelLabel);
      leftPanel.add(arrowLabel);
      leftPanel.add(systemFieldCombo);

      panel.add(leftPanel, BorderLayout.WEST);
      panel.add(confidenceLabel, BorderLayout.EAST);
      panel.setBorder(BorderFactory.createCompoundBorder(
              BorderFactory.createRaisedBevelBorder(),
              new EmptyBorder(5, 5, 5, 5)
      ));

      // Set initial values
      String currentMapping = columnMappings.get(excelColumn);
      if (currentMapping != null) {
        systemFieldCombo.setSelectedItem(currentMapping);
      }
      updateConfidenceDisplay();
    }

    private void updateConfidenceDisplay() {
      int confidence = confidenceScores.get(excelColumn);
      confidenceLabel.setText(CONFIDENCE_LEVELS[confidence] + " Match");
      confidenceLabel.setBackground(CONFIDENCE_COLORS[confidence]);

      Color textColor = confidence >= 2 ? new Color(27, 94, 32) : new Color(136, 14, 79);
      confidenceLabel.setForeground(textColor);
    }

    public JPanel getPanel() {
      return panel;
    }
  }

  /**
   * Perform automatic column detection
   */
  private void performAutoDetection() {
    columnMappings.clear();
    confidenceScores.clear();

    for (String excelColumn : excelColumns) {
      String cleanColumn = excelColumn.toUpperCase().trim();
      String bestMatch = "-- Select Field --";
      int confidence = 0; // 0=None, 1=Low, 2=Medium, 3=High

      // Name field detection
      if (cleanColumn.contains("FIRST") && cleanColumn.contains("NAME") ||
              cleanColumn.contains("LAST") && cleanColumn.contains("NAME") ||
              cleanColumn.equals("NAME") || cleanColumn.equals("FULL NAME") ||
              cleanColumn.contains("MEMBER") && cleanColumn.contains("NAME")) {
        bestMatch = "Name";
        confidence = cleanColumn.equals("NAME") ? 3 : 2;
      }

      // Email field detection
      else if (cleanColumn.contains("EMAIL") || cleanColumn.contains("E-MAIL") ||
              cleanColumn.contains("MAIL")) {
        bestMatch = "Email";
        confidence = cleanColumn.equals("EMAIL") ? 3 : 2;
      }

      // Phone field detection
      else if (cleanColumn.contains("PHONE") || cleanColumn.contains("TEL") ||
              cleanColumn.contains("MOBILE") || cleanColumn.contains("CELL")) {
        bestMatch = "Phone";
        confidence = cleanColumn.equals("PHONE") ? 3 : 2;
      }

      // Address field detection
      else if (cleanColumn.contains("ADDRESS") || cleanColumn.contains("ADDR") ||
              cleanColumn.contains("LOCATION") || cleanColumn.contains("STREET")) {
        bestMatch = "Address";
        confidence = cleanColumn.equals("ADDRESS") ? 3 : 2;
      }

      // Payment type detection
      else if (cleanColumn.contains("PAYMENT") && cleanColumn.contains("TYPE") ||
              cleanColumn.contains("MEMBER") && cleanColumn.contains("TYPE") ||
              cleanColumn.equals("TYPE") || cleanColumn.contains("SUBSCRIPTION")) {
        bestMatch = "Payment Type";
        confidence = cleanColumn.contains("PAYMENT") ? 3 : 1;
      }

      // Date paid detection
      else if (cleanColumn.contains("DATE") && (cleanColumn.contains("PAY") ||
              cleanColumn.contains("PAID") || cleanColumn.contains("PAYMENT")) ||
              cleanColumn.contains("PAY") && cleanColumn.contains("DATE")) {
        bestMatch = "Date Paid";
        confidence = 2;
      }

      // Amount detection
      else if (cleanColumn.contains("AMOUNT") || cleanColumn.contains("AMT") ||
              cleanColumn.contains("PAID") && !cleanColumn.contains("DATE") ||
              cleanColumn.contains("COST") || cleanColumn.contains("PRICE")) {
        bestMatch = "Amount";
        confidence = cleanColumn.equals("AMOUNT") ? 3 : 1;
      }

      columnMappings.put(excelColumn, bestMatch);
      confidenceScores.put(excelColumn, confidence);
    }
  }

  /**
   * Update the Excel mapping display
   */
  private void updateExcelMappingDisplay() {
    mappingPanel.removeAll();
    mappingRows.clear();

    for (String excelColumn : excelColumns) {
      MappingRow row = new MappingRow(excelColumn);
      mappingRows.add(row);
      mappingPanel.add(row.getPanel());
      mappingPanel.add(Box.createVerticalStrut(5));
    }

    // Add unmapped columns warning if any
    java.util.List<String> unmappedColumns = getUnmappedColumns();
    if (!unmappedColumns.isEmpty()) {
      JPanel warningPanel = createUnmappedWarning(unmappedColumns);
      mappingPanel.add(Box.createVerticalStrut(10));
      mappingPanel.add(warningPanel);
    }

    mappingPanel.revalidate();
    mappingPanel.repaint();
  }

  /**
   * Get list of unmapped columns (not mapped to system fields)
   */
  private java.util.List<String> getUnmappedColumns() {
    java.util.List<String> unmapped = new ArrayList<>();
    for (String column : excelColumns) {
      String mapping = columnMappings.get(column);
      if (mapping == null || mapping.equals("-- Select Field --") || mapping.equals("Ignore Column")) {
        unmapped.add(column);
      }
    }
    return unmapped;
  }

  /**
   * Create warning panel for unmapped columns
   */
  private JPanel createUnmappedWarning(java.util.List<String> unmappedColumns) {
    JPanel panel = new JPanel(new BorderLayout());
    panel.setBorder(BorderFactory.createCompoundBorder(
            BorderFactory.createDashedBorder(new Color(230, 126, 34), 2, 5, 5, true),
            new EmptyBorder(10, 10, 10, 10)
    ));
    panel.setBackground(new Color(253, 242, 233));

    JLabel warningLabel = new JLabel("⚠️ Unmapped Columns");
    warningLabel.setForeground(new Color(211, 84, 0));
    warningLabel.setFont(new Font(Font.SANS_SERIF, Font.BOLD, 12));

    JPanel columnsPanel = new JPanel(new FlowLayout(FlowLayout.LEFT));
    columnsPanel.setOpaque(false);

    for (String column : unmappedColumns) {
      JLabel columnLabel = new JLabel(column);
      columnLabel.setOpaque(true);
      columnLabel.setBackground(new Color(243, 156, 18));
      columnLabel.setForeground(Color.WHITE);
      columnLabel.setBorder(new EmptyBorder(3, 8, 3, 8));
      columnLabel.setFont(new Font(Font.SANS_SERIF, Font.PLAIN, 10));
      columnsPanel.add(columnLabel);
    }

    panel.add(warningLabel, BorderLayout.NORTH);
    panel.add(columnsPanel, BorderLayout.CENTER);
    return panel;
  }

  // Placeholder methods for remaining functionality
  private void updateManageColumnsDisplay() { /* Update columns display */ }
  private void updateTemplatesDisplay() { /* Update templates display */ }
  private void loadFormatProfiles() { /* Load saved profiles */ }
  private void loadSelectedProfile() { /* Load selected profile */ }
  private void saveCurrentProfile(ActionEvent e) { /* Save current profile */ }
  private void loadTemplate(ActionEvent e) { /* Load template */ }
  private void saveTemplate(ActionEvent e) { /* Save template */ }
  private void deleteTemplate(ActionEvent e) { /* Delete template */ }
  private void exportTemplate(ActionEvent e) { /* Export template */ }
  private void importTemplate(ActionEvent e) { /* Import template */ }
  private void loadBasicTemplate() { /* Load basic template */ }
  private void loadExtendedTemplate() { /* Load extended template */ }
  private void loadFullContactTemplate() { /* Load full contact template */ }
  private void resetAllSettings() { /* Reset all settings */ }
  private void previewAllChanges(ActionEvent e) { /* Preview all changes */ }

  /**
   * Update status label
   */
  private void updateStatus() {
    int visibleStandard = 0;
    for (JCheckBox checkbox : standardColumnCheckboxes) {
      if (checkbox != null && checkbox.isSelected()) visibleStandard++;
    }

    int customCount = customColumns.size();
    int totalColumns = visibleStandard + customCount;

    String status = String.format("Table Structure: %d standard + %d custom = %d total columns",
            visibleStandard, customCount, totalColumns);
    statusLabel.setText(status);
    statusLabel.setForeground(new Color(39, 174, 96));
  }

  /**
   * Show the dialog and return the result
   */
  public boolean showDialog() {
    setVisible(true);
    return dialogResult;
  }

  /**
   * Get the column mappings
   */
  public Map<String, String> getColumnMappings() {
    return new HashMap<>(columnMappings);
  }

  /**
   * Get custom columns
   */
  public List<CustomColumn> getCustomColumns() {
    return new ArrayList<>(customColumns);
  }

  /**
   * Get hidden standard columns
   */
  public Set<String> getHiddenStandardColumns() {
    return new HashSet<>(hiddenStandardColumns);
  }
}