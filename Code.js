/**
 * Adds a custom menu item to the Google Doc interface upon opening.
 */
function onOpen() {
  DocumentApp.getUi()
      .createMenu('Exercise Tools')
      .addItem('Convert Selection to Table', 'reformatExerciseAsTable')
      .addToUi();
}

/**
 * Finds the selected exercise text, parses it, and replaces it with a new table.
 * It identifies items by the pattern: [NUMBER]. [TEXT] [__BLANK__].
 */
function reformatExerciseAsTable() {
  const doc = DocumentApp.getActiveDocument();
  const selection = doc.getSelection();
  const ui = DocumentApp.getUi();

  if (!selection) {
    ui.alert('Please select the exercise text you wish to convert to a table.');
    return;
  }

  // 1. Aggregate the selected text
  let selectedText = '';
  const elements = selection.getRangeElements();
  
  for (let i = 0; i < elements.length; i++) {
    const element = elements[i];
    const elementText = element.getElement().asText().getText();
    
    // Handle partial selections
    if (element.isPartial()) {
      const startOffset = element.getStartOffset();
      const endOffset = element.getEndOffset();
      selectedText += elementText.substring(startOffset, endOffset + 1) + '\n';
    } else {
      selectedText += elementText + '\n';
    }
  }
  
  if (!selectedText) {
    ui.alert('No text was found in the selection.');
    return;
  }
  
  // 2. Parse the text into rows and columns
  const lines = selectedText.split('\n').filter(line => line.trim().length > 0);
  
  // Regex to identify an exercise item and its blank space.
  // This robust pattern handles different amounts of text and bold formatting.
  const itemRegex = /(\d+\.\s*.*?)(_{2,})/g; 
  
  let allRows = [];
  let maxColumns = 0;
  
  for (const line of lines) {
    let row = [];
    
    // Find all matches on the current line
    const matches = [...line.matchAll(itemRegex)];
    
    if (matches.length > 0) {
      for (const match of matches) {
        // Group 1: Item content (e.g., "1. F**a**ther ")
        // Group 2: The blank underscores (e.g., "________")
        const itemContent = match[1].trim(); 
        const itemBlank = match[2].trim(); 
        
        // Add two cells: one for the content, one for the blank
        row.push(itemContent); 
        row.push(itemBlank);
      }
      
      if (row.length > 0) {
        allRows.push(row);
        maxColumns = Math.max(maxColumns, row.length);
      }
    }
  }
  
  if (allRows.length === 0) {
    ui.alert('Could not find any exercise items matching the required numbered and blank format.');
    return;
  }

  // 3. Prepare for insertion
  const firstElement = elements[0].getElement();
  const parent = firstElement.getParent();
  const index = parent.getChildIndex(firstElement);
  
  // 4. Delete the original selected content (in reverse order for safety)
  for (let i = elements.length - 1; i >= 0; i--) {
    const element = elements[i].getElement();
    if (element.getParent()) {
      element.removeFromParent();
    }
  }
  
  // 5. Create and insert the new table
  const table = parent.insertTable(index, []);
  const numColumns = maxColumns;

  // 6. Fill the table and ensure consistent column count
  for (let i = 0; i < allRows.length; i++) {
    const rowData = allRows[i];
    const tableRow = table.appendTableRow();
    
    for (let j = 0; j < numColumns; j++) {
      const cell = tableRow.appendTableCell();
      const cellContent = rowData[j] || ''; 
      cell.setText(cellContent);
      
      // Apply the basic "blank" column styling to the second cell of each pair
      if (j % 2 !== 0) {
        cell.setBorderColor('#000000'); // Optional: make border visible
      } else {
        cell.setBorderColor('#ffffff'); // Hide border for the content cell
      }
    }
  }
  
  // 7. Auto-adjust column widths for even distribution to maintain "printed shape"
  if (numColumns > 0) {
      const docBody = table.getParent().asBody();
      const docWidth = docBody.getPageWidth() - docBody.getMarginLeft() - docBody.getMarginRight();
      const colWidth = docWidth / numColumns;
      for (let c = 0; c < numColumns; c++) {
          table.getColumn(c).setWidth(colWidth);
      }
  }
  
  ui.alert('Exercise successfully converted to a table with ' + (numColumns / 2) + ' column(s) of exercises.');
}