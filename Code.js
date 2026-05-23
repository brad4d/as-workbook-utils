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
 * Clones a Paragraph element and trims its content to the specified range [absStart, absEnd).
 * It preserves all paragraph-level styles and character-level formatting.
 * 
 * @param {DocumentApp.Paragraph} originalParagraph The original Paragraph element to clone.
 * @param {number} absStart The 0-based start index (inclusive).
 * @param {number} absEnd The 0-based end index (exclusive).
 * @return {DocumentApp.Paragraph} The cloned and trimmed Paragraph element.
 */
function cloneAndTrimParagraph(originalParagraph, absStart, absEnd) {
  const clone = originalParagraph.copy().asParagraph();
  const textObj = clone.editAsText();
  const textLength = textObj.getText().length;
  
  // 1. Delete everything after absEnd (if there is anything to delete)
  if (absEnd < textLength) {
    textObj.deleteText(absEnd, textLength - 1);
  }
  
  // 2. Delete everything before absStart (if there is anything to delete)
  if (absStart > 0) {
    textObj.deleteText(0, absStart - 1);
  }
  
  return clone;
}

/**
 * Finds the selected exercise text, parses it, and replaces it with a new table.
 * It identifies items by the pattern: [NUMBER]. [TEXT] [__BLANK__].
 * Preserves the rich formatting of the original text using element cloning.
 */
function reformatExerciseAsTable() {
  const doc = DocumentApp.getActiveDocument();
  const selection = doc.getSelection();
  const ui = DocumentApp.getUi();

  if (!selection) {
    ui.alert('Please select the exercise text you wish to convert to a table.');
    return;
  }

  const elements = selection.getRangeElements();
  const itemRegex = /(\d+\.\s*.*?)(_{2,})/g; 
  
  let allRows = [];
  let maxColumns = 0;
  
  // 1. Parse selection elements directly to preserve rich text formatting
  for (let i = 0; i < elements.length; i++) {
    const rangeElement = elements[i];
    const element = rangeElement.getElement();
    
    // We only process elements that contain text
    if (element.editAsText) {
      const textObj = element.asText();
      const elementText = textObj.getText();
      
      let startOffset = 0;
      let endOffset = elementText.length - 1;
      
      // Handle partial selections (where the user highlighted only a portion of the text)
      if (rangeElement.isPartial()) {
        startOffset = rangeElement.getStartOffset();
        endOffset = rangeElement.getEndOffset();
      }
      
      const subText = elementText.substring(startOffset, endOffset + 1);
      const matches = [...subText.matchAll(itemRegex)];
      
      if (matches.length > 0) {
        let rowData = [];
        
        // Retrieve the parent Paragraph object to clone it
        let paragraphObj = element;
        if (element.getType() === DocumentApp.ElementType.TEXT) {
          paragraphObj = element.getParent().asParagraph();
        } else {
          paragraphObj = element.asParagraph();
        }
        
        for (const match of matches) {
          const matchIndex = match.index;
          const match1 = match[1];
          
          // Determine leading and trailing whitespace/newlines inside the question match
          const leadingWhitespace = match1.length - match1.trimStart().length;
          const trailingWhitespace = match1.length - match1.trimEnd().length;
          
          // Trimmed question offsets relative to the full Paragraph text
          const qStart = startOffset + matchIndex + leadingWhitespace;
          const qEnd = startOffset + matchIndex + match1.length - trailingWhitespace;
          
          // Blank offsets relative to the full Paragraph text
          const bStart = startOffset + matchIndex + match1.length;
          const bEnd = bStart + match[2].length;
          
          // Clone and trim the Question part (keeps original styles like bold/italic)
          const qClone = cloneAndTrimParagraph(paragraphObj, qStart, qEnd);
          
          // Clone the Blank part, replace underscores with non-breaking spaces, and underline it
          const bClone = cloneAndTrimParagraph(paragraphObj, bStart, bEnd);
          bClone.editAsText().replaceText('_', '\u00A0');
          bClone.editAsText().setUnderline(true);
          
          rowData.push(qClone);
          rowData.push(bClone);
        }
        
        allRows.push(rowData);
        maxColumns = Math.max(maxColumns, rowData.length);
      }
    }
  }
  
  if (allRows.length === 0) {
    ui.alert('Could not find any exercise items matching the required numbered and blank format.');
    return;
  }

  // 2. Prepare for insertion
  const firstElement = elements[0].getElement();
  const parent = firstElement.getParent();
  const index = parent.getChildIndex(firstElement);
  
  // 3. Delete the original selected content (in reverse order for safety)
  for (let i = elements.length - 1; i >= 0; i--) {
    const element = elements[i].getElement();
    if (element.getParent()) {
      element.removeFromParent();
    }
  }
  
  // 4. Create and insert the new table
  const table = parent.insertTable(index, []);
  table.setBorderWidth(0); // Disable all table borders programmatically
  const numColumns = maxColumns;

  // 5. Fill the table, style cells, and enforce left alignment
  for (let i = 0; i < allRows.length; i++) {
    const rowData = allRows[i];
    const tableRow = table.appendTableRow();
    
    for (let j = 0; j < numColumns; j++) {
      const cell = tableRow.appendTableCell();
      
      if (j < rowData.length) {
        const paragraphClone = rowData[j];
        if (paragraphClone) {
          // Append the cloned Paragraph directly to the TableCell container
          cell.appendParagraph(paragraphClone);
          paragraphClone.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
          
          // Zero out paragraph-level vertical spacing and double spacing to ensure tightness
          paragraphClone.setSpacingAfter(0);
          paragraphClone.setSpacingBefore(0);
          paragraphClone.setLineSpacing(1.0);
          
          // Remove the default empty first paragraph that Apps Script auto-creates
          if (cell.getNumChildren() > 1) {
            cell.getChild(0).removeFromParent();
          }
        }
      } else {
        // Ensure empty padding cells on short rows are blank and borderless
        cell.getChild(0).asParagraph().clear();
      }
    }
  }
  
  // 6. Auto-adjust column widths for even distribution to maintain "printed shape"
  if (numColumns > 0) {
      const docBody = table.getParent().asBody();
      const docWidth = docBody.getPageWidth() - docBody.getMarginLeft() - docBody.getMarginRight();
      const colWidth = docWidth / numColumns;
      for (let c = 0; c < numColumns; c++) {
          table.setColumnWidth(c, colWidth);
      }
  }
  
  ui.alert('Exercise successfully converted to a table with ' + (numColumns / 2) + ' column(s) of exercises.');
}