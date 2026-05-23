/**
 * Adds custom menu items to the Google Doc interface upon opening.
 */
function onOpen() {
  DocumentApp.getUi()
      .createMenu('Exercise Tools')
      .addItem('Convert Fill-in-the-Blank to Table', 'reformatExerciseAsTable')
      .addItem('Convert Matching Exercise to Table', 'reformatMatchingAsTable')
      .addItem('Convert Word Search to Grid', 'reformatWordSearchAsGrid')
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

/**
 * Finds the selected matching exercise text, parses it, and replaces it with a 3-column table.
 * Left column: numbered item. Middle: empty spacer. Right: lettered item.
 * Supports the Esperanto alphabet and handles blank lines between rows.
 */
function reformatMatchingAsTable() {
  const doc = DocumentApp.getActiveDocument();
  const selection = doc.getSelection();
  const ui = DocumentApp.getUi();

  if (!selection) {
    ui.alert('Please select the matching exercise text you wish to convert to a table.');
    return;
  }

  const elements = selection.getRangeElements();
  // Regex to capture the numbered left item and the lettered right item (including Esperanto letters)
  const matchRegex = /^(\s*\d+\.\s*.*?)(?:\s{2,}|\t)+([A-Za-zĈĜĤĴŜŬĉĝĥĵŝŭ]\.\s*.*?)\s*$/;
  
  let allRows = [];
  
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
      
      if (rangeElement.isPartial()) {
        startOffset = rangeElement.getStartOffset();
        endOffset = rangeElement.getEndOffset();
      }
      
      const subText = elementText.substring(startOffset, endOffset + 1);
      const match = subText.match(matchRegex);
      
      if (match) {
        // Retrieve the parent Paragraph object to clone it
        let paragraphObj = element;
        if (element.getType() === DocumentApp.ElementType.TEXT) {
          paragraphObj = element.getParent().asParagraph();
        } else {
          paragraphObj = element.asParagraph();
        }
        
        const match1 = match[1];
        const match2 = match[2];
        
        // Trim leading and trailing whitespaces of left item range
        const leftLeading = match1.length - match1.trimStart().length;
        const leftTrailing = match1.length - match1.trimEnd().length;
        const leftStart = startOffset + subText.indexOf(match1) + leftLeading;
        const leftEnd = startOffset + subText.indexOf(match1) + match1.length - leftTrailing;
        
        // Trim leading and trailing whitespaces of right item range
        const rightLeading = match2.length - match2.trimStart().length;
        const rightTrailing = match2.length - match2.trimEnd().length;
        const rightStart = startOffset + subText.indexOf(match2, subText.indexOf(match1) + match1.length) + rightLeading;
        const rightEnd = rightStart + match2.length - rightLeading - rightTrailing;
        
        // Clone and trim the Left (numbered) part
        const leftClone = cloneAndTrimParagraph(paragraphObj, leftStart, leftEnd);
        
        // Clone and trim the Right (lettered) part
        const rightClone = cloneAndTrimParagraph(paragraphObj, rightStart, rightEnd);
        
        allRows.push([leftClone, rightClone]);
      }
    }
  }
  
  if (allRows.length === 0) {
    ui.alert('Could not find any matching items matching the numbered and lettered format.');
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
  table.setBorderWidth(0); // Option B layout is completely borderless/transparent
  
  // 5. Fill the table and enforce left-alignment with zero spacing
  for (let i = 0; i < allRows.length; i++) {
    const rowData = allRows[i]; // rowData has exactly [leftParagraphClone, rightParagraphClone]
    const tableRow = table.appendTableRow();
    
    // Column 1: Numbered item
    const cell1 = tableRow.appendTableCell();
    const pClone1 = rowData[0];
    cell1.appendParagraph(pClone1);
    pClone1.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
    pClone1.setSpacingAfter(0);
    pClone1.setSpacingBefore(0);
    pClone1.setLineSpacing(1.0);
    if (cell1.getNumChildren() > 1) {
      cell1.getChild(0).removeFromParent();
    }
    
    // Column 2: Empty Spacer
    const cell2 = tableRow.appendTableCell();
    cell2.getChild(0).asParagraph().clear();
    
    // Column 3: Lettered item
    const cell3 = tableRow.appendTableCell();
    const pClone2 = rowData[1];
    cell3.appendParagraph(pClone2);
    pClone2.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
    pClone2.setSpacingAfter(0);
    pClone2.setSpacingBefore(0);
    pClone2.setLineSpacing(1.0);
    if (cell3.getNumChildren() > 1) {
      cell3.getChild(0).removeFromParent();
    }
  }
  
  // 6. Proportional widths for Option B: Column 1 = 45%, Column 2 = 10%, Column 3 = 45%
  const docBody = table.getParent().asBody();
  const docWidth = docBody.getPageWidth() - docBody.getMarginLeft() - docBody.getMarginRight();
  
  table.setColumnWidth(0, docWidth * 0.45);
  table.setColumnWidth(1, docWidth * 0.10);
  table.setColumnWidth(2, docWidth * 0.45);
  
  ui.alert('Matching exercise successfully converted to a 3-column table.');
}

/**
 * Finds the selected word search letters, parses them, and replaces them with a perfectly square,
 * borderless grid. Preserves original formatting of each individual letter using style mapping.
 */
function reformatWordSearchAsGrid() {
  const doc = DocumentApp.getActiveDocument();
  const selection = doc.getSelection();
  const ui = DocumentApp.getUi();

  if (!selection) {
    ui.alert('Please select the word search letters you wish to convert to a grid.');
    return;
  }

  const elements = selection.getRangeElements();
  let allRows = [];
  let maxColumns = 0;
  
  // 1. Parse selection elements directly and map character-level formatting attributes
  for (let i = 0; i < elements.length; i++) {
    const rangeElement = elements[i];
    const element = rangeElement.getElement();
    
    // We only process elements that contain text
    if (element.editAsText) {
      const textObj = element.asText();
      const elementText = textObj.getText();
      
      let startOffset = 0;
      let endOffset = elementText.length - 1;
      
      if (rangeElement.isPartial()) {
        startOffset = rangeElement.getStartOffset();
        endOffset = rangeElement.getEndOffset();
      }
      
      const subText = elementText.substring(startOffset, endOffset + 1);
      
      // Extract non-whitespace characters and their styles
      let rowData = [];
      for (let charIndex = 0; charIndex < subText.length; charIndex++) {
        const char = subText[charIndex];
        if (char.match(/[^\s]/)) {
          // Calculate the absolute index in the full text element
          const absCharIndex = startOffset + charIndex;
          const charAttributes = textObj.getAttributes(absCharIndex);
          
          rowData.push({
            text: char,
            attributes: charAttributes
          });
        }
      }
      
      if (rowData.length > 0) {
        allRows.push(rowData);
        maxColumns = Math.max(maxColumns, rowData.length);
      }
    }
  }
  
  if (allRows.length === 0) {
    ui.alert('Could not find any letters to form a word search grid.');
    return;
  }

  // Determine dynamic cell sizing proportional to the font size of the first letter
  let fontSize = 12;
  if (allRows.length > 0 && allRows[0].length > 0) {
    // Access FONT_SIZE attribute, default to 12 if not explicitly set
    fontSize = allRows[0][0].attributes[DocumentApp.Attribute.FONT_SIZE] || 12;
  }
  
  const colWidth = fontSize * 2.0; // Perfect square horizontal space (e.g. 24pt for 12pt font)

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
  table.setBorderWidth(0); // Word search puzzle is completely borderless/transparent
  const numColumns = maxColumns;

  // 5. Fill the table and enforce square geometry, tight centering, and cell padding
  for (let i = 0; i < allRows.length; i++) {
    const rowData = allRows[i];
    const tableRow = table.appendTableRow();
    
    // Set the row's minimum height to match the column width for a perfect square grid
    tableRow.setMinimumHeight(colWidth);
    
    for (let j = 0; j < numColumns; j++) {
      const cell = tableRow.appendTableCell();
      
      // Set cell padding to 1pt on all sides to keep the letter geometrically centered
      cell.setPaddingTop(1);
      cell.setPaddingBottom(1);
      cell.setPaddingLeft(1);
      cell.setPaddingRight(1);
      
      const cellParagraph = cell.getChild(0).asParagraph();
      cellParagraph.clear();
      
      if (j < rowData.length) {
        const item = rowData[j];
        if (item) {
          // Append the letter character
          const cellText = cellParagraph.appendText(item.text);
          
          // Apply original rich styles (bold, italic, font family, color)
          if (item.attributes) {
            cellText.setAttributes(item.attributes);
          }
          
          // Enforce center alignment and reset line spacing for tightness
          cellParagraph.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
          cellParagraph.setSpacingAfter(0);
          cellParagraph.setSpacingBefore(0);
          cellParagraph.setLineSpacing(1.0);
        }
      }
    }
  }
  
  // 6. Set all columns to the exact same fixed width to maintain square spacing
  for (let c = 0; c < numColumns; c++) {
      table.setColumnWidth(c, colWidth);
  }
  
  ui.alert('Word search successfully converted to a perfectly square ' + numColumns + 'x' + allRows.length + ' grid.');
}