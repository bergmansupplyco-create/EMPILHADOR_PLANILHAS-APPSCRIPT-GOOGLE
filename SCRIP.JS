/**
 * Combines data from multiple external Google Sheets into a single sheet
 * in the current,active spreadsheet.
 */
function importAndCombineExternalSheets() {
  // 1. SETUP: Define the IDs and ranges for all external source sheets.
  // To add more sheets, simply add another object to this array.
  const sources = [
    { 
     //MARINHO
      id: "1GgQU_ldAM9---2Lzmo1zRqsP8G9258sQsCcl7ia2t8c", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //SILVEIRA
      id: "184Vces5h27KplvOgml4-jpDoXvckl-pEyXbaE6yz214", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //LEVATE
      id: "1dZZISm0TRYzuPRth8PF6hOy1XONWQo9OuErSFbjJ10I", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //FORTALEZA
      id: "1hf1Kso2OBfv9MGxXIHhKq9JGLunxVsf8s-VlhqYaEEY", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //LIDER
      id: "1INjjnX6OY5i4HQLG4QwDO30j1BANxuXlrg5Px9nWdvM", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //VIEIRAO
      id: "17VNQye5oDXtES4xajWIzACZY8VkqcOBN2LtsWWnnQCI", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //MORAIS
      id: "14I58ou16sz_c0gadF8HTCCSnqeA6H98X02E_bG0ptP8", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //NOVA ERA
      id: "17shNNyzXmvfa0Nbli6zw72EEX5HsKanCtYJoS0SoMn0", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //REI DO ARROZ
      id: "1XohlE3dgi7sNEcyydhEhi8i7y_3EFLw3_o6ULkjLO30", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //RAMOS
      id: "1VxKSI6E8hWxB5baFguVnaaxWqBfegd1-RLeldviwzu0", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //PIONEIRO
      id: "1dBZLhKMEItJM6Bi4SpLkSEozWRUq0mvN2CPtWsgt2hI", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //SANTO ANTONIO
      id: "1ceNFgL4SUnbHomu8r9HNLtRQ3gCYi8RudJ9HnJ-wn3I", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //DUZEZINHO
      id: "1SHcBMvLHhQHKdy33bd7y_X3NbCNI8xoiGe1k0iRP9Ic", 
      range: "sellout!A1:Z1000" 
    },
    { 
     //MOREIRA
      id: "1LUKoJq--guWyPdehLywOe76cLXDU_c-80IU8aq91Wvs", 
      range: "sellout!A1:Z1000" 
    },
    // Example of adding another sheet:
    // { 
    //   id: "ANOTHER_SPREADSHEET_ID", 
    //   range: "SheetName!A1:Z1000" 
    // }
  ];
  
  const destinationSheetName = "Combined Import";
  let combinedData = [];

  try {
    Logger.log("Script starting...");

    // 2. GET AND COMBINE DATA: Loop through each source.
    for (let i = 0; i < sources.length; i++) {
      const sourceInfo = sources[i];
      Logger.log(`Processing source ${i + 1}: ID=${sourceInfo.id}, Range=${sourceInfo.range}`);
      
      const sourceSpreadsheet = SpreadsheetApp.openById(sourceInfo.id);
      // CORRECTED LINE: Use getRange() for "SheetName!A1" style references.
      const sourceRange = sourceSpreadsheet.getRange(sourceInfo.range);
      
      if (!sourceRange) {
        Logger.log(`Error: Could not find range '${sourceInfo.range}' in spreadsheet with ID '${sourceInfo.id}'. Skipping.`);
        continue; // Skip to the next source
      }
      
      // Filter out empty rows from the source data to avoid errors.
      let data = sourceRange.getValues().filter(row => row.join("").trim() !== "");

      Logger.log(`Found ${data.length} non-empty rows.`);

      if (data.length > 0) {
        // For the first sheet with data, keep the header.
        // For all subsequent sheets, remove the header row.
        if (combinedData.length > 0) { // Check if we already have data (and thus a header)
          data = data.slice(1);
        }
        
        // Add the processed data to our main array.
        combinedData = combinedData.concat(data);
        Logger.log(`Total rows are now ${combinedData.length}.`);
      }
    }

    // 3. WRITE DATA:
    // Check if we have any data to write.
    if (combinedData.length === 0) {
      Logger.log("No data was found in any of the source sheets. Aborting.");
      SpreadsheetApp.getUi().alert("No data was found in any of the source sheets.");
      return;
    }
    
    Logger.log("Writing data to destination sheet...");
    const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let destinationSheet = activeSpreadsheet.getSheetByName(destinationSheetName);
    
    // If the destination sheet doesn't exist, create it. Otherwise, clear it for a fresh import.
    if (destinationSheet) {
      destinationSheet.clear();
    } else {
      destinationSheet = activeSpreadsheet.insertSheet(destinationSheetName);
    }
    
    // Write the combined data to the destination sheet.
    destinationSheet.getRange(1, 1, combinedData.length, combinedData[0].length).setValues(combinedData);
    
    Logger.log("Script finished successfully!");
    SpreadsheetApp.getUi().alert("As planilhas foram combinadas com sucesso!");

  } catch (e) {
    // Log any errors and show an alert to the user.
    Logger.log("An error occurred: " + e.message);
    Logger.log("Stack Trace: " + e.stack);
    SpreadsheetApp.getUi().alert("An error occurred: " + e.message);
  }
}
