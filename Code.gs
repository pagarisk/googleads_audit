/**
 * Google Ads Account Audit Automation Script
 * Extracts active account data and populates a formatted Google Sheet
 */

// =============================================================================
// CONFIGURATION SECTION - UPDATE THESE VARIABLES
// =============================================================================

const CONFIG = {
  client_name: "Your Client Name", // Update with actual client name
  drive_folder_id: "your_drive_folder_id_here", // Update with Google Drive folder ID
  notification_email: "email1@example.com,email2@example.com" // Comma-separated email addresses
};

// =============================================================================
// MAIN EXECUTION FUNCTION
// =============================================================================

function main() {
  try {
    Logger.log("Starting Google Ads audit script for: " + CONFIG.client_name);
    
    // Detect API version and initialize
    const isGAQL = detectAPIVersion();
    Logger.log("Using " + (isGAQL ? "GAQL" : "AWQL") + " query language");
    
    // Create the spreadsheet
    const spreadsheet = createAuditSpreadsheet();
    Logger.log("Created spreadsheet: " + spreadsheet.getUrl());
    
    // Extract and populate data
    populateAccountSettings(spreadsheet, isGAQL);
    populateCampaignSettings(spreadsheet, isGAQL);
    populateAdGroupSettings(spreadsheet, isGAQL);
    
    // Apply formatting to all sheets
    formatAllSheets(spreadsheet);
    
    Logger.log("Audit completed successfully!");
    Logger.log("Spreadsheet URL: " + spreadsheet.getUrl());
    
  } catch (error) {
    handleError("Script execution failed", error);
  }
}

// =============================================================================
// UTILITY FUNCTIONS
// =============================================================================

function detectAPIVersion() {
  try {
    // Try GAQL first
    AdsApp.search("SELECT customer.id FROM customer LIMIT 1");
    return true;
  } catch (e) {
    // Fall back to AWQL
    return false;
  }
}

function createAuditSpreadsheet() {
  try {
    const folder = DriveApp.getFolderById(CONFIG.drive_folder_id);
    const fileName = CONFIG.client_name + " - Google Ads - Account Audit";
    
    const spreadsheet = SpreadsheetApp.create(fileName);
    const file = DriveApp.getFileById(spreadsheet.getId());
    
    // Move to specified folder
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
    
    // Create the three required sheets
    const defaultSheet = spreadsheet.getActiveSheet();
    defaultSheet.setName("Account Settings");
    
    spreadsheet.insertSheet("Campaign Settings");
    spreadsheet.insertSheet("Ad Group Settings");
    
    return spreadsheet;
    
  } catch (error) {
    throw new Error("Failed to create spreadsheet: " + error.message);
  }
}

function handleError(message, error) {
  const errorMsg = message + ": " + error.message;
  Logger.log("ERROR: " + errorMsg);
  
  // Send error notification
  if (CONFIG.notification_email) {
    const emails = CONFIG.notification_email.split(',').map(email => email.trim());
    const subject = "Google Ads Audit Script Error - " + CONFIG.client_name;
    const body = "The Google Ads audit script encountered an error:\n\n" + 
                 errorMsg + "\n\n" +
                 "Please check the script logs for more details.\n\n" +
                 "Timestamp: " + new Date().toString();
    
    try {
      emails.forEach(email => {
        MailApp.sendEmail(email, subject, body);
      });
    } catch (emailError) {
      Logger.log("Failed to send error notification: " + emailError.message);
    }
  }
}

// =============================================================================
// DATA EXTRACTION FUNCTIONS
// =============================================================================

function populateAccountSettings(spreadsheet, isGAQL) {
  try {
    Logger.log("Populating Account Settings...");
    
    const sheet = spreadsheet.getSheetByName("Account Settings");
    
    // Set headers
    const headers = [
      "Account", "Auto Tagging", "Tracking Template", "Final URL Suffix",
      "Custom Parameters Name", "Custom Parameters Value", "Negative Keyword Lists",
      "No. IP Exclusions", "Auto-Apply", "Customer Match"
    ];
    
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    // Get account data
    let accountName = "";
    let autoTagging = "";
    let trackingTemplate = "";
    let finalUrlSuffix = "";
    let customParamsName = "";
    let customParamsValue = "";
    
    if (isGAQL) {
      const accountQuery = "SELECT customer.descriptive_name, customer.auto_tagging_enabled, customer.tracking_url_template, customer.final_url_suffix FROM customer";
      const accountReport = AdsApp.search(accountQuery);
      
      for (const row of accountReport) {
        accountName = row.customer.descriptiveName || "";
        autoTagging = row.customer.autoTaggingEnabled ? "Yes" : "No";
        trackingTemplate = row.customer.trackingUrlTemplate || "";
        finalUrlSuffix = row.customer.finalUrlSuffix || "";
        break;
      }
    } else {
      const account = AdsApp.currentAccount();
      accountName = account.getName();
      // AWQL doesn't have direct access to these settings, so we'll mark as "N/A"
      autoTagging = "N/A (Check manually)";
      trackingTemplate = "N/A (Check manually)";
      finalUrlSuffix = "N/A (Check manually)";
    }
    
    // Get negative keyword lists
    let negativeKeywordLists = "";
    try {
      const negLists = AdsApp.negativeKeywordLists()
        .withCondition("Status = ENABLED")
        .get();
      
      const listNames = [];
      while (negLists.hasNext()) {
        const negList = negLists.next();
        listNames.push(negList.getName());
      }
      negativeKeywordLists = listNames.join(", ");
    } catch (e) {
      negativeKeywordLists = "Error retrieving";
    }
    
    // Get IP exclusions count
    let ipExclusions = 0;
    try {
      const campaigns = AdsApp.campaigns().withCondition("Status = ENABLED").get();
      while (campaigns.hasNext()) {
        const campaign = campaigns.next();
        ipExclusions += campaign.getExcludedIpAddresses().length;
      }
    } catch (e) {
      ipExclusions = "Error retrieving";
    }
    
    // Populate data row
    const rowData = [
      accountName,
      autoTagging,
      trackingTemplate,
      finalUrlSuffix,
      customParamsName,
      customParamsValue,
      negativeKeywordLists,
      ipExclusions,
      "Manual Check Required",
      "Manual Check Required"
    ];
    
    sheet.getRange(2, 1, 1, rowData.length).setValues([rowData]);
    
  } catch (error) {
    throw new Error("Failed to populate Account Settings: " + error.message);
  }
}

function populateCampaignSettings(spreadsheet, isGAQL) {
  try {
    Logger.log("Populating Campaign Settings...");
    
    const sheet = spreadsheet.getSheetByName("Campaign Settings");
    
    // Set headers
    const headers = [
      "Campaign", "Budget", "Status", "Target CPA", "Target ROAS", "Target CPC",
      "Account", "Campaign Type", "Campaign Subtype", "Bid Strategy", "Networks",
      "Ad Rotation", "Language", "Location", "Ad Schedule", "Active Bid Adjustments",
      "Devices", "Broad Match Keywords", "Audience Segment Targeting Setting",
      "Audience Segment", "Brands", "Tracking Template", "Final URL Suffix",
      "No. Extensions (Total)", "Extensions (Sitelinks)", "Extensions (Callout)",
      "Extensions (Structured Snippet)", "Extensions (Image)", "Extensions (Business Name)",
      "Extensions (Business Logo)"
    ];
    
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    const campaigns = AdsApp.campaigns()
      .withCondition("Status = ENABLED")
      .get();
    
    const data = [];
    const accountName = AdsApp.currentAccount().getName();
    
    while (campaigns.hasNext()) {
      const campaign = campaigns.next();
      
      try {
        // Basic campaign info
        const campaignName = campaign.getName();
        const budget = campaign.getBudget().getAmount();
        const status = campaign.getStatus();
        const campaignType = campaign.getType();
        const biddingStrategy = campaign.getBiddingStrategyType();
        
        // Bid strategy targets
        let targetCPA = "";
        let targetROAS = "";
        let targetCPC = "";
        
        try {
          if (biddingStrategy === "TARGET_CPA") {
            targetCPA = campaign.bidding().getTargetCpa() || "";
          } else if (biddingStrategy === "TARGET_ROAS") {
            targetROAS = campaign.bidding().getTargetRoas() || "";
          } else if (biddingStrategy === "MANUAL_CPC") {
            targetCPC = campaign.bidding().getEnhancedCpcEnabled() ? "Enhanced CPC" : "Manual CPC";
          }
        } catch (e) {
          // Ignore bidding strategy errors
        }
        
        // Networks
        let networks = [];
        try {
          if (campaign.getNetworkSetting().getGoogleSearch()) networks.push("Search");
          if (campaign.getNetworkSetting().getSearchPartners()) networks.push("Search Partners");
          if (campaign.getNetworkSetting().getGoogleDisplay()) networks.push("Display");
        } catch (e) {
          networks = ["Manual Check Required"];
        }
        
        // Languages
        let languages = "";
        try {
          const languageTargets = campaign.targeting().languages().get();
          const languageNames = [];
          while (languageTargets.hasNext()) {
            languageNames.push(languageTargets.next().getName());
          }
          languages = languageNames.join(", ");
        } catch (e) {
          languages = "Manual Check Required";
        }
        
        // Locations
        let locations = "";
        try {
          const locationTargets = campaign.targeting().targetedLocations().get();
          const locationNames = [];
          while (locationTargets.hasNext()) {
            locationNames.push(locationTargets.next().getName());
          }
          locations = locationNames.join(", ");
        } catch (e) {
          locations = "Manual Check Required";
        }
        
        // Extensions count
        let totalExtensions = 0;
        let sitelinks = 0;
        let callouts = 0;
        let structuredSnippets = 0;
        let images = 0;
        let businessName = 0;
        let businessLogo = 0;
        
        try {
          const extensions = campaign.extensions();
          sitelinks = extensions.sitelinks().get().totalNumEntities();
          callouts = extensions.callouts().get().totalNumEntities();
          structuredSnippets = extensions.snippets().get().totalNumEntities();
          
          totalExtensions = sitelinks + callouts + structuredSnippets;
        } catch (e) {
          // Extension data not available
        }
        
        // Broad match keywords count
        let broadMatchKeywords = 0;
        try {
          const keywords = campaign.keywords()
            .withCondition("Status = ENABLED")
            .withCondition("MatchType = BROAD")
            .get();
          broadMatchKeywords = keywords.totalNumEntities();
        } catch (e) {
          broadMatchKeywords = "Error";
        }
        
        const rowData = [
          campaignName,
          budget,
          status,
          targetCPA,
          targetROAS,
          targetCPC,
          accountName,
          campaignType,
          "", // Campaign Subtype - would need manual mapping
          biddingStrategy,
          networks.join(", "),
          "Manual Check Required", // Ad Rotation
          languages,
          locations,
          "Manual Check Required", // Ad Schedule
          "Manual Check Required", // Active Bid Adjustments
          "Manual Check Required", // Devices
          broadMatchKeywords,
          "Manual Check Required", // Audience Segment Targeting Setting
          "Manual Check Required", // Audience Segment
          "Manual Check Required", // Brands
          campaign.getTrackingTemplate() || "",
          campaign.getFinalUrlSuffix() || "",
          totalExtensions,
          sitelinks,
          callouts,
          structuredSnippets,
          images,
          businessName,
          businessLogo
        ];
        
        data.push(rowData);
        
      } catch (campaignError) {
        Logger.log("Error processing campaign " + campaign.getName() + ": " + campaignError.message);
        continue;
      }
    }
    
    if (data.length > 0) {
      sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    }
    
  } catch (error) {
    throw new Error("Failed to populate Campaign Settings: " + error.message);
  }
}

function populateAdGroupSettings(spreadsheet, isGAQL) {
  try {
    Logger.log("Populating Ad Group Settings...");
    
    const sheet = spreadsheet.getSheetByName("Ad Group Settings");
    
    // Set headers
    const headers = [
      "Campaign", "Ad Group", "No. Ads", "Bidding", "AI Max (on/off)",
      "Tracking Template", "Final URL Suffix", "Custom Parameters (Name)",
      "Custom Parameters (Value)", "Ad Rotation"
    ];
    
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    
    const data = [];
    
    if (isGAQL) {
      // Use GAQL search queries
      const adGroupQuery = `
        SELECT 
          campaign.name,
          ad_group.name,
          ad_group.status,
          ad_group.type,
          ad_group.tracking_url_template,
          ad_group.final_url_suffix
        FROM ad_group 
        WHERE ad_group.status = 'ENABLED' 
        AND campaign.status = 'ENABLED'
      `;
      
      const adGroupReport = AdsApp.search(adGroupQuery);
      
      for (const row of adGroupReport) {
        try {
          const campaign = row.campaign;
          const adGroup = row.adGroup;
          
          const campaignName = campaign.name || "";
          const adGroupName = adGroup.name || "";
          
          // Get ad count with separate query
          let adsCount = 0;
          try {
            const adsQuery = `
              SELECT ad_group_ad.ad.id 
              FROM ad_group_ad 
              WHERE ad_group.name = '${adGroupName.replace(/'/g, "\\'")}' 
              AND campaign.name = '${campaignName.replace(/'/g, "\\'")}' 
              AND ad_group_ad.status = 'ENABLED'
            `;
            const adsReport = AdsApp.search(adsQuery);
            for (const adRow of adsReport) {
              adsCount++;
            }
          } catch (e) {
            adsCount = "Error";
          }
          
          const rowData = [
            campaignName,
            adGroupName,
            adsCount,
            adGroup.type || "Manual Check Required",
            "Manual Check Required", // AI Max
            adGroup.trackingUrlTemplate || "",
            adGroup.finalUrlSuffix || "",
            "", // Custom Parameters Name
            "", // Custom Parameters Value
            "Manual Check Required" // Ad Rotation
          ];
          
          data.push(rowData);
          
        } catch (adGroupError) {
          Logger.log("Error processing GAQL ad group row: " + adGroupError.message);
          continue;
        }
      }
      
    } else {
      // Use AWQL approach
      const adGroups = AdsApp.adGroups()
        .withCondition("Status = ENABLED")
        .withCondition("CampaignStatus = ENABLED")
        .get();
      
      while (adGroups.hasNext()) {
        const adGroup = adGroups.next();
        
        try {
          const campaignName = adGroup.getCampaign().getName();
          const adGroupName = adGroup.getName();
          
          // Count active ads
          let adsCount = 0;
          try {
            const ads = adGroup.ads().withCondition("Status = ENABLED").get();
            adsCount = ads.totalNumEntities();
          } catch (e) {
            adsCount = "Error";
          }
          
          // Get bidding info
          let bidding = "";
          try {
            const biddingStrategy = adGroup.getBiddingStrategyType();
            bidding = biddingStrategy || "Manual Check Required";
          } catch (e) {
            bidding = "Manual Check Required";
          }
          
          const rowData = [
            campaignName,
            adGroupName,
            adsCount,
            bidding,
            "Manual Check Required", // AI Max
            adGroup.getTrackingTemplate() || "",
            adGroup.getFinalUrlSuffix() || "",
            "", // Custom Parameters Name
            "", // Custom Parameters Value
            "Manual Check Required" // Ad Rotation
          ];
          
          data.push(rowData);
          
        } catch (adGroupError) {
          Logger.log("Error processing AWQL ad group " + adGroup.getName() + ": " + adGroupError.message);
          continue;
        }
      }
    }
    
    if (data.length > 0) {
      sheet.getRange(2, 1, data.length, headers.length).setValues(data);
    }
    
  } catch (error) {
    throw new Error("Failed to populate Ad Group Settings: " + error.message);
  }
}

// =============================================================================
// FORMATTING FUNCTIONS
// =============================================================================

function formatAllSheets(spreadsheet) {
  try {
    Logger.log("Applying formatting to all sheets...");
    
    const sheets = ["Account Settings", "Campaign Settings", "Ad Group Settings"];
    
    sheets.forEach(sheetName => {
      const sheet = spreadsheet.getSheetByName(sheetName);
      formatSheet(sheet);
    });
    
  } catch (error) {
    throw new Error("Failed to format sheets: " + error.message);
  }
}

function formatSheet(sheet) {
  try {
    const lastRow = Math.max(sheet.getLastRow(), 1);
    const lastCol = sheet.getLastColumn();
    
    if (lastCol === 0) return; // Skip empty sheets
    
    // Set font to Montserrat for entire sheet
    const fullRange = sheet.getRange(1, 1, lastRow, lastCol);
    fullRange.setFontFamily("Montserrat");
    
    // Freeze header row
    sheet.setFrozenRows(1);
    
    // Format header row
    const headerRange = sheet.getRange(1, 1, 1, lastCol);
    headerRange.setBackground("#317773");
    headerRange.setFontColor("#ffffff");
    headerRange.setFontWeight("bold");
    
    // Auto-resize columns
    for (let i = 1; i <= lastCol; i++) {
      sheet.autoResizeColumn(i);
    }
    
    Logger.log("Formatted sheet: " + sheet.getName());
    
  } catch (error) {
    Logger.log("Error formatting sheet " + sheet.getName() + ": " + error.message);
  }
}
