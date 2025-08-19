// Required packages: npm install xlsx
const fs = require("fs");
const XLSX = require("xlsx");

/**
 * Extract and count groups from Excel comments column
 * @param {string} filePath - Path to the Excel file
 * @param {string} keyword - Keyword to search for (default = "Groups")
 * @returns {object} - Object with group name as key and count as value
 */
function extractGroups(filePath, keyword = "Groups") {
  // Read Excel file
  const workbook = XLSX.readFile(filePath);
  const sheetName = workbook.SheetNames[0]; // first sheet
  const sheet = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" });

  let groupCounts = {};

  sheet.forEach((row) => {
    // Look for "Additional comments" or "Comments and worknotes" columns
    let comment =
      row["Additional comments"] || row["Comments and worknotes"] || "";

    if (typeof comment === "string" && comment.includes(keyword)) {
      // Regex to capture group text inside <I>...</I>
      const regex = new RegExp(`${keyword}\\s*:\\s*\\[code\\]<I>(.*?)</I>\\[/code\\]`, "gi");
      let matches;

      while ((matches = regex.exec(comment)) !== null) {
        let groupsText = matches[1].trim();

        // Split groups by commas
        let groups = groupsText.split(",").map((g) => g.trim());

        groups.forEach((group) => {
          if (group) {
            groupCounts[group] = (groupCounts[group] || 0) + 1;
          }
        });
      }
    }
  });

  return groupCounts;
}

/**
 * Save results to a text file
 * @param {object} groupCounts - Object with group counts
 * @param {string} outputFile - Output file path
 */
function saveResults(groupCounts, outputFile = "group_counts.txt") {
  let output = "Group_name\tNumber of occurrences\n";
  for (const [group, count] of Object.entries(groupCounts)) {
    output += `${group}\t${count}\n`;
  }
  fs.writeFileSync(outputFile, output, "utf-8");
  console.log(`Results saved to ${outputFile}`);
}

// ----------------- Example Run -----------------
const filePath = "coding challenge test (1).xlsx"; // change at runtime
const keyword = "Groups"; // can be changed at runtime

const results = extractGroups(filePath, keyword);
saveResults(results, "group_counts.txt");

