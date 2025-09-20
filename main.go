package main

import (
	"encoding/json"
	"fmt"
	"log"
	"os"
	"time"

	"github.com/xuri/excelize/v2"
)

// Holiday represents a single holiday entry from the JSON file.
type Holiday struct {
	Date string `json:"date"` // Date in "YYYY-MM-DD" format
	Name string `json:"name"`
}

// loadHolidays reads a JSON file containing holiday definitions.
// It returns a map where keys are date strings (YYYY-MM-DD) and values are holiday names.
// If the file does not exist, it logs a warning and returns an empty map.
func loadHolidays(filename string) (map[string]string, error) {
	file, err := os.ReadFile(filename)
	if err != nil {
		if os.IsNotExist(err) {
			log.Printf("Warning: Holiday file '%s' not found. Continuing without holidays.\n", filename)
			return make(map[string]string), nil
		}
		return nil, fmt.Errorf("failed to read holiday file '%s': %w", filename, err)
	}

	var holidays []Holiday
	if err := json.Unmarshal(file, &holidays); err != nil {
		return nil, fmt.Errorf("failed to unmarshal holidays from '%s': %w", filename, err)
	}

	holidayMap := make(map[string]string)
	for _, h := range holidays {
		holidayMap[h.Date] = h.Name
	}
	return holidayMap, nil
}

func main() {
	// Start the HTTP server if no arguments are provided.
	argsWithProg := os.Args
	if len(argsWithProg) < 2 {
		startServer("8080")
	}
}

// generateAttendance generates an Excel attendance sheet for the given month.
// It returns the path to the generated file or an error.
func generateAttendance(monthName string) (string, error) {
	fmt.Println("Processing month:", monthName)

	// Parse the month name (e.g., "January").
	parsedTime, err := time.Parse("January", monthName)
	if err != nil {
		return "", fmt.Errorf("invalid month name '%s': %w", monthName, err)
	}
	targetMonth := parsedTime.Month()

	year := time.Now().Year()

	// Define the attendance period from the 25th of the target month
	// to the 25th of the next month.
	startDate := time.Date(year, targetMonth, 25, 0, 0, 0, 0, time.Local)

	nextMonth := targetMonth + 1
	nextYear := year
	if nextMonth > 12 {
		nextMonth = 1
		nextYear++
	}
	endDate := time.Date(nextYear, nextMonth, 25, 0, 0, 0, 0, time.Local)

	// Load holidays from 'holidays.json'.
	holidays, err := loadHolidays("holidays.json")
	if err != nil {
		return "", fmt.Errorf("error loading holidays: %w", err)
	}

	// Open the base Excel template file.
	f, err := excelize.OpenFile("base_att_template.xlsx")
	if err != nil {
		return "", fmt.Errorf("error in opening file: %w", err)
	}
	defer func() {
		if err := f.Close(); err != nil {
			log.Println("Warning: error closing Excel file:", err)
		}
	}()
	// Get the name of the first sheet, or create a new one if it doesn't exist.
	sheetName := f.GetSheetName(0)
	if sheetName == "" {
		sheetName = "Sheet1"
		f.NewSheet(sheetName)
	}

	row := 1
	// Iterate through each day in the defined period.
	for d := startDate; !d.After(endDate); d = d.AddDate(0, 0, 1) {
		dateStr := d.Format("2006-01-02") // Format date as YYYY-MM-DD
		dayName := d.Weekday().String()

		// Write date to column A.
		cellA := fmt.Sprintf("A%d", row)
		if err := f.SetCellValue(sheetName, cellA, dateStr); err != nil {
			return "", fmt.Errorf("failed to set cell %s: %w", cellA, err)
		}

		// Write day name to column B.
		cellB := fmt.Sprintf("B%d", row)
		if err := f.SetCellValue(sheetName, cellB, dayName); err != nil {
			return "", fmt.Errorf("failed to set cell %s: %w", cellB, err)
		}

		// Determine content for column C (Attendance/Holiday).
		cellC := fmt.Sprintf("C%d", row)
		if holidayName, isHoliday := holidays[dateStr]; isHoliday {
			// If it's a holiday, write the holiday name.
			if err := f.SetCellValue(sheetName, cellC, holidayName); err != nil {
				return "", fmt.Errorf("failed to set cell %s: %w", cellC, err)
			}
		} else if d.Weekday() != time.Saturday && d.Weekday() != time.Sunday {
			// If it's a weekday and not a holiday, write "Present".
			if err := f.SetCellValue(sheetName, cellC, "Present"); err != nil {
				return "", fmt.Errorf("failed to set cell %s: %w", cellC, err)
			}
		}
		// Column C remains empty if it's a weekend and not a holiday.

		row++
	}

	// Save the modified Excel file.
	outputFile := "att_result_final.xlsx"
	if err := f.SaveAs(outputFile); err != nil {
		return "", fmt.Errorf("failed to save updated file: %w", err)
	}

	fmt.Printf("Updated Excel file saved as %s\n", outputFile)
	return outputFile, nil
}
