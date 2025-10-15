package main

import (
	"encoding/json"
	"fmt"
	"log"
	"net/http"
)

// GenerateAttendanceRequest defines the structure for the API request to generate attendance.
type GenerateAttendanceRequest struct {
	Month string `json:"month"`
}

// GenerateAttendanceResponse defines the structure for the API response after generating attendance.
type GenerateAttendanceResponse struct {
	Message  string `json:"message"`
	FilePath string `json:"filePath,omitempty"`
	Error    string `json:"error,omitempty"`
}

// generateAttendanceHandler handles requests to generate the Excel attendance sheet.
func generateAttendanceHandler(w http.ResponseWriter, r *http.Request) {
	if r.Method != http.MethodPost {
		http.Error(w, "Only POST methodsdfasdf is allowed", http.StatusMethodNotAllowed)
		return
	}

	var req GenerateAttendanceRequest
	if err := json.NewDecoder(r.Body).Decode(&req); err != nil {
		http.Error(w, "Invalid request payload: "+err.Error(), http.StatusBadRequest)
		return
	}

	if req.Month == "" {
		http.Error(w, "Month is required", http.StatusBadRequest)
		return
	}

	// Placeholder for actual attendance generation logic
	// This part will call the refactored logic from main.go
	outputFile, err := generateAttendance(req.Month) // This function will be created/moved from main.go
	if err != nil {
		log.Printf("Error generating attendance for month %s: %v", req.Month, err)
		sendJSONResponse(w, GenerateAttendanceResponse{
			Message: "Failed to generate attendance",
			Error:   err.Error(),
		}, http.StatusInternalServerError)
		return
	}

	sendJSONResponse(w, GenerateAttendanceResponse{
		Message:  "Attendance generated successfully",
		FilePath: outputFile,
	}, http.StatusOK)
}

// sendJSONResponse is a helper to send JSON responses.
func sendJSONResponse(w http.ResponseWriter, data interface{}, statusCode int) {
	w.Header().Set("Content-Type", "application/json")
	w.WriteHeader(statusCode)
	if err := json.NewEncoder(w).Encode(data); err != nil {
		log.Printf("Error sending JSON response: %v", err)
		http.Error(w, "Failed to encode response", http.StatusInternalServerError)
	}
}

// healthCheckHandler responds to /health requests.
func healthCheckHandler(w http.ResponseWriter, r *http.Request) {
	w.WriteHeader(http.StatusOK)
	fmt.Fprintf(w, "OK")
}

// readinessProbeHandler responds to /ready requests.
// This should check if the application is ready to serve traffic (e.g., database connection, external services).
func readinessProbeHandler(w http.ResponseWriter, r *http.Request) {
	// For now, we'll just return OK. In a real application, you'd check dependencies.
	w.WriteHeader(http.StatusOK)
	fmt.Fprintf(w, "Ready")
}

// livenessProbeHandler responds to /live requests.
// This should check if the application is still running.
func livenessProbeHandler(w http.ResponseWriter, r *http.Request) {
	// For now, we'll just return OK.
	w.WriteHeader(http.StatusOK)
	fmt.Fprintf(w, "Live")
}

// setupRouter sets up the HTTP routes.
func setupRouter() *http.ServeMux {
	mux := http.NewServeMux()
	mux.HandleFunc("/health", healthCheckHandler)
	mux.HandleFunc("/ready", readinessProbeHandler)
	mux.HandleFunc("/live", livenessProbeHandler)
	mux.HandleFunc("/generate-attendance", generateAttendanceHandler)
	return mux
}

// startServer starts the HTTP server on the specified port.
func startServer(port string) {
	log.Printf("Starting server on port %s", port)
	router := setupRouter()
	if err := http.ListenAndServe(":"+port, router); err != nil {
		log.Fatalf("Server failed to start: %v", err)
	}
}
