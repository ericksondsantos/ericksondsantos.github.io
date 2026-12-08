// Global tracking variables
let countdownInterval = null;
let timeRemaining = 0;

// DOM element references
const feedback = document.getElementById('feedback');
const workTimer = document.getElementById('workTimer');
const restTimer = document.getElementById('restTimer');
const reps = document.getElementById('reps');
const submitBtn = document.getElementById('submitBtn');

// Main function to initialize and start the countdown
function startTimer(event) {
    // 1. Safely clear any previously running interval
    clearInterval(countdownInterval);

    // 2. Parse and validate the user input
    const inputSeconds = parseInt(workTimer.value, 10);
    
    if (isNaN(inputSeconds) || inputSeconds <= 0) {
        alert("Please enter a valid number of seconds greater than 0.");
        return;
    }

    // 3. Assign internal countdown state
    timeRemaining = inputSeconds;
    
    // 4. Update the display immediately before starting the loop
    feedback.textContent = `${timeRemaining}!`;

    // 5. Trigger the countdown loop to run every 1000ms (1 second)
    countdownInterval = setInterval(() => {
        timeRemaining--;

        // Update UI components
        updateDisplay(timeRemaining);

        // Terminal condition check
        if (timeRemaining <= 0) {
            clearInterval(countdownInterval);
            timerDisplay.textContent = "Time's Up!";
        }
    }, 1000);
}

// Helper function to format seconds into standard HH:MM:SS format
function updateDisplay(workTimer) {
    const hours = Math.floor(workTimer/ 3600);
    const minutes = Math.floor((workTimer % 3600) / 60);
    const seconds = workTimer % 60;

    // Use padStart to guarantee double digits (e.g., 05 instead of 5)
    const formattedHours = String(hours).padStart(2, '0');
    const formattedMinutes = String(minutes).padStart(2, '0');
    const formattedSeconds = String(seconds).padStart(2, '0');

    timerDisplay.textContent = `${formattedHours}:${formattedMinutes}:${formattedSeconds}`;
}

// Bind function to user interactions
startBtn.addEventListener('click', startTimer);