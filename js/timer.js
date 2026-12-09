let countdownInterval = null;
let timeRemaining = 0;
let workSeconds = 0;
let restSeconds = 0;
let totalReps = 0;
let currentRep = 1;
let isRestPeriod = false;

const feedback = document.getElementById('feedback');
const workTimer = document.getElementById('workTimer');
const restTimer = document.getElementById('restTimer');
const reps = document.getElementById('reps');
const submitBtn = document.getElementById('submitBtn');

function startTimer(event) {
    event?.preventDefault();
    clearInterval(countdownInterval);

    workSeconds = parseInt(workTimer.value, 10);
    restSeconds = parseInt(restTimer.value, 10);
    totalReps = parseInt(reps.value, 10);

    if (
        !Number.isInteger(workSeconds) ||
        workSeconds <= 0 ||
        !Number.isInteger(restSeconds) ||
        restSeconds < 0 ||
        !Number.isInteger(totalReps) ||
        totalReps <= 0
    ) {
        feedback.textContent = 'Enter valid timer values';
        return;
    }

    currentRep = 1;
    isRestPeriod = false;
    timeRemaining = workSeconds;
    updateDisplay();
    countdownInterval = setInterval(tick, 1000);
}

function tick() {
    timeRemaining--;

    if (timeRemaining >= 0) {
        updateDisplay();
        return;
    }

    if (!isRestPeriod && restSeconds > 0 && currentRep <= totalReps) {
        isRestPeriod = true;
        timeRemaining = restSeconds;
        feedback.dataset.phase = `Rest`;
        updateDisplay();
        return;
    }

    if (currentRep < totalReps) {
        currentRep++;
        isRestPeriod = false;
        timeRemaining = workSeconds;
        updateDisplay();
        return;
    }

    clearInterval(countdownInterval);
    isRestPeriod = false;
    feedback.dataset.phase = '';
    feedback.textContent = "Time's Up!";
}

function updateDisplay() {
    const hours = Math.floor(timeRemaining / 3600);
    const minutes = Math.floor((timeRemaining % 3600) / 60);
    const seconds = timeRemaining % 60;
    const formattedTime = [
        String(hours).padStart(2, '0'),
        String(minutes).padStart(2, '0'),
        String(seconds).padStart(2, '0')
    ].join(':');

    const phase = isRestPeriod ? 'Rest' : `Work ${currentRep}/${totalReps}`;
    feedback.textContent = `${phase} • ${formattedTime}`;
}
