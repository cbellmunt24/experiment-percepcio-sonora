/* ==========================================================
   Experiment de Percepció Sonora
   ESMUC (Sonologia) · Psicoacústica · Carlos Bellmunt

   Web Audio API — Control precís d'amplitud en dB
   ========================================================== */

// ============================================================
//  CONFIGURACIÓ
// ============================================================

const CONFIG = {
    // ---------- Google Apps Script Web App URL ----------
    // IMPORTANT: Substitueix aquesta URL per la del teu desplegament.
    SHEETS_URL: 'https://script.google.com/macros/s/AKfycbwNfNNjPem_jrGrimgAev5eZjT-TV4VEcq3uHJeRkyz_w-jPjO-DXtn45XgpgxjusAnGg/exec',

    // ---------- Àudio ----------
    SAMPLE_RATE:    44100,
    BASE_GAIN_DB:   -20,        // Nivell de referència en dBFS (segur per auriculars)
    TONE_DURATION:  0.5,        // 500 ms
    FADE_DURATION:  0.01,       // 10 ms fade in/out
    GAP_DURATION:   0.5,        // 500 ms entre sons

    // ---------- Estímuls ----------
    WAVEFORMS:    ['sine', 'sawtooth'],
    FREQUENCIES:  [500, 1000, 2000, 4000],   // Hz
    DELTA_DB:     [0, 0.5, 1, 2, 3, 5],      // Diferències dB

    // ---------- Familiarització ----------
    PRACTICE_TRIALS: 6,

    // ---------- Repeticions ----------
    REPETITIONS: 1   // Trials per condició (1 = 48 trials, 2 = 96)
};

// ============================================================
//  ESTAT GLOBAL
// ============================================================

const STATE = {
    audioCtx: null,
    participant: { id: '', name: '', age: 0, experience: '' },
    practiceTrials: [],
    experimentTrials: [],
    currentTrialIndex: 0,
    isPlaying: false,
    results: []
};

// ============================================================
//  UTILITATS D'ÀUDIO
// ============================================================

/**
 * Converteix dB a guany lineal.
 * Formula: gain = 10^(dB / 20)
 */
function dbToLinear(dB) {
    return Math.pow(10, dB / 20);
}

/**
 * Retorna el guany lineal base (referència).
 * Amb BASE_GAIN_DB = -20 dBFS, el guany és 0.1 (ben per sota del clipping).
 */
function getBaseGain() {
    return dbToLinear(CONFIG.BASE_GAIN_DB);
}

/**
 * Inicialitza l'AudioContext (cal fer-ho després d'una interacció de l'usuari).
 */
function ensureAudioContext() {
    if (!STATE.audioCtx || STATE.audioCtx.state === 'closed') {
        STATE.audioCtx = new (window.AudioContext || window.webkitAudioContext)({
            sampleRate: CONFIG.SAMPLE_RATE
        });
    }
    if (STATE.audioCtx.state === 'suspended') {
        STATE.audioCtx.resume();
    }
    return STATE.audioCtx;
}

/**
 * Reprodueix un to amb control precís d'amplitud.
 *
 * @param {string}  waveform   - 'sine' o 'sawtooth'
 * @param {number}  frequency  - Hz
 * @param {number}  gainDB     - Guany en dBFS
 * @param {number}  startTime  - Temps AudioContext on començar
 * @returns {number} Temps de finalització del to
 */
function scheduleTone(waveform, frequency, gainDB, startTime) {
    const ctx = STATE.audioCtx;
    const dur = CONFIG.TONE_DURATION;
    const fade = CONFIG.FADE_DURATION;
    const linearGain = dbToLinear(gainDB);

    // Oscil·lador
    const osc = ctx.createOscillator();
    osc.type = waveform;
    osc.frequency.setValueAtTime(frequency, startTime);

    // GainNode per control d'amplitud + rampes
    const gain = ctx.createGain();

    // Rampa d'entrada (fade in): 0 → linearGain en 10 ms
    gain.gain.setValueAtTime(0, startTime);
    gain.gain.linearRampToValueAtTime(linearGain, startTime + fade);

    // Mantenir nivell durant la part central
    gain.gain.setValueAtTime(linearGain, startTime + dur - fade);

    // Rampa de sortida (fade out): linearGain → 0 en 10 ms
    gain.gain.linearRampToValueAtTime(0, startTime + dur);

    // Connexió
    osc.connect(gain);
    gain.connect(ctx.destination);

    // Programar inici i fi
    osc.start(startTime);
    osc.stop(startTime + dur + 0.01); // petit marge de seguretat

    return startTime + dur;
}

/**
 * Reprodueix una parella de sons (trial) amb timing precís.
 *
 * @param {object} trial - { waveform, frequency, deltaDB, louderPosition }
 * @returns {Promise} Es resol quan la reproducció ha acabat
 */
function playTrialPair(trial) {
    return new Promise((resolve) => {
        const ctx = ensureAudioContext();
        const baseDB = CONFIG.BASE_GAIN_DB;
        const louderDB = baseDB + trial.deltaDB;

        // Determinar quin guany va primer i quin segon
        let firstDB, secondDB;
        if (trial.louderPosition === 1) {
            firstDB = louderDB;
            secondDB = baseDB;
        } else {
            firstDB = baseDB;
            secondDB = louderDB;
        }

        // Programar amb AudioContext.currentTime per timing precís
        const t0 = ctx.currentTime + 0.1; // 100 ms de marge per programació
        const t1End = scheduleTone(trial.waveform, trial.frequency, firstDB, t0);
        const t2Start = t1End + CONFIG.GAP_DURATION;
        const t2End = scheduleTone(trial.waveform, trial.frequency, secondDB, t2Start);

        // Calcular durada total i esperar
        const totalDuration = (t2End - t0 + 0.05) * 1000; // ms
        setTimeout(resolve, totalDuration);
    });
}

// ============================================================
//  GENERACIÓ DE TRIALS
// ============================================================

/**
 * Genera totes les combinacions de condicions experimentals.
 */
function generateTrials() {
    const trials = [];

    for (let rep = 0; rep < CONFIG.REPETITIONS; rep++) {
        for (const waveform of CONFIG.WAVEFORMS) {
            for (const frequency of CONFIG.FREQUENCIES) {
                for (const deltaDB of CONFIG.DELTA_DB) {
                    // Posició aleatòria: el so més fort pot ser primer (1) o segon (2)
                    const louderPosition = Math.random() < 0.5 ? 1 : 2;

                    trials.push({
                        waveform,
                        frequency,
                        deltaDB,
                        louderPosition,
                        // Per ΔdB = 0, la resposta correcta és aleatòria
                        // (no hi ha so més fort), però marquem una posició per consistència
                        correctAnswer: deltaDB === 0 ? louderPosition : louderPosition
                    });
                }
            }
        }
    }

    // Barrejar aleatòriament (Fisher-Yates)
    for (let i = trials.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [trials[i], trials[j]] = [trials[j], trials[i]];
    }

    return trials;
}

/**
 * Genera trials de familiarització (diferències grans per facilitar).
 */
function generatePracticeTrials() {
    const practiceDeltas = [5, 3, 2, 1, 3, 5];
    const trials = [];

    for (let i = 0; i < CONFIG.PRACTICE_TRIALS; i++) {
        const waveform = CONFIG.WAVEFORMS[i % 2];
        const frequency = CONFIG.FREQUENCIES[i % CONFIG.FREQUENCIES.length];
        const deltaDB = practiceDeltas[i];
        const louderPosition = Math.random() < 0.5 ? 1 : 2;

        trials.push({
            waveform,
            frequency,
            deltaDB,
            louderPosition,
            correctAnswer: louderPosition
        });
    }

    return trials;
}

// ============================================================
//  ID DE PARTICIPANT
// ============================================================

function generateParticipantId() {
    const now = new Date();
    const ts = now.toISOString().replace(/[-:T]/g, '').slice(0, 14);
    const rand = Math.random().toString(36).slice(2, 6).toUpperCase();
    return `P_${ts}_${rand}`;
}

// ============================================================
//  NAVEGACIÓ DE PANTALLES
// ============================================================

function showScreen(screenId) {
    document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
    document.getElementById(screenId).classList.add('active');
}

// ============================================================
//  PANTALLA: BENVINGUDA
// ============================================================

document.getElementById('btn-start').addEventListener('click', () => {
    showScreen('screen-form');
});

// ============================================================
//  PANTALLA: FORMULARI
// ============================================================

document.getElementById('participant-form').addEventListener('submit', (e) => {
    e.preventDefault();

    const name = document.getElementById('input-name').value.trim();
    const age = parseInt(document.getElementById('input-age').value, 10);
    const experience = document.getElementById('input-experience').value;

    STATE.participant = {
        id: generateParticipantId(),
        name,
        age,
        experience
    };

    showScreen('screen-calibration');
});

// ============================================================
//  PANTALLA: CALIBRATGE
// ============================================================

document.getElementById('btn-calibrate').addEventListener('click', () => {
    const ctx = ensureAudioContext();
    const t0 = ctx.currentTime + 0.05;

    // Reproduir 1 segon de sinusoide a 1000 Hz al nivell base
    scheduleTone('sine', 1000, CONFIG.BASE_GAIN_DB, t0);

    document.getElementById('btn-calibrate-done').disabled = false;
});

document.getElementById('btn-calibrate-done').addEventListener('click', () => {
    // Generar trials
    STATE.practiceTrials = generatePracticeTrials();
    STATE.experimentTrials = generateTrials();

    STATE.currentTrialIndex = 0;
    showScreen('screen-practice');
});

// ============================================================
//  PANTALLA: FAMILIARITZACIÓ
// ============================================================

const practiceStatusEl = document.getElementById('practice-status');
const practiceProgressEl = document.getElementById('practice-progress');
const practiceFeedbackEl = document.getElementById('practice-feedback');
const practiceResponseEl = document.getElementById('practice-response');
const btnPracticePlay = document.getElementById('btn-practice-play');

btnPracticePlay.addEventListener('click', async () => {
    if (STATE.isPlaying) return;
    STATE.isPlaying = true;

    const trial = STATE.practiceTrials[STATE.currentTrialIndex];

    btnPracticePlay.disabled = true;
    practiceResponseEl.style.display = 'none';
    practiceFeedbackEl.textContent = '';
    practiceFeedbackEl.className = 'feedback';
    practiceStatusEl.textContent = 'Escoltant so 1...';
    practiceStatusEl.className = 'player-status playing';

    // Actualitzar l'estat visual durant la reproducció
    const ctx = STATE.audioCtx;
    const dur = CONFIG.TONE_DURATION;
    const gap = CONFIG.GAP_DURATION;

    setTimeout(() => {
        practiceStatusEl.textContent = 'Escoltant so 2...';
    }, (dur + gap) * 1000);

    await playTrialPair(trial);

    practiceStatusEl.textContent = 'Quin so sonava més fort?';
    practiceStatusEl.className = 'player-status';
    practiceResponseEl.style.display = 'flex';
    STATE.isPlaying = false;
});

practiceResponseEl.addEventListener('click', (e) => {
    const btn = e.target.closest('[data-choice]');
    if (!btn || STATE.isPlaying) return;

    const choice = parseInt(btn.dataset.choice, 10);
    const trial = STATE.practiceTrials[STATE.currentTrialIndex];
    const correct = choice === trial.correctAnswer;

    // Feedback visual
    if (correct) {
        practiceFeedbackEl.textContent = 'Correcte!';
        practiceFeedbackEl.className = 'feedback correct';
    } else {
        const pos = trial.correctAnswer === 1 ? 'primer' : 'segon';
        practiceFeedbackEl.textContent = `Incorrecte — el ${pos} so era més fort.`;
        practiceFeedbackEl.className = 'feedback incorrect';
    }

    practiceResponseEl.style.display = 'none';

    // Avançar
    STATE.currentTrialIndex++;

    if (STATE.currentTrialIndex >= STATE.practiceTrials.length) {
        // Fi de familiarització
        setTimeout(() => {
            practiceStatusEl.textContent = 'Familiarització completada.';
            btnPracticePlay.style.display = 'none';
            document.getElementById('btn-start-experiment').style.display = 'inline-block';
        }, 1500);
    } else {
        setTimeout(() => {
            practiceProgressEl.textContent =
                `Prova ${STATE.currentTrialIndex + 1} / ${STATE.practiceTrials.length}`;
            practiceStatusEl.textContent = 'Prem "Reproduir" per escoltar els sons';
            btnPracticePlay.disabled = false;
            practiceFeedbackEl.textContent = '';
            practiceFeedbackEl.className = 'feedback';
        }, 1500);
    }
});

// ============================================================
//  PANTALLA: EXPERIMENT PRINCIPAL
// ============================================================

document.getElementById('btn-start-experiment').addEventListener('click', () => {
    STATE.currentTrialIndex = 0;
    STATE.results = [];
    showScreen('screen-experiment');
    updateExperimentProgress();
});

const experimentStatusEl = document.getElementById('experiment-status');
const experimentProgressEl = document.getElementById('experiment-progress');
const experimentResponseEl = document.getElementById('experiment-response');
const btnExperimentPlay = document.getElementById('btn-experiment-play');

function updateExperimentProgress() {
    experimentProgressEl.textContent =
        `Prova ${STATE.currentTrialIndex + 1} / ${STATE.experimentTrials.length}`;
}

btnExperimentPlay.addEventListener('click', async () => {
    if (STATE.isPlaying) return;
    STATE.isPlaying = true;

    const trial = STATE.experimentTrials[STATE.currentTrialIndex];

    btnExperimentPlay.disabled = true;
    experimentResponseEl.style.display = 'none';
    experimentStatusEl.textContent = 'Escoltant so 1...';
    experimentStatusEl.className = 'player-status playing';

    const dur = CONFIG.TONE_DURATION;
    const gap = CONFIG.GAP_DURATION;

    setTimeout(() => {
        experimentStatusEl.textContent = 'Escoltant so 2...';
    }, (dur + gap) * 1000);

    await playTrialPair(trial);

    experimentStatusEl.textContent = 'Quin so sonava més fort?';
    experimentStatusEl.className = 'player-status';
    experimentResponseEl.style.display = 'flex';
    STATE.isPlaying = false;
});

experimentResponseEl.addEventListener('click', async (e) => {
    const btn = e.target.closest('[data-choice]');
    if (!btn || STATE.isPlaying) return;

    // Desactivar botons immediatament per evitar doble clic
    experimentResponseEl.querySelectorAll('.btn-choice').forEach(b => b.disabled = true);

    const choice = parseInt(btn.dataset.choice, 10);
    const trial = STATE.experimentTrials[STATE.currentTrialIndex];
    const correct = choice === trial.correctAnswer;

    // Registrar resultat
    const result = {
        participantId:      STATE.participant.id,
        name:               STATE.participant.name,
        age:                STATE.participant.age,
        experience:         STATE.participant.experience,
        waveform:           trial.waveform,
        frequency:          trial.frequency,
        deltaDB:            trial.deltaDB,
        louderPosition:     trial.louderPosition,
        participantChoice:  choice,
        correct:            correct,
        timestamp:          new Date().toISOString()
    };

    STATE.results.push(result);

    // Avançar
    STATE.currentTrialIndex++;
    experimentResponseEl.style.display = 'none';

    if (STATE.currentTrialIndex >= STATE.experimentTrials.length) {
        // Experiment completat — enviar TOTES les dades d'un cop
        sendAllResultsToSheets();
        showScreen('screen-end');
    } else {
        // Reactivar botons per al proper trial
        experimentResponseEl.querySelectorAll('.btn-choice').forEach(b => b.disabled = false);
        updateExperimentProgress();
        experimentStatusEl.textContent = 'Prem "Reproduir" per escoltar els sons';
        btnExperimentPlay.disabled = false;
    }
});

// ============================================================
//  ENVIAMENT A GOOGLE SHEETS
// ============================================================

/**
 * Envia TOTS els resultats a Google Sheets un cop l'experiment s'ha completat.
 * Només es crida quan el participant ha acabat totes les proves.
 */
async function sendAllResultsToSheets() {
    if (CONFIG.SHEETS_URL === 'PASTE_YOUR_APPS_SCRIPT_URL_HERE') {
        console.warn('Google Sheets URL no configurada. Resultats guardats localment.');
        console.log('Resultats:', STATE.results);
        return;
    }

    const payload = {
        completed: true,
        participant: STATE.participant,
        results: STATE.results
    };

    try {
        await fetch(CONFIG.SHEETS_URL, {
            method: 'POST',
            mode: 'no-cors',    // Apps Script requereix no-cors des del navegador
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
        });
        console.log('Resultats enviats correctament a Google Sheets.');
    } catch (err) {
        console.error('Error enviant a Google Sheets:', err);
        // Els resultats es mantenen a STATE.results com a backup
    }
}

// ============================================================
//  BACKUP LOCAL: descarregar resultats com a CSV si cal
// ============================================================

/**
 * Permet descarregar els resultats localment (backup de seguretat).
 * Pots cridar downloadResults() des de la consola del navegador.
 */
function downloadResults() {
    if (STATE.results.length === 0) {
        console.warn('No hi ha resultats per descarregar.');
        return;
    }

    const headers = Object.keys(STATE.results[0]);
    const csv = [
        headers.join(','),
        ...STATE.results.map(r => headers.map(h => {
            const val = r[h];
            return typeof val === 'string' && val.includes(',') ? `"${val}"` : val;
        }).join(','))
    ].join('\n');

    const blob = new Blob([csv], { type: 'text/csv' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `experiment_${STATE.participant.id}.csv`;
    a.click();
    URL.revokeObjectURL(url);
}

// Exposar a la consola
window.downloadResults = downloadResults;

console.log(
    '%cExperiment de Percepció Sonora — ESMUC',
    'font-size: 14px; font-weight: bold; color: #2c5f8a;'
);
console.log('Per descarregar resultats localment: downloadResults()');
