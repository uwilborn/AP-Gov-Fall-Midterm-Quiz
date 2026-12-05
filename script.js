
'use strict';

const FILE = './AP_Gov_Kahoot_136_Questions.xlsx';
const ROUND_SIZE = 10;
const TIME_LIMIT = 60;
const PENALTY = 3;

const $ = id => document.getElementById(id);

const start = $('start');
const quiz = $('quiz');
const rules = $('rules');
const counter = $('counter');
const scoreEl = $('score');
const finalscore = $('finalscore');
const saveQuiz = $('saveQuiz');

let bank = [];
let remaining = [];
let round = [];
let index = 0;
let score = 0;
let deadline = 0;
let timer;
let active = false;
let answered = false;
let missed = [];

// Randomize questions and answers
function shuffle(items) {
    const a = [...items];

    for (let i = a.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [a[i], a[j]] = [a[j], a[i]];
    }

    return a;
}

// Load vocabulary from Excel
async function loadQuestions() {
    if (typeof XLSX === 'undefined') {
        throw new Error(
            'Excel reader missing. Check index.html.'
        );
    }

    const response = await fetch(FILE);

    if (!response.ok) {
        throw new Error('Cannot find ' + FILE);
    }

    const book = XLSX.read(
        await response.arrayBuffer(),
        { type: 'array' }
    );

    const rows = XLSX.utils.sheet_to_json(
        book.Sheets[book.SheetNames[0]],
        { header: 1, defval: '' }
    );

    bank = rows.filter(r =>
        Number.isInteger(Number(r[0])) &&
        Number(r[0]) > 0 &&
        String(r[1]).trim() &&
        r.slice(2, 6).length === 4 &&
        r.slice(2, 6).every(v => String(v).trim()) &&
        [1, 2, 3, 4].includes(Number(r[7]))
    ).map(r => ({
        question: String(r[1]),
        choices: r.slice(2, 6).map((v, i) => ({
            text: String(v),
            correct: i === Number(r[7]) - 1
        }))
    }));

    if (!bank.length) {
        throw new Error(
            'No valid questions found. Check Excel columns A-H.'
        );
    }

    remaining = shuffle(bank);
}

// Create buttons
function button(text, action) {
    const b = document.createElement('button');

    b.type = 'button';
    b.textContent = text;
    b.addEventListener('click', action);

    return b;
}

// Countdown timer
function tick() {
    const seconds = Math.max(
        0,
        Math.ceil((deadline - Date.now()) / 1000)
    );

    counter.textContent = `TIMER: ${seconds} seconds`;

    if (active && seconds === 0) {
        finish('Time is up!');
    }
}

// Start the quiz
async function begin() {
    start.disabled = true;
    rules.textContent = 'Loading vocabulary...';

    try {
        if (!bank.length) {
            await loadQuestions();
        }
    } catch (e) {
        rules.textContent = e.message;
        start.disabled = false;
        return;
    }

    if (!remaining.length) {
        remaining = shuffle(bank);
    }

    round = remaining.slice(0, ROUND_SIZE);

    index = 0;
    score = 0;
    missed = [];
    active = true;

    scoreEl.textContent = '0';
    finalscore.textContent = '';
    saveQuiz.hidden = true;

    start.hidden = true;
    start.style.display = 'none';

    rules.textContent =
        `${bank.length} questions loaded | ` +
        `${remaining.length} remaining in this cycle`;

    deadline = Date.now() + TIME_LIMIT * 1000;

    clearInterval(timer);
    timer = setInterval(tick, 200);

    tick();
    showQuestion();
}

// Display current question
function showQuestion() {
    if (!active) return;

    if (index >= round.length) {
        finish('Round complete!');
        return;
    }

    answered = false;
    quiz.replaceChildren();

    const q = round[index];
    const heading = document.createElement('h2');

    heading.textContent =
        `Question ${index + 1}/${round.length}: ${q.question}`;

    quiz.append(heading);

    const list = document.createElement('ol');
    list.type = 'A';

    shuffle(q.choices).forEach(choice => {
        const li = document.createElement('li');

        li.append(
            button(choice.text, () => handleAnswer(choice))
        );

        list.append(li);
    });

    quiz.append(list);
}

// Check the selected answer
function handleAnswer(choice) {
    if (!active || answered) return;

    tick();

    if (!active) return;

    answered = true;

    const q = round[index];

    remaining.shift();

    quiz.querySelectorAll('button').forEach(b => {
        b.disabled = true;
    });

    const feedback = document.createElement('p');

    if (choice.correct) {
        score++;
        feedback.textContent = 'Correct! +1 point';
        feedback.style.color = 'green';
    } else {
        deadline -= PENALTY * 1000;

        const correct = q.choices.find(
            c => c.correct
        ).text;

        feedback.textContent =
            `Incorrect. -3 seconds. Correct answer: ${correct}`;

        feedback.style.color = 'red';

        missed.push(`${q.question} — ${correct}`);
    }

    scoreEl.textContent = score;

    quiz.append(feedback);

    index++;

    tick();

    if (!active) return;

    quiz.append(
        button(
            index === round.length
                ? 'FINISH'
                : 'NEXT QUESTION',
            showQuestion
        )
    );
}

// End quiz and display results
function finish(reason) {
    if (!active) return;

    active = false;

    clearInterval(timer);

    counter.textContent = 'TIMER: Done';

    quiz.replaceChildren();

    finalscore.textContent =
        `${reason} Score: ${score}/${round.length}. ` +
        `Answered: ${index}/${round.length}.`;

    // Review incorrect answers
    if (missed.length) {
        const title = document.createElement('h3');

        title.textContent = 'Review missed questions';

        quiz.append(title);

        const list = document.createElement('ul');

        missed.forEach(m => {
            const li = document.createElement('li');

            li.textContent = m;

            list.append(li);
        });

        quiz.append(list);
    }

    $('msg2').value = `${score}/${round.length}`;
    $('msg2').readOnly = true;

    saveQuiz.hidden = false;
    $('save').disabled = false;

    start.textContent = 'PLAY AGAIN';
    start.hidden = false;
    start.style.display = '';
    start.disabled = false;

    rules.textContent = remaining.length
        ? `${remaining.length} questions left in this cycle.`
        : 'All questions covered! Next round starts a new cycle.';
}

// Start button event
start.addEventListener('click', begin);

// Save score and initials
saveQuiz.querySelector('form').addEventListener(
    'submit',
    event => {
        event.preventDefault();

        const initials = $('msg').value.trim();

        if (!initials) {
            $('msg').focus();
            return;
        }

        try {
            const key = 'apGovQuizScores';

            const records = JSON.parse(
                localStorage.getItem(key) || '[]'
            );

            records.push({
                initials,
                score,
                total: round.length,
                date: new Date().toISOString()
            });

            localStorage.setItem(
                key,
                JSON.stringify(records)
            );

            $('save').disabled = true;

            finalscore.textContent +=
                ' Score saved on this device.';

        } catch (e) {
            finalscore.textContent +=
                ' Unable to save locally.';
        }
    }
);
