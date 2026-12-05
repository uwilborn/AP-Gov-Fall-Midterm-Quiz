let BANK = [];

const $ = id => document.getElementById(id);

let queue = [];
let i = 0;
let score = 0;
let missed = [];
let locked = false;

// Randomize questions and answer choices
function shuffle(a) {
    a = [...a];

    for (let j = a.length - 1; j > 0; j--) {
        let k = Math.floor(Math.random() * (j + 1));
        [a[j], a[k]] = [a[k], a[j]];
    }

    return a;
}

// Begin quiz
function begin(items) {
    queue = shuffle(items);
    i = 0;
    score = 0;
    missed = [];
    render();
}

// Select unit and number of questions
function start() {
    let a = BANK.filter(q =>
        $('unit').value === 'All' ||
        q.unit === $('unit').value
    );

    begin(
        shuffle(a).slice(
            0,
            $('count').value === 'All'
                ? a.length
                : Number($('count').value)
        )
    );
}

// Update score and progress
function stats() {
    let done = i + (locked ? 1 : 0);

    $('score').textContent =
        `Score: ${score}/${done} ` +
        `(${done ? Math.round(score / done * 100) : 0}%)` +
        ` • Question ${Math.min(i + 1, queue.length)} ` +
        `of ${queue.length}`;

    $('progress').max = queue.length || 1;
    $('progress').value = done;
}

// Display current question
function render() {
    locked = false;

    $('feedback').hidden = true;
    $('next').hidden = true;
    $('retry').hidden = true;
    $('options').replaceChildren();

    if (i >= queue.length) {
        $('topic').textContent = 'Session complete';

        $('question').textContent =
            `Final score: ${score} of ${queue.length}`;

        $('retry').hidden = !missed.length;

        stats();
        return;
    }

    let q = queue[i];

    $('topic').textContent =
        q.unit + ' • ' + q.topic;

    $('question').textContent = q.question;

    shuffle(q.options).forEach((a, j) => {
        let b = document.createElement('button');

        b.textContent = 'ABCD'[j] + '. ' + a;
        b.dataset.answer = a;

        b.onclick = () => answer(a, b);

        $('options').append(b);
    });

    stats();
}

// Check selected answer
function answer(a, b) {
    if (locked) return;

    locked = true;

    let q = queue[i];
    let ok = a === q.answer;

    if (ok) {
        score++;
    } else {
        missed.push(q);
    }

    // Highlight correct and incorrect answers
    for (let x of $('options').children) {
        x.disabled = true;

        if (x.dataset.answer === q.answer) {
            x.classList.add('correct');
        } else if (x === b) {
            x.classList.add('wrong');
        }
    }

    // Display educational feedback
    let f = $('feedback');

    f.replaceChildren();

    const feedbackItems = [
        ['Result', ok ? 'Correct!' : 'Incorrect'],
        ['Correct answer', q.answer],
        ['Explanation', q.explanation],
        [
            'Constitutional or supporting reference',
            q.reference
        ]
    ];

    for (let [label, value] of feedbackItems) {
        let p = document.createElement('p');
        let s = document.createElement('strong');

        s.textContent = label + ': ';

        p.append(
            s,
            document.createTextNode(value)
        );

        f.append(p);
    }

    f.hidden = false;
    $('next').hidden = false;

    stats();
}

// Button controls
$('start').onclick = start;

$('next').onclick = () => {
    i++;
    render();
};

$('retry').onclick = () => begin(missed);

// Load Excel spreadsheet
async function loadBank() {
    try {
        if (typeof XLSX === 'undefined') {
            throw Error(
                'Excel reader could not load.'
            );
        }

        const response = await fetch(
            './AP_Gov_Fall_Quiz_Updated.xlsx',
            { cache: 'no-store' }
        );

        if (!response.ok) {
            throw Error(
                'Spreadsheet not found: ' +
                response.status
            );
        }

        const wb = XLSX.read(
            await response.arrayBuffer(),
            { type: 'array' }
        );

        const rows = XLSX.utils.sheet_to_json(
            wb.Sheets[wb.SheetNames[0]],
            { defval: '' }
        );

        // Convert spreadsheet rows into questions
        BANK = rows.map(r => {
            const options = ['A', 'B', 'C', 'D']
                .map(k =>
                    String(r['Answer ' + k]).trim()
                );

            const letter = String(
                r['Correct Answer']
            ).trim().toUpperCase();

            return {
                id: r.ID,
                unit: String(r.Unit).trim(),
                topic: r.Topic,
                question: String(r.Question).trim(),
                options: options,
                answer: options[
                    'ABCD'.indexOf(letter)
                ],
                explanation: String(r.Explanation),
                reference: String(
                    r['Constitutional Reference']
                )
            };
        }).filter(q =>
            q.question &&
            q.answer &&
            q.options.every(Boolean)
        );

        if (!BANK.length) {
            throw Error('No valid questions found.');
        }

        $('bankStatus').textContent =
            BANK.length + ' questions • Units 1 & 2';

        $('start').disabled = false;

        start();

    } catch (e) {
        $('bankStatus').textContent = e.message;

        $('question').textContent =
            'Check the spreadsheet filename and ' +
            'internet connection, then reload.';
    }
}

// Automatically load questions
loadBank();
