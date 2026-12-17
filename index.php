<?php
declare(strict_types=1);

/*
 * Kenbona Primary School marksheet generator
 * Install dependencies: composer install
 * Run locally: php -S localhost:8000
 */

require __DIR__ . '/vendor/autoload.php';

use PhpOffice\PhpWord\PhpWord;
use PhpOffice\PhpWord\IOFactory;
use PhpOffice\PhpWord\Shared\Html as WordHtml;
use Dompdf\Dompdf;
use Dompdf\Options;

function e(?string $value): string {
    return htmlspecialchars((string)$value, ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8');
}
function post(string $key, string $default = ''): string {
    return trim((string)($_POST[$key] ?? $default));
}
function arrPost(string $key, int $count): array {
    $value = $_POST[$key] ?? [];
    if (!is_array($value)) $value = [];
    $out = [];
    for ($i = 0; $i < $count; $i++) $out[] = trim((string)($value[$i] ?? ''));
    return $out;
}

function gradeForPercentage(float $percentage): string {
    if ($percentage >= 90) return 'A+';
    if ($percentage >= 80) return 'A';
    if ($percentage >= 70) return 'B+';
    if ($percentage >= 60) return 'B';
    if ($percentage >= 45) return 'C+';
    if ($percentage >= 25) return 'C';
    return 'D';
}

function displayNumber(float $number): string {
    return rtrim(rtrim(number_format($number, 2, '.', ''), '0'), '.');
}

$indicators = [
    'Participation',
    'Questioning and Experimentation',
    'Interpretation and Application',
    'Empathy and Co-operation',
    'Aesthetic and Creative Expression'
];
$subjects = [
    'BENGALI',
    'ENGLISH',
    'MATHEMATICS',
    'OUR ENVIRONMENT',
    'ART & WORK EDUCATION',
    'HEALTH & PHYSICAL EDUCATION'
];

if ($_SERVER['REQUEST_METHOD'] === 'POST' && isset($_POST['download_type'])) {
    $student = [
        'name' => post('student_name'),
        'medium' => post('medium'),
        'class' => post('class_name'),
        'roll' => post('roll_no'),
        'mother' => post('mother_name'),
        'father' => post('father_name'),
        'guardian' => post('guardian_name'),
        'student_id' => post('student_id'),
        'session' => post('session', date('Y')),
        'result' => post('result'),
        'grand_total' => post('grand_total'),
        'percentage' => post('percentage'),
        'overall_grade' => post('overall_grade'),
        'qualitative' => post('qualitative'),
        'comments' => post('comments')
    ];
    $formative = [];
    for ($i = 0; $i < 5; $i++) $formative[] = arrPost('formative_' . $i, 3);
    $summative = [];
    for ($i = 0; $i < 6; $i++) {
        $row = arrPost('summative_' . $i, 3);
        foreach ([20, 30, 50] as $j => $maxMark) {
            if ($row[$j] !== '') {
                $value = (float)$row[$j];
                $row[$j] = (string)max(0, min($maxMark, $value));
            }
        }
        $summative[] = $row;
    }

    $subjectResults = [];
    for ($i = 0; $i < 6; $i++) {
        $marks = array_map(static fn($v) => $v === '' ? 0.0 : (float)$v, $summative[$i]);
        $total = array_sum($marks);
        $percentage = ($total / 100) * 100;
        $subjectResults[$i] = [
            'total' => $total,
            'percentage' => $percentage,
            'grade' => gradeForPercentage($percentage),
        ];
    }

    // Equal 50:50 weighting: average the two subjects' results.
    $combinedTotal = ($subjectResults[4]['total'] + $subjectResults[5]['total']) / 2;
    $combinedPercentage = ($subjectResults[4]['percentage'] + $subjectResults[5]['percentage']) / 2;
    $combinedGrade = gradeForPercentage($combinedPercentage);

    $formativeRows = '';
    foreach ($indicators as $i => $label) {
        $formativeRows .= '<tr><td>' . e($label) . '</td>';
        foreach ($formative[$i] as $mark) $formativeRows .= '<td class="center">' . e($mark) . '</td>';
        $formativeRows .= '</tr>';
    }

    $summativeRows = '';
    foreach ($subjects as $i => $label) {
        $summativeRows .= '<tr><td>' . e($label) . '</td>';
        foreach ($summative[$i] as $mark) {
            $summativeRows .= '<td class="center">' . e($mark) . '</td>';
        }
        if ($i < 4) {
            $r = $subjectResults[$i];
            $summativeRows .= '<td class="center">' . e(displayNumber($r['total'])) . '</td>';
            $summativeRows .= '<td class="center">' . e(displayNumber($r['percentage'])) . '%</td>';
            $summativeRows .= '<td class="center">' . e($r['grade']) . '</td>';
        } elseif ($i === 4) {
            $summativeRows .= '<td class="center" rowspan="2">' . e(displayNumber($combinedTotal)) . '</td>';
            $summativeRows .= '<td class="center" rowspan="2">' . e(displayNumber($combinedPercentage)) . '%</td>';
            $summativeRows .= '<td class="center" rowspan="2">' . e($combinedGrade) . '</td>';
        }
        $summativeRows .= '</tr>';
    }

    $html = '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>
      @page { size: A4 landscape; margin: 9mm; }
      body { font-family: "DejaVu Sans", Arial, sans-serif; font-size: 8px; color:#111; }
      h1 { text-align:center; font-size:18px; margin:0 0 2px; }
      .school { text-align:center; margin:1px 0; }
      .report-title { text-align:center; font-size:12px; margin-top:5px; }
      .session { text-align:center; font-weight:bold; margin:3px 0 8px; }
      table { border-collapse:collapse; width:100%; }
      td, th { border:1px solid #222; padding:4px; vertical-align:middle; }
      th { background:#e8e8e8; font-weight:bold; text-align:center; }
      .plain td { border:0; padding:3px 5px; }
      .center { text-align:center; }
      .main { margin-top:5px; }
      .main td { padding:4px 3px; }
      .main th { padding:5px 2px; }
      .mark-input { width:100%; min-width:30px; border:0; text-align:center; font:inherit; padding:2px; }
      .calc { font-weight:bold; text-align:center; }
      .section-title { font-weight:bold; text-align:center; margin:3px 0; }
      .result { font-weight:bold; margin:8px 0; text-align:center; }
      .bottom td { height:85px; vertical-align:top; }
      .small { font-size:7px; }
      .sign { border:0; text-align:center; padding-top:15px; }
      .footer { font-size:7px; margin-top:6px; }
    </style></head><body>';

    $html .= '<h1>KENBONA PRY</h1>
      <div class="school">UDISE CODE : 19061516301</div>
      <div class="school">CIRCLE : PANDUA, DISTRICT : MALDAH</div>
      <div class="school">Contact : 9933701014</div>
      <div class="report-title">Continuous and Comprehensive Evaluation Progress Report Card</div>
      <div class="session">Academic Session - ' . e($student['session']) . '</div>';

    $html .= '<table class="plain"><tr>
      <td><b>Name of the Student:</b> ' . e($student['name']) . '</td>
      <td><b>Medium:</b> ' . e($student['medium']) . '</td>
      <td><b>Class:</b> ' . e($student['class']) . '</td>
      <td><b>Roll No.:</b> ' . e($student['roll']) . '</td>
      <td><b>Mother\'s Name:</b> ' . e($student['mother']) . '</td>
      <td><b>Father\'s Name:</b> ' . e($student['father']) . '</td>
      <td><b>Guardian\'s Name:</b> ' . e($student['guardian']) . '</td>
      <td><b>Student ID:</b> ' . e($student['student_id']) . '</td>
      </tr></table>';

    $html .= '<table class="main"><tr>
      <td width="39%" style="border:0; vertical-align:top">
        <div class="section-title">FORMATIVE EVALUATION</div>
        <table><tr><th>Name of the indicators</th><th>I<br/>(20)</th><th>II<br/>(20)</th><th>III<br/>(20)</th></tr>'
        . $formativeRows . '</table>
      </td>
      <td width="61%" style="border:0; vertical-align:top">
        <div class="section-title">SUMMATIVE EVALUATION</div>
        <table><tr><th>Subject</th><th>I<br/>(20)</th><th>II<br/>(30)</th><th>III<br/>(50)</th><th>Total<br/>(100)</th><th>Percentage<br/>(%)</th><th>Grade</th></tr>'
        . $summativeRows . '</table>
      </td></tr></table>';

    $html .= '<div class="result">RESULT: ' . e($student['result']) .
      ' &nbsp;&nbsp; GRAND TOTAL: ' . e($student['grand_total']) .
      ' &nbsp;&nbsp; PERCENTAGE: ' . e($student['percentage']) .
      ' &nbsp;&nbsp; OVERALL GRADE: ' . e($student['overall_grade']) . '</div>';

    $html .= '<table class="bottom"><tr>
      <td width="31%"><b>QUALITATIVE STATEMENT ABOUT ANY EXCEPTIONAL ABILITY OF THE STUDENT</b><br>(Observation and comment)<br><br>' .
      nl2br(e($student['qualitative'])) . '<br><br><b>CLASS TEACHER\'S / SUBJECT TEACHER\'S / GUARDIAN\'S COMMENTS</b><br>' .
      nl2br(e($student['comments'])) . '</td>
      <td width="34%" class="small"><b>RUBRIC INDICATOR NO. 1 : PARTICIPATION</b><br>
      a) Actively participates and has leadership quality.<br>b) Actively participates and exchanges views.<br>
      c) Participates but does not show interest in exchanging views.<br>d) Shows little interest in participation.<br><br>
      <b>INDICATOR NO. 2 : QUESTIONING AND EXPERIMENTATION</b><br>
      a) Can ask learning-related questions and is interested in experimentation.<br>
      b) Can ask learning-related questions, but is not interested in experimentation.<br>
      c) Asks few learning-related questions and is interested in experimentation.<br>
      d) Asks very few learning-related questions and is least interested in experimentation.</td>
      <td width="35%" class="small"><b>INDICATOR NO. 3 : INTERPRETATION AND APPLICATION</b><br>
      a) Able to interpret, give example, and apply.<br>b) Able to interpret, give example, but unable to apply.<br>
      c) Able to partially interpret, but unable to apply.<br>d) Only remembers.<br><br>
      <b>INDICATOR NO. 4 : EMPATHY AND CO-OPERATION</b><br>
      a) Actively empathetic to both known and unknown people.<br>
      b) Actively empathetic to known people, but for unknown people, only sympathetic.<br>
      c) Empathetic to known people.<br>d) Shows little empathy.<br><br>
      <b>INDICATOR NO. 5 : AESTHETIC AND CREATIVE EXPRESSION</b><br>
      a) Aesthetic and creative, both inside and outside the classroom.<br>
      b) Aesthetic and creative, only inside the classroom.<br>
      c) Interested in creative activities.<br>d) Least interested in creative activities.</td>
      </tr></table>';

    $html .= '<p class="small"><b>Grading scale for formative evaluation:</b> A = 75–100% &nbsp; B = 50–74% &nbsp; C = 25–49% &nbsp; D = 0–24% &nbsp;&nbsp; | &nbsp;&nbsp;
      <b>Grading scale for summative evaluation:</b> A+ = 90–100% &nbsp; A = 80–89% &nbsp; B+ = 70–79% &nbsp; B = 60–69% &nbsp; C+ = 45–59% &nbsp; C = 25–44%</p>';
    $html .= '<table class="plain"><tr><td class="sign">____________________________<br>Guardian\'s Signature</td>
      <td class="sign">____________________________<br>Class Teacher\'s Signature</td></tr></table>';
    $html .= '<div class="footer">Generated from \'Banglarshiksha\' — an initiative of School Education Department, Govt. of West Bengal</div>';
    $html .= <<<'HTML'
<script>
(function () {
  const limits = [20, 30, 50];
  const gradeFor = p => p >= 90 ? "A+" : p >= 80 ? "A" : p >= 70 ? "B+" :
    p >= 60 ? "B" : p >= 45 ? "C+" : p >= 25 ? "C" : "D";
  const fmt = n => Number(n.toFixed(2)).toString();
  function calculate() {
    const results = [];
    for (let i = 0; i < 6; i++) {
      const row = document.querySelector('tr[data-subject="' + i + '"]');
      if (!row) continue;
      const inputs = row.querySelectorAll('.summative-mark');
      let total = 0;
      inputs.forEach((input, j) => {
        let value = input.value === '' ? 0 : Number(input.value);
        if (!Number.isFinite(value)) value = 0;
        value = Math.max(0, Math.min(limits[j], value));
        total += value;
      });
      const percentage = total;
      results.push({total, percentage});
      if (i < 4) {
        document.getElementById('total-' + i).textContent = fmt(total);
        document.getElementById('percentage-' + i).textContent = fmt(percentage) + '%';
        document.getElementById('grade-' + i).textContent = gradeFor(percentage);
      }
    }
    if (results.length === 6) {
      const combinedTotal = (results[4].total + results[5].total) / 2;
      const combinedPercentage = (results[4].percentage + results[5].percentage) / 2;
      document.getElementById('combined-total').textContent = fmt(combinedTotal);
      document.getElementById('combined-percentage').textContent = fmt(combinedPercentage) + '%';
      document.getElementById('combined-grade').textContent = gradeFor(combinedPercentage);
    }
  }
  document.querySelectorAll('.summative-mark').forEach(input => {
    input.addEventListener('input', calculate);
    input.addEventListener('change', calculate);
  });
  calculate();
})();
</script>

</body></html>
HTML;


    $type = $_POST['download_type'];
    if ($type === 'pdf') {
        $options = new Options();
        $options->set('isRemoteEnabled', false);
        $options->set('defaultFont', 'DejaVu Sans');
        $pdf = new Dompdf($options);
        $pdf->loadHtml($html, 'UTF-8');
        $pdf->setPaper('A4', 'landscape');
        $pdf->render();
        header('Content-Type: application/pdf');
        header('Content-Disposition: attachment; filename="Kenbona_Marksheet.pdf"');
        echo $pdf->output();
        exit;
    }

    if ($type === 'word') {
        $word = new PhpWord();
        $word->setDefaultFontName('Times New Roman');
        $word->setDefaultFontSize(8);
        $section = $word->addSection([
            'orientation' => 'landscape',
            'pageSizeW' => 16838,
            'pageSizeH' => 11906,
            'marginTop' => 500,
            'marginBottom' => 500,
            'marginLeft' => 500,
            'marginRight' => 500
        ]);
        // PHPWord uses XML parsing; self-close HTML void elements first.
        $wordHtml = preg_replace(
            '~<(br|meta|hr|img|input)(\\b[^>]*?)(?<!/)\\s*>~i',
            '<$1$2 />',
            $html
        );
        WordHtml::addHtml($section, $wordHtml, true, false);
        header('Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        header('Content-Disposition: attachment; filename="Kenbona_Marksheet.docx"');
        header('Cache-Control: max-age=0');
        $writer = IOFactory::createWriter($word, 'Word2007');
        $writer->save('php://output');
        exit;
    }
    http_response_code(400);
    exit('Unknown download format.');
}
?>
<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Kenbona Primary Marksheet Entry</title>
<style>
*{box-sizing:border-box}body{font-family:Arial,sans-serif;background:#f4f5f7;margin:0;padding:24px;color:#222}
.wrap{max-width:1100px;margin:auto;background:#fff;padding:24px;border-radius:10px;box-shadow:0 2px 14px #0001}
h1{text-align:center;margin:0 0 4px;font-family:Georgia,serif} .sub{text-align:center;color:#555;margin:3px}
h2{font-size:18px;border-bottom:1px solid #ddd;padding-bottom:7px;margin-top:24px}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px}
label{display:block;font-weight:600;font-size:13px;margin-bottom:5px}
input,textarea{width:100%;padding:9px;border:1px solid #bbb;border-radius:5px;font:14px Arial}
textarea{min-height:72px;resize:vertical}
table{width:100%;border-collapse:collapse;margin:8px 0 18px}
th,td{border:1px solid #bbb;padding:7px;text-align:center;font-size:13px}
th{background:#eee}td:first-child{text-align:left}
td input{min-width:55px;text-align:center;padding:6px}
.actions{display:flex;gap:12px;flex-wrap:wrap;margin-top:22px}
button{border:0;border-radius:6px;padding:12px 20px;color:white;font-weight:bold;cursor:pointer;font-size:14px}
.pdf{background:#b42318}.word{background:#1769aa}
.note{font-size:13px;color:#555;margin-top:12px}
@media(max-width:650px){body{padding:8px}.wrap{padding:12px;overflow-x:auto}.grid{grid-template-columns:1fr 1fr}}
</style>
</head>
<body>
<div class="wrap">
  <h1>KENBONA PRY</h1>
  <p class="sub">UDISE CODE : 19061516301 | CIRCLE : PANDUA, DISTRICT : MALDAH</p>
  <p class="sub">Continuous and Comprehensive Evaluation Progress Report Card</p>
  <form method="post">
    <h2>Student Details</h2>
    <div class="grid">
      <div><label>Student Name</label><input name="student_name"></div>
      <div><label>Medium</label><input name="medium" value="BENGALI"></div>
      <div><label>Class</label><input name="class_name" value="V (A)"></div>
      <div><label>Roll Number</label><input name="roll_no"></div>
      <div><label>Mother's Name</label><input name="mother_name"></div>
      <div><label>Father's Name</label><input name="father_name"></div>
      <div><label>Guardian's Name</label><input name="guardian_name"></div>
      <div><label>Student ID</label><input name="student_id"></div>
      <div><label>Academic Session</label><input name="session" value="<?= date('Y') ?>"></div>
    </div>

    <h2>Formative Evaluation</h2>
    <table><thead><tr><th>Indicators</th><th>I (20)</th><th>II (20)</th><th>III (20)</th></tr></thead><tbody>
    <?php foreach ($indicators as $i => $label): ?>
      <tr><td><?= e($label) ?></td>
      <?php for ($j=0; $j<3; $j++): ?><td><input name="formative_<?= $i ?>[]" aria-label="<?= e($label) ?> term <?= $j+1 ?>"></td><?php endfor; ?>
      </tr>
    <?php endforeach; ?>
    </tbody></table>

    <h2>Summative Evaluation</h2>
    <p class="note">Enter formative marks manually (each term out of 20); formative marks are not calculated. For summative evaluation, enter marks in the three assessment columns (20, 30 and 50). Subject totals, percentages, grades and the overall summary are calculated automatically. The four core subjects plus the 50:50 combined ART &amp; WORK EDUCATION / HEALTH &amp; PHYSICAL EDUCATION result make five equally weighted subjects.</p>
    <table id="summativeTable"><thead><tr><th>Subject</th><th>I (20)</th><th>II (30)</th><th>III (50)</th><th>Total (100)</th><th>Percentage (%)</th><th>Grade</th></tr></thead><tbody>
    <?php foreach ($subjects as $i => $label): ?>
      <tr data-subject="<?= $i ?>">
        <td><?= e($label) ?></td>
        <?php foreach ([20, 30, 50] as $j => $maxMark): ?>
          <td><input class="mark-input summative-mark" type="number" min="0" max="<?= $maxMark ?>" step="0.01" name="summative_<?= $i ?>[]" aria-label="<?= e($label) ?> assessment <?= $j+1 ?>"></td>
        <?php endforeach; ?>
        <?php if ($i < 4): ?>
          <td class="calc" id="total-<?= $i ?>">0</td>
          <td class="calc" id="percentage-<?= $i ?>">0%</td>
          <td class="calc" id="grade-<?= $i ?>">D</td>
        <?php elseif ($i === 4): ?>
          <td class="calc" id="combined-total" rowspan="2">0</td>
          <td class="calc" id="combined-percentage" rowspan="2">0%</td>
          <td class="calc" id="combined-grade" rowspan="2">D</td>
        <?php endif; ?>
      </tr>
    <?php endforeach; ?>
    </tbody></table>

    <h2>Result Summary</h2>
    <div class="grid">
      <div><label>Result</label><input name="result" placeholder="Promoted" value="Promoted"></div>
      <div><label>Grand Total (out of 500)</label><input id="grand_total" name="grand_total" readonly></div>
      <div><label>Percentage</label><input id="overall_percentage" name="percentage" readonly></div>
      <div><label>Overall Grade</label><input id="overall_grade" name="overall_grade" readonly></div>
    </div>

    <h2>Comments</h2>
    <div class="grid">
      <div><label>Qualitative Statement / Observation</label><textarea name="qualitative"></textarea></div>
      <div><label>Teacher / Guardian Comments</label><textarea name="comments"></textarea></div>
    </div>

    <div class="actions">
      <button class="pdf" type="submit" name="download_type" value="pdf">Download PDF</button>
      <button class="word" type="submit" name="download_type" value="word">Download Word</button>
    </div>
    <p class="note">Enter the marks and student details, then choose a download format. The generated files use the Kenbona Primary report-card layout. Check the final print preview before issuing.</p>
  </form>
</div>
<script>
(function () {
  const limits = [20, 30, 50];
  const gradeFor = p => p >= 90 ? "A+" : p >= 80 ? "A" : p >= 70 ? "B+" : p >= 60 ? "B" : p >= 45 ? "C+" : p >= 25 ? "C" : "D";
  const fmt = n => Number(n.toFixed(2)).toString();
  function calculate() {
    const results = [];
    for (let i = 0; i < 6; i++) {
      const row = document.querySelector('tr[data-subject="' + i + '"]');
      const inputs = row.querySelectorAll('.summative-mark');
      let total = 0;
      inputs.forEach((input, j) => {
        let value = input.value === '' ? 0 : Number(input.value);
        if (!Number.isFinite(value)) value = 0;
        value = Math.max(0, Math.min(limits[j], value));
        total += value;
      });
      results.push({total, percentage: total});
      if (i < 4) {
        document.getElementById('total-' + i).textContent = fmt(total);
        document.getElementById('percentage-' + i).textContent = fmt(total) + '%';
        document.getElementById('grade-' + i).textContent = gradeFor(total);
      }
    }
    const combinedTotal = (results[4].total + results[5].total) / 2;
    document.getElementById('combined-total').textContent = fmt(combinedTotal);
    document.getElementById('combined-percentage').textContent = fmt(combinedTotal) + '%';
    document.getElementById('combined-grade').textContent = gradeFor(combinedTotal);

    // Four individual subjects plus the 50:50 combined subject count as five subjects.
    const grandTotal = results.slice(0, 4).reduce((sum, item) => sum + item.total, 0) + combinedTotal;
    const overallPercentage = grandTotal / 5;
    document.getElementById('grand_total').value = fmt(grandTotal);
    document.getElementById('overall_percentage').value = fmt(overallPercentage) + '%';
    document.getElementById('overall_grade').value = gradeFor(overallPercentage);
  }
  document.querySelectorAll('.summative-mark').forEach(input => input.addEventListener('input', calculate));
  calculate();
})();
</script>
</body>
</html>
