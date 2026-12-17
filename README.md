# Kenbona Primary Marksheet Generator (PHP)

## Requirements
- PHP 8.1 or newer
- Composer
- PHP extensions required by Dompdf / PHPWord (typically `mbstring`, `xml`, `gd`, `zip`)

## Install
1. Extract this ZIP into a folder on your PHP server.
2. Open a terminal in that folder.
3. Run:

   composer install

4. Start the PHP development server:

   php -S localhost:8000

5. Open http://localhost:8000 in your browser.

## Use
- Enter student details and marks.
- Click **Download PDF** or **Download Word**.
- Word output is a `.docx` file that can be edited in Microsoft Word.

## Notes
- This is a starter implementation based on the supplied marksheet photograph.
- The subject/indicator rows and rubric text can be edited in `index.php`.
- The marks, totals, percentage and grade fields are entered manually; the script does not calculate or validate grading rules.
- For public hosting, use HTTPS, add authentication, and restrict access to student records.
