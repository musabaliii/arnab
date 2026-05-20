<?php
/**
 * Chem Exam Generator for Iraqi-style Chemistry exams
 * - Accepts raw chemistry equations / topic keywords / pasted sample text
 * - Optionally calls OpenAI API (if API key is configured) to generate exam-style content
 * - Converts the result into a DOCX file using raw OOXML (no external library required)
 *
 * Requirements:
 * - PHP 7.4+ recommended
 * - ext-zip enabled
 * - Optional: OpenAI API key in OPENAI_API_KEY environment variable
 */

declare(strict_types=1);

// ----------------------------
// Config
// ----------------------------
$DEFAULT_FILE_NAME = 'امتحان_كيمياء_وزاري';
$DEFAULT_MODEL = 'gpt-4.1-mini';
$OPENAI_API_KEY = getenv('OPENAI_API_KEY') ?: '';
$OPENAI_API_URL = 'https://api.openai.com/v1/responses';

// ----------------------------
// Helpers
// ----------------------------
function h(string $s): string {
    return htmlspecialchars($s, ENT_QUOTES | ENT_SUBSTITUTE, 'UTF-8');
}

function safe_filename(string $name, string $fallback = 'document'): string {
    $name = trim($name);
    if ($name === '') {
        return $fallback;
    }
    $name = preg_replace('/[\\\/\:\*\?"\<\>\|]+/u', '_', $name);
    $name = preg_replace('/\s+/u', '_', $name);
    $name = trim($name, '._- ');
    return $name !== '' ? $name : $fallback;
}

function normalize_newlines(string $text): string {
    $text = str_replace(["\r\n", "\r"], "\n", $text);
    $text = preg_replace("/\n{3,}/", "\n\n", $text);
    return trim($text);
}

function split_blocks(string $text): array {
    $text = normalize_newlines($text);
    if ($text === '') return [];
    return preg_split("/\n\s*\n/", $text) ?: [];
}

function is_table_block(string $block): bool {
    $lines = preg_split("/\n/", trim($block)) ?: [];
    if (count($lines) < 2) return false;
    foreach ($lines as $line) {
        if (strpos($line, '|') === false) return false;
    }
    return true;
}

function has_chemistry_equation(string $line): bool {
    $line = trim($line);
    if ($line === '') return false;
    // Heuristic: contains reaction arrow and at least one letter/number mix.
    return (bool) preg_match('/(->|→|⇌|=)/u', $line) && (bool) preg_match('/[A-Za-z]/', $line);
}

function escape_xml(string $text): string {
    return htmlspecialchars($text, ENT_NOQUOTES | ENT_SUBSTITUTE, 'UTF-8');
}

function xml_run(string $text, bool $bold = false, string $font = 'Arial', int $size = 24, bool $rtl = true, bool $center = false, bool $italic = false): string {
    $rPr = '<w:rPr>';
    if ($bold) $rPr .= '<w:b/><w:bCs/>';
    if ($italic) $rPr .= '<w:i/><w:iCs/>';
    $rPr .= '<w:rFonts w:ascii="' . h($font) . '" w:hAnsi="' . h($font) . '" w:cs="' . h($font) . '"/>';
    $rPr .= '<w:sz w:val="' . $size . '"/><w:szCs w:val="' . $size . '"/>';
    if ($rtl) $rPr .= '<w:rtl w:val="1"/><w:cs w:val="1"/><w:lang w:val="ar-IQ" w:bidi="ar-IQ"/>';
    $rPr .= '</w:rPr>';
    return '<w:r>' . $rPr . '<w:t xml:space="preserve">' . escape_xml($text) . '</w:t></w:r>';
}

function paragraph_xml(string $text, array $opts = []): string {
    $align = $opts['align'] ?? 'both';
    $rtl = $opts['rtl'] ?? true;
    $font = $opts['font'] ?? 'Arial';
    $size = $opts['size'] ?? 24;
    $bold = $opts['bold'] ?? false;
    $italic = $opts['italic'] ?? false;
    $spacingBefore = $opts['spacingBefore'] ?? 0;
    $spacingAfter = $opts['spacingAfter'] ?? 120;

    $pPr = '<w:pPr><w:jc w:val="' . h($align) . '"/>';
    if ($rtl) $pPr .= '<w:bidi w:val="1"/>';
    $pPr .= '<w:spacing w:before="' . intval($spacingBefore) . '" w:after="' . intval($spacingAfter) . '" w:line="360" w:lineRule="auto"/></w:pPr>';

    // Support **bold** inside normal paragraphs.
    $runs = '';
    $parts = preg_split('/(\*\*.*?\*\*)/u', $text, -1, PREG_SPLIT_DELIM_CAPTURE | PREG_SPLIT_NO_EMPTY) ?: [];
    if (empty($parts)) {
        $runs = xml_run($text, $bold, $font, $size, $rtl, $align === 'center', $italic);
    } else {
        foreach ($parts as $part) {
            if (preg_match('/^\*\*(.*)\*\*$/us', $part, $m)) {
                $runs .= xml_run($m[1], true, $font, $size, $rtl, $align === 'center', $italic);
            } else {
                $runs .= xml_run($part, $bold, $font, $size, $rtl, $align === 'center', $italic);
            }
        }
    }

    return '<w:p>' . $pPr . $runs . '</w:p>';
}

function table_xml(array $rows, array $opts = []): string {
    $borderColor = $opts['borderColor'] ?? '000000';
    $headerFill = $opts['headerFill'] ?? 'D9EAF7';
    $cellFill = $opts['cellFill'] ?? 'FFFFFF';
    $widthPct = intval($opts['widthPct'] ?? 100);
    $rtl = $opts['rtl'] ?? true;
    $headerBold = $opts['headerBold'] ?? true;
    $font = $opts['font'] ?? 'Arial';
    $size = $opts['size'] ?? 22;

    $tblW = max(50, min(100, $widthPct)) * 50;
    $xml = '<w:tbl><w:tblPr><w:tblW w:w="' . $tblW . '" w:type="pct"/><w:jc w:val="center"/>';
    if ($rtl) $xml .= '<w:bidiVisual w:val="1"/>';
    $xml .= '<w:tblBorders>';
    foreach (['top','left','bottom','right','insideH','insideV'] as $side) {
        $xml .= '<w:' . $side . ' w:val="single" w:sz="4" w:space="0" w:color="' . h($borderColor) . '"/>';
    }
    $xml .= '</w:tblBorders></w:tblPr>';

    foreach ($rows as $rowIndex => $row) {
        $xml .= '<w:tr>';
        foreach ($row as $cellIndex => $cell) {
            $fill = $rowIndex === 0 ? $headerFill : $cellFill;
            $cell = trim($cell);
            $xml .= '<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="' . h($fill) . '"/><w:vAlign w:val="center"/></w:tcPr>';
            $cellRuns = '';
            $parts = preg_split('/(\*\*.*?\*\*)/u', $cell, -1, PREG_SPLIT_DELIM_CAPTURE | PREG_SPLIT_NO_EMPTY) ?: [];
            foreach ($parts as $part) {
                if (preg_match('/^\*\*(.*)\*\*$/us', $part, $m)) {
                    $cellRuns .= xml_run($m[1], true, $font, $size, $rtl, true);
                } else {
                    $cellRuns .= xml_run($part, $rowIndex === 0 && $headerBold, $font, $size, $rtl, true);
                }
            }
            $xml .= '<w:p><w:pPr><w:jc w:val="center"/>' . ($rtl ? '<w:bidi w:val="1"/>' : '') . '</w:pPr>' . $cellRuns . '</w:p></w:tc>';
        }
        $xml .= '</w:tr>';
    }

    $xml .= '</w:tbl>';
    return $xml;
}

function parse_table_block(string $block): array {
    $rows = [];
    $lines = preg_split("/\n/", trim($block)) ?: [];
    foreach ($lines as $line) {
        if (trim($line) === '') continue;
        $cols = array_map('trim', explode('|', $line));
        $rows[] = $cols;
    }
    return $rows;
}

function question_numberize(string $text): string {
    $lines = preg_split("/\n/", normalize_newlines($text)) ?: [];
    $out = [];
    $q = 1;
    foreach ($lines as $line) {
        $trim = trim($line);
        if ($trim === '') { $out[] = ''; continue; }
        if (preg_match('/^(س|س\s*\d+|Q\d+|Question\s*\d+|\d+\s*\)|\d+\s*\.)/u', $trim)) {
            $out[] = $line;
        } elseif (preg_match('/^\[QUESTION\]/u', $trim)) {
            $out[] = 'س' . $q . ' :';
            $q++;
        } else {
            $out[] = $line;
        }
    }
    return implode("\n", $out);
}

function detect_input_mode(string $input): string {
    $input = trim($input);
    if ($input === '') return 'empty';
    if (preg_match('/(->|→|⇌|=)/u', $input) && preg_match('/[A-Za-z]/', $input)) return 'equation';
    if (preg_match('/(كيمياء|chemical|تحليل|اتزان|pH|Kc|ΔH|أكسدة|اختزال)/u', $input)) return 'topic';
    if (preg_match('/\|/u', $input) && preg_match('/\n/u', $input)) return 'formatted';
    return 'text';
}

function generate_exam_fallback(string $input): string {
    $input = normalize_newlines($input);
    $mode = detect_input_mode($input);

    $equations = [];
    foreach (preg_split('/\n+/', $input) ?: [] as $line) {
        $line = trim($line);
        if ($line !== '' && has_chemistry_equation($line)) {
            $equations[] = $line;
        }
    }

    $primary = $equations[0] ?? $input;
    $hasKc = stripos($input, 'Kc') !== false || stripos($input, 'Keq') !== false;
    $hasPH = stripos($input, 'pH') !== false || stripos($input, 'PH') !== false;
    $hasRedox = stripos($input, 'أكسدة') !== false || stripos($input, 'اختزال') !== false;
    $hasThermo = stripos($input, 'ΔH') !== false || stripos($input, 'حراري') !== false || stripos($input, 'thermo') !== false;
    $hasElectrolysis = stripos($input, 'تحليل كهربائي') !== false || stripos($input, 'electrolysis') !== false;

    $topicHint = trim($input);
    if ($topicHint === '') $topicHint = 'المعادلة الكيميائية المعطاة';

    $text = '';
    $text .= 'اللجنة الدائمة للامتحانات العامة' . "\n\n";
    $text .= 'جمهورية العراق - وزارة التربية' . "\n\n";
    $text .= 'الدراسة : الإعدادية / العلمي' . "\n";
    $text .= 'المادة : الكيمياء' . "\n";
    $text .= 'الوقت : ثلاث ساعات' . "\n";
    $text .= 'الدرجة : 100' . "\n\n";
    $text .= 'ملاحظة: أجب عن **خمسة** أسئلة فقط من أصل **ستة** أسئلة.' . "\n\n";

    $text .= 'س1 : للتفاعل التالي :' . "\n";
    $text .= $primary . "\n";
    $text .= 'أ- سمِّ نوع التفاعل مع التعليل.' . "\n";
    $text .= 'ب- إذا كانت قيم إنثالبيات التكوين القياسية متاحة، فاحسب **ΔH°r** للتفاعل.' . "\n";
    $text .= 'ج- اذكر الظروف القياسية اللازمة لاحتساب **ΔG°r**.' . "\n\n";

    $text .= 'س2 : أجب عن الفقرات الآتية :' . "\n";
    $text .= 'أ- اشرح العلاقة بين ثابت الاتزان والتركيز عند ثبوت درجة الحرارة.' . "\n";
    $text .= 'ب- إذا كان هذا التفاعل من النوع القابل للاتزان، فبيّن معنى **Kc** و **Keq**.' . "\n";
    if ($hasKc) {
        $text .= 'ج- اكتب صيغة ثابت الاتزان للتفاعل السابق بعد موازنة المعادلة.' . "\n";
    } else {
        $text .= 'ج- متى يُعدّ النظام في حالة اتزان كيميائي؟' . "\n";
    }
    $text .= "\n";

    $text .= 'س3 : علل ما يأتي :' . "\n";
    $text .= 'أ- ازدياد سرعة التفاعل عند رفع درجة الحرارة.' . "\n";
    $text .= 'ب- استعمال العامل المساعد في بعض التفاعلات الصناعية.' . "\n";
    if ($hasThermo) {
        $text .= 'ج- لماذا تكون بعض التفاعلات ماصة وأخرى طاردة للحرارة؟' . "\n";
    } elseif ($hasPH) {
        $text .= 'ج- لماذا تتغير قيمة **pH** مع التخفيف في بعض المحاليل؟' . "\n";
    } else {
        $text .= 'ج- لماذا يزداد ثابت الاتزان الظاهري أو ينقص بحسب شروط التجربة؟' . "\n";
    }
    $text .= "\n";

    $text .= 'س4 : أجب عن الفقرات الآتية :' . "\n";
    if ($hasPH) {
        $text .= 'أ- احسب قيمة **pH** لمحلول ملح خلات الصوديوم إذا كان تركيزه معلومًا وثابت التفكك للحامض يساوي **1.8 × 10^-5**.' . "\n";
        $text .= 'ب- قارن بين الملح المتعادل والملح القاعدي من حيث التأثير في **pH**.' . "\n";
    } elseif ($hasElectrolysis) {
        $text .= 'أ- اشرح مبدأ التحليل الكهربائي للمحاليل والأملاح المنصهرة.' . "\n";
        $text .= 'ب- ما نواتج التحليل المائي في الظروف القياسية؟' . "\n";
    } elseif ($hasRedox) {
        $text .= 'أ- عرّف العامل المؤكسد والعامل المختزل.' . "\n";
        $text .= 'ب- حدّد عدد التأكسد للعناصر في المركب المعطى.' . "\n";
    } else {
        $text .= 'أ- عرّف العامل المساعد واذكر أهميته.' . "\n";
        $text .= 'ب- ما المقصود بالمحلول المنظم؟' . "\n";
    }
    $text .= 'ج- اذكر قانونًا أو علاقةً رياضيةً مرتبطةً بالموضوع.' . "\n\n";

    $text .= 'س5 : المسائل الحسابية التالية :' . "\n";
    $text .= 'أ- احسب عدد المولات من كمية كتلتها **n g** إذا كانت الكتلة المولية **M g/mol**.' . "\n";
    $text .= 'ب- إذا خضع التفاعل السابق لحساب حراري، أوجد التغير في الإنثالبي القياسي.' . "\n";
    $text .= 'ج- إذا لزم الأمر، احسب ثابت الاتزان أو تركيز مادة عند الاتزان.' . "\n";
    $text .= "\n";

    $text .= 'س6 : أجب عن واحد فقط مما يأتي :' . "\n";
    $text .= 'أ- اشرح بإيجاز أثر درجة الحرارة والضغط والمحفز في الاتزان الكيميائي.' . "\n";
    $text .= 'ب- بين الفرق بين المحلول المنظم والملح المتحلل مائيًا.' . "\n";
    $text .= 'ج- اكتب معادلة أو معادلتين إضافيتين مشتقتين من التفاعل الأصلي مع توضيح استعمالهما.' . "\n";

    return $text;
}

function call_openai_for_exam(string $input, string $model, string $apiKey, string $apiUrl): string {
    if ($apiKey === '') {
        return '';
    }

    $system = <<<SYS
أنت خبير في إعداد أسئلة الكيمياء الوزارية العراقية للمرحلة الإعدادية / العلمي.

المطلوب: تحويل النص أو المعادلة الكيميائية إلى امتحان وزاري كامل بنفس الأسلوب الرسمي العراقي.

قواعد الإخراج الإلزامية:
- اكتب النص العربي فقط.
- اكتب الفقرات كفقرات عادية.
- استخدم ** ** لتغميق الكلمات المهمة فقط.
- عند إنشاء جداول استخدم العلامة | فقط بين الأعمدة.
- اترك سطرًا فارغًا بين كل فقرة وأخرى.
- أنشئ ستة أسئلة مرقمة: س1 إلى س6.
- اجعل الأسئلة طويلة ومركبة وبنمط وزاري.
- أدرج أسئلة عن: الاتزان، pH، الحرارية، الأكسدة والاختزال، التحليل الكهربائي، الحسابات الكيميائية بحسب ما يناسب النص.
- إذا كانت المعادلة هي المعطى الوحيد، فحوّلها إلى موضوع امتحان كامل.
- لا تستخدم Markdown، ولا نقاطًا، ولا عناوين تفسيرية خارج شكل الامتحان.
SYS;

    $user = <<<USR
أنتج امتحانًا وزاريًا كاملاً اعتمادًا على المدخل التالي:

{$input}
USR;

    $payload = [
        'model' => $model,
        'input' => [
            [
                'role' => 'system',
                'content' => [
                    ['type' => 'text', 'text' => $system],
                ],
            ],
            [
                'role' => 'user',
                'content' => [
                    ['type' => 'text', 'text' => $user],
                ],
            ],
        ],
        'temperature' => 0.4,
        'max_output_tokens' => 2500,
    ];

    $ch = curl_init($apiUrl);
    curl_setopt_array($ch, [
        CURLOPT_POST => true,
        CURLOPT_HTTPHEADER => [
            'Content-Type: application/json',
            'Authorization: Bearer ' . $apiKey,
        ],
        CURLOPT_POSTFIELDS => json_encode($payload, JSON_UNESCAPED_UNICODE),
        CURLOPT_RETURNTRANSFER => true,
        CURLOPT_TIMEOUT => 90,
    ]);

    $resp = curl_exec($ch);
    $err = curl_error($ch);
    $http = (int) curl_getinfo($ch, CURLINFO_HTTP_CODE);
    curl_close($ch);

    if ($resp === false || $err) {
        return '';
    }

    $json = json_decode($resp, true);
    if (!is_array($json)) {
        return '';
    }

    // Responses API shape can vary. Extract text defensively.
    $text = '';
    if (isset($json['output']) && is_array($json['output'])) {
        foreach ($json['output'] as $item) {
            if (!is_array($item) || !isset($item['content']) || !is_array($item['content'])) continue;
            foreach ($item['content'] as $content) {
                if (is_array($content) && ($content['type'] ?? '') === 'output_text' && isset($content['text'])) {
                    $text .= $content['text'] . "\n";
                }
            }
        }
    }
    $text = trim($text);
    if ($text === '' && isset($json['output_text'])) {
        $text = trim((string)$json['output_text']);
    }
    return $text;
}

function build_docx(array $segments, array $opts = []): string {
    $isRTL = $opts['rtl'] ?? true;
    $orientation = $opts['orientation'] ?? 'portrait';
    $borderColor = preg_replace('/[^0-9A-Fa-f]/', '', $opts['borderColor'] ?? '000000');
    $headerFill = preg_replace('/[^0-9A-Fa-f]/', '', $opts['headerFill'] ?? 'EAF2F8');
    $cellFill = preg_replace('/[^0-9A-Fa-f]/', '', $opts['cellFill'] ?? 'FFFFFF');
    $tableWidthPct = intval($opts['tableWidthPct'] ?? 100);
    $font = $opts['font'] ?? 'Arial';
    $size = intval($opts['size'] ?? 24);
    $titleSize = intval($opts['titleSize'] ?? 28);

    $pBidi = $isRTL ? '<w:bidi w:val="1"/>' : '';
    $tblBidi = $isRTL ? '<w:bidiVisual w:val="1"/>' : '';

    $xml = '';

    // Exam header block always first to mimic the official paper.
    $headerLines = [
        'اللجنة الدائمة للامتحانات العامة',
        'جمهورية العراق - وزارة التربية',
        'الدراسة : الإعدادية / العلمي',
        'المادة : الكيمياء',
        'الوقت : ثلاث ساعات',
    ];
    foreach ($headerLines as $i => $line) {
        $xml .= paragraph_xml($line, [
            'align' => $i < 2 ? 'center' : 'right',
            'rtl' => $isRTL,
            'font' => $font,
            'size' => $i < 2 ? $titleSize : $size,
            'bold' => $i < 2,
            'spacingAfter' => 80,
        ]);
    }
    $xml .= paragraph_xml('اسم الطالب : ..............................................    الرقم الامتحاني : ..............................................', [
        'align' => 'right',
        'rtl' => $isRTL,
        'font' => $font,
        'size' => $size,
        'spacingAfter' => 120,
    ]);
    $xml .= paragraph_xml('ملاحظة: أجب عن **خمسة** أسئلة فقط من أصل **ستة** أسئلة.', [
        'align' => 'right',
        'rtl' => $isRTL,
        'font' => $font,
        'size' => $size,
        'bold' => true,
        'spacingAfter' => 160,
    ]);

    foreach ($segments as $segment) {
        $segment = trim($segment);
        if ($segment === '') continue;

        if (is_table_block($segment)) {
            $rows = parse_table_block($segment);
            $xml .= table_xml($rows, [
                'borderColor' => $borderColor,
                'headerFill' => $headerFill,
                'cellFill' => $cellFill,
                'widthPct' => $tableWidthPct,
                'rtl' => $isRTL,
                'font' => $font,
                'size' => max(18, $size - 2),
            ]);
            $xml .= paragraph_xml('', ['spacingAfter' => 100]);
            continue;
        }

        $lines = preg_split("/\n/", $segment) ?: [];
        foreach ($lines as $line) {
            $line = trim($line);
            if ($line === '') {
                $xml .= paragraph_xml('', ['spacingAfter' => 50]);
                continue;
            }

            if (has_chemistry_equation($line)) {
                // Render equations centered and in a slightly larger font.
                $xml .= paragraph_xml($line, [
                    'align' => 'center',
                    'rtl' => $isRTL,
                    'font' => 'Cambria Math',
                    'size' => max($size, 24),
                    'bold' => true,
                    'spacingAfter' => 80,
                ]);
            } else {
                $xml .= paragraph_xml($line, [
                    'align' => 'right',
                    'rtl' => $isRTL,
                    'font' => $font,
                    'size' => $size,
                    'spacingAfter' => 80,
                ]);
            }
        }
        $xml .= paragraph_xml('', ['spacingAfter' => 120]);
    }

    $pgSz = $orientation === 'landscape'
        ? '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
        : '<w:pgSz w:w="11906" w:h="16838"/>';

    $documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        . '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        . '<w:body>' . $xml
        . '<w:sectPr>' . $pgSz . '<w:pgMar w:top="1200" w:right="1200" w:bottom="1200" w:left="1200"/></w:sectPr>'
        . '</w:body></w:document>';

    $contentTypesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        . '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        . '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        . '<Default Extension="xml" ContentType="application/xml"/>'
        . '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        . '</Types>';

    $relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        . '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        . '</Relationships>';

    $docRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        . '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    $temp = __DIR__ . '/chem_exam_' . uniqid('', true) . '.docx';
    $zip = new ZipArchive();
    if ($zip->open($temp, ZipArchive::CREATE | ZipArchive::OVERWRITE) !== true) {
        throw new RuntimeException('فشل إنشاء ملف DOCX. تأكد من تفعيل ZipArchive ومن صلاحيات الكتابة.');
    }
    $zip->addFromString('[Content_Types].xml', $contentTypesXml);
    $zip->addFromString('_rels/.rels', $relsXml);
    $zip->addFromString('word/document.xml', $documentXml);
    $zip->addFromString('word/_rels/document.xml.rels', $docRelsXml);
    $zip->close();

    return $temp;
}

function parse_user_input_to_segments(string $input): array {
    $input = normalize_newlines($input);
    if ($input === '') return [];

    // Keep the user's text format as a document, but normalize repeated blank lines.
    $input = question_numberize($input);
    return split_blocks($input);
}

// ----------------------------
// Request handling
// ----------------------------
$error = '';
$downloaded = false;

if ($_SERVER['REQUEST_METHOD'] === 'POST' && isset($_POST['submit_generate'])) {
    $rawInput = (string)($_POST['ai_text'] ?? '');
    $fileName = safe_filename((string)($_POST['file_name'] ?? $DEFAULT_FILE_NAME), $DEFAULT_FILE_NAME);
    $orientation = (string)($_POST['orientation'] ?? 'portrait');
    $tableWidth = intval($_POST['table_width'] ?? 100);
    $borderColor = str_replace('#', '', (string)($_POST['border_color'] ?? '000000'));
    $headerFill = str_replace('#', '', (string)($_POST['header_color'] ?? 'EAF2F8'));
    $cellsFill = str_replace('#', '', (string)($_POST['cells_color'] ?? 'FFFFFF'));
    $generationMode = (string)($_POST['generation_mode'] ?? 'auto');
    $model = trim((string)($_POST['model'] ?? $DEFAULT_MODEL));
    $useApi = isset($_POST['use_api']) && $_POST['use_api'] === '1';

    $finalText = '';
    if ($generationMode === 'openai' || ($useApi && $OPENAI_API_KEY !== '')) {
        $aiText = call_openai_for_exam($rawInput, $model ?: $DEFAULT_MODEL, $OPENAI_API_KEY, $OPENAI_API_URL);
        if ($aiText !== '') {
            $finalText = $aiText;
        }
    }

    if ($finalText === '') {
        // Fallback: if the user pasted a full exam it keeps it; if they pasted equations/topics it generates an exam template.
        $mode = detect_input_mode($rawInput);
        if ($mode === 'formatted' || $mode === 'text') {
            $finalText = normalize_newlines($rawInput);
        } else {
            $finalText = generate_exam_fallback($rawInput);
        }
    }

    $segments = parse_user_input_to_segments($finalText);

    try {
        $docxPath = build_docx($segments, [
            'rtl' => true,
            'orientation' => $orientation,
            'borderColor' => $borderColor,
            'headerFill' => $headerFill,
            'cellFill' => $cellsFill,
            'tableWidthPct' => $tableWidth,
            'font' => 'Arial',
            'size' => 24,
            'titleSize' => 28,
        ]);

        $downloaded = true;
        $encoded = rawurlencode($fileName . '.docx');
        header('Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        header('Content-Disposition: attachment; filename="' . $fileName . '.docx"; filename*=UTF-8\'' . $encoded);
        header('Content-Length: ' . filesize($docxPath));
        readfile($docxPath);
        unlink($docxPath);
        exit;
    } catch (Throwable $e) {
        $error = $e->getMessage();
    }
}
?>
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>مولد امتحانات الكيمياء الوزارية</title>
    <style>
        :root {
            --primary: #2563eb;
            --primary-hover: #1d4ed8;
            --bg: #f8fafc;
            --panel: rgba(255,255,255,0.9);
            --border: #dbe4f0;
            --text: #0f172a;
            --muted: #64748b;
        }
        * { box-sizing: border-box; }
        body {
            margin: 0;
            min-height: 100vh;
            font-family: Arial, Tahoma, sans-serif;
            background: linear-gradient(135deg, #e0f2fe 0%, #f8fafc 100%);
            color: var(--text);
            padding: 20px;
        }
        .wrap {
            max-width: 1400px;
            margin: 0 auto;
            display: grid;
            grid-template-columns: 360px 1fr;
            gap: 18px;
            background: var(--panel);
            border: 1px solid rgba(255,255,255,0.7);
            border-radius: 24px;
            overflow: hidden;
            box-shadow: 0 20px 50px rgba(15,23,42,0.08);
            backdrop-filter: blur(18px);
        }
        .sidebar {
            padding: 24px;
            border-left: 1px solid var(--border);
            background: rgba(255,255,255,0.65);
            display: flex;
            flex-direction: column;
            gap: 16px;
            max-height: calc(100vh - 40px);
            overflow: auto;
        }
        .main {
            padding: 24px;
            display: flex;
            flex-direction: column;
            gap: 16px;
        }
        .title h1 { margin: 0; font-size: 28px; color: var(--primary); }
        .title p { margin: 6px 0 0; color: var(--muted); line-height: 1.6; }
        .group { display: flex; flex-direction: column; gap: 8px; }
        .group label { font-weight: 700; font-size: 14px; color: #1e293b; }
        input[type="text"], textarea, select {
            width: 100%;
            border: 1px solid var(--border);
            border-radius: 12px;
            padding: 12px 14px;
            font: inherit;
            background: #fff;
            outline: none;
        }
        textarea {
            min-height: 540px;
            resize: vertical;
            line-height: 1.9;
            font-size: 16px;
        }
        input:focus, textarea:focus, select:focus {
            border-color: var(--primary);
            box-shadow: 0 0 0 3px rgba(37,99,235,0.12);
        }
        .row { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
        .colors { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 10px; }
        input[type="color"] {
            width: 100%; height: 42px; border: 1px solid var(--border);
            border-radius: 12px; padding: 4px; background: #fff;
        }
        .note, .hint, .error {
            border-radius: 14px;
            padding: 12px 14px;
            line-height: 1.7;
            font-size: 14px;
        }
        .note { background: #eff6ff; color: #1e3a8a; border: 1px solid #bfdbfe; }
        .hint { background: #f8fafc; color: #334155; border: 1px dashed #cbd5e1; }
        .error { background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; }
        .btn {
            border: none;
            border-radius: 14px;
            padding: 14px 16px;
            font-weight: 800;
            cursor: pointer;
            font-size: 16px;
        }
        .btn-primary { background: var(--primary); color: #fff; }
        .btn-primary:hover { background: var(--primary-hover); }
        .toggle {
            display: flex; align-items: center; justify-content: space-between; gap: 10px;
            border: 1px solid var(--border); border-radius: 12px; padding: 10px 12px; background: #fff;
        }
        .switch { position: relative; width: 60px; height: 32px; display: inline-block; }
        .switch input { opacity: 0; width: 0; height: 0; }
        .slider {
            position: absolute; inset: 0; cursor: pointer; background: #cbd5e1; transition: .25s; border-radius: 999px;
        }
        .slider:before {
            content: ""; position: absolute; width: 24px; height: 24px; left: 4px; top: 4px;
            background: white; border-radius: 50%; transition: .25s;
        }
        .switch input:checked + .slider { background: var(--primary); }
        .switch input:checked + .slider:before { transform: translateX(28px); }
        .small { font-size: 12px; color: var(--muted); }
        @media (max-width: 980px) {
            .wrap { grid-template-columns: 1fr; }
            .sidebar { max-height: none; border-left: none; border-bottom: 1px solid var(--border); }
            textarea { min-height: 420px; }
        }
    </style>
</head>
<body>
<div class="wrap">
    <form class="sidebar" method="POST">
        <div class="title">
            <h1>مولد امتحانات الكيمياء</h1>
            <p>يدعم المعادلات الكيميائية، ويحوّلها إلى أسئلة وزارية عراقية مع إخراج DOCX مباشر.</p>
        </div>

        <div class="group">
            <label>اسم الملف</label>
            <input type="text" name="file_name" value="<?=h($DEFAULT_FILE_NAME)?>" placeholder="مثال: امتحان_كيمياء_سادس_علمي">
        </div>

        <div class="group">
            <label>نوع الإدخال</label>
            <select name="generation_mode">
                <option value="auto">تلقائي: يميز المعادلة أو النص أو الجدول</option>
                <option value="openai">توليد باستخدام الذكاء الاصطناعي إن توفرت API</option>
                <option value="fallback">إجبار القالب الاحتياطي</option>
            </select>
            <div class="small">في وضع openai، استخدم متغير البيئة OPENAI_API_KEY.</div>
        </div>

        <div class="group">
            <label>الموديل</label>
            <input type="text" name="model" value="<?=h($DEFAULT_MODEL)?>" placeholder="gpt-4.1-mini">
        </div>

        <div class="toggle">
            <span>استخدام API عند توفرها</span>
            <label class="switch">
                <input type="checkbox" name="use_api" value="1" checked>
                <span class="slider"></span>
            </label>
        </div>

        <div class="group">
            <label>اتجاه الصفحة</label>
            <select name="orientation">
                <option value="portrait">عمودي</option>
                <option value="landscape">أفقي</option>
            </select>
        </div>

        <div class="group">
            <label>عرض الجدول</label>
            <input type="range" name="table_width" min="50" max="100" value="100" oninput="document.getElementById('tw').innerText = this.value + '%'">
            <div id="tw" class="small" style="text-align:center;">100%</div>
        </div>

        <div class="group">
            <label>الألوان</label>
            <div class="colors">
                <div>
                    <div class="small">الحدود</div>
                    <input type="color" name="border_color" value="#000000">
                </div>
                <div>
                    <div class="small">الرأس</div>
                    <input type="color" name="header_color" value="#EAF2F8">
                </div>
                <div>
                    <div class="small">الخلايا</div>
                    <input type="color" name="cells_color" value="#FFFFFF">
                </div>
            </div>
        </div>

        <div class="note">
            اكتب معادلة كيميائية فقط، أو موضوعًا، أو نصّ امتحان، أو جدولًا مفصولًا بـ |.
            سيُحوِّلها النظام إلى شكل وزاري جاهز للطباعة.
        </div>

        <?php if ($error !== ''): ?>
            <div class="error"><?=h($error)?></div>
        <?php endif; ?>

        <button class="btn btn-primary" type="submit" name="submit_generate" value="1">توليد وتحميل DOCX</button>
    </form>

    <div class="main">
        <div class="hint">
            مثال إدخال سريع: <b>CH4 + 2O2 -> CO2 + 2H2O</b><br>
            أو: <b>pH - Kc - الاتزان الكيميائي - التحليل الكهربائي</b><br>
            أو الصق امتحانًا كاملًا وسيتم فقط تنسيقه وإخراجه كملف Word.
        </div>

        <form method="POST">
            <input type="hidden" name="submit_generate" value="1">
            <div class="group">
                <label>المحتوى</label>
                <textarea name="ai_text" placeholder="اكتب المعادلة أو الموضوع أو الامتحان هنا...">CH4 + 2O2 -> CO2 + 2H2O</textarea>
            </div>

            <div class="row">
                <div class="group">
                    <label>اسم الملف</label>
                    <input type="text" name="file_name" value="<?=h($DEFAULT_FILE_NAME)?>">
                </div>
                <div class="group">
                    <label>الموديل</label>
                    <input type="text" name="model" value="<?=h($DEFAULT_MODEL)?>">
                </div>
            </div>

            <div class="row">
                <div class="group">
                    <label>نوع التوليد</label>
                    <select name="generation_mode">
                        <option value="auto">تلقائي</option>
                        <option value="openai">OpenAI</option>
                        <option value="fallback">Fallback</option>
                    </select>
                </div>
                <div class="group">
                    <label>اتجاه الصفحة</label>
                    <select name="orientation">
                        <option value="portrait">عمودي</option>
                        <option value="landscape">أفقي</option>
                    </select>
                </div>
            </div>

            <div class="row">
                <div class="group">
                    <label>حدود الجدول</label>
                    <input type="color" name="border_color" value="#000000">
                </div>
                <div class="group">
                    <label>رأس الجدول</label>
                    <input type="color" name="header_color" value="#EAF2F8">
                </div>
            </div>

            <div class="group">
                <label>خلايا الجدول</label>
                <input type="color" name="cells_color" value="#FFFFFF">
            </div>

            <div class="group">
                <label>عرض الجدول</label>
                <input type="range" name="table_width" min="50" max="100" value="100" oninput="document.getElementById('tw2').innerText = this.value + '%'">
                <div id="tw2" class="small" style="text-align:center;">100%</div>
            </div>

            <div class="toggle">
                <span>استخدام API عند توفرها</span>
                <label class="switch">
                    <input type="checkbox" name="use_api" value="1" checked>
                    <span class="slider"></span>
                </label>
            </div>

            <div style="display:flex; gap:12px; margin-top: 12px;">
                <button class="btn btn-primary" type="submit">تحميل الملف</button>
            </div>
        </form>
    </div>
</div>

<script>
    // Keep the input textarea aligned as RTL, since Arabic chemistry exams are typically RTL.
    document.querySelectorAll('textarea').forEach(el => {
        el.dir = 'rtl';
        el.style.textAlign = 'right';
    });
</script>
</body>
</html>
