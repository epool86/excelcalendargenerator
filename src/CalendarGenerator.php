<?php

namespace App;

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Color;
use TCPDF;

class CalendarGenerator
{
    private const MONTHS = [
        1 => 'JANUARY',
        2 => 'FEBRUARY',
        3 => 'MARCH',
        4 => 'APRIL',
        5 => 'MAY',
        6 => 'JUNE',
        7 => 'JULY',
        8 => 'AUGUST',
        9 => 'SEPTEMBER',
        10 => 'OCTOBER',
        11 => 'NOVEMBER',
        12 => 'DECEMBER'
    ];

    private const DAYS = ['MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT', 'SUN'];

    // Color constants
    private const COLOR_DARK_PURPLE = '5B2C6F';
    private const COLOR_LIGHT_PURPLE = 'AF7AC5';
    private const COLOR_WEEKEND_HEADER = '808080';
    private const COLOR_WEEKEND_CELL = 'D3D3D3';
    private const COLOR_MONTH_HEADER = '2E86AB';
    private const COLOR_YEAR_HEADER = '1B4F72';
    private const COLOR_HOLIDAY_TEXT = 'C0392B';
    private const COLOR_HOLIDAY_BG = 'FADBD8';
    private const COLOR_SCHOOL_HOLIDAY_BG = 'FFF9C4'; // Yellow for school holidays
    private const COLOR_SCHOOL_HOLIDAY_WEEKEND_BG = 'E6D98C'; // Darker yellow-gray for school holiday on weekend
    private const COLOR_HOLIDAY_SCHOOL_BG = 'FFEB3B'; // Bright yellow for public holiday + school holiday overlap

    // Row heights
    private const HEIGHT_YEAR_ROW = 35;
    private const HEIGHT_MONTH_ROW = 30;
    private const HEIGHT_DAY_HEADER_ROW = 25;
    private const HEIGHT_DATE_ROW = 20;
    private const HEIGHT_ACTIVITY_ROW = 50;

    // Column width (increased for more activity space)
    private const COLUMN_WIDTH = 22;

    private array $holidays;
    private array $nationalHolidays;
    private array $stateHolidays;
    private array $schoolHolidays;
    private bool $includeNational = true;
    private bool $includeState = true;
    private bool $includeSchool = true;

    public function __construct()
    {
        $this->nationalHolidays = $this->loadNationalHolidays();
        $this->stateHolidays = $this->loadStateHolidays();
        $this->schoolHolidays = $this->loadSchoolHolidays();
        $this->holidays = array_merge($this->nationalHolidays, $this->stateHolidays);
    }

    private function loadNationalHolidays(): array
    {
        return [
            // ============ 2025 National Holidays ============
            '2025-01-01' => 'New Year\'s Day',
            '2025-01-29' => 'Chinese New Year',
            '2025-01-30' => 'Chinese New Year (Day 2)',
            '2025-02-01' => 'Federal Territory Day',
            '2025-02-11' => 'Thaipusam',
            '2025-03-02' => 'Awal Ramadan',
            '2025-03-18' => 'Nuzul Al-Quran',
            '2025-03-31' => 'Hari Raya Aidilfitri',
            '2025-04-01' => 'Hari Raya Aidilfitri (Day 2)',
            '2025-05-01' => 'Labour Day',
            '2025-05-12' => 'Wesak Day',
            '2025-05-30' => 'Pesta Kaamatan (Sabah)',
            '2025-05-31' => 'Pesta Kaamatan (Sabah)',
            '2025-06-01' => 'Gawai Dayak (Sarawak)',
            '2025-06-02' => 'Gawai Dayak / Agong Birthday',
            '2025-06-07' => 'Hari Raya Haji',
            '2025-06-08' => 'Hari Raya Haji (Day 2)',
            '2025-06-27' => 'Awal Muharram',
            '2025-07-22' => 'Sarawak Day',
            '2025-08-31' => 'National Day',
            '2025-09-05' => 'Maulidur Rasul',
            '2025-09-16' => 'Malaysia Day',
            '2025-10-20' => 'Deepavali',
            '2025-12-25' => 'Christmas Day',

            // ============ 2026 National Holidays ============
            '2026-01-01' => 'New Year\'s Day',
            '2026-02-01' => 'Federal Territory Day / Thaipusam',
            '2026-02-17' => 'Chinese New Year',
            '2026-02-18' => 'Chinese New Year (Day 2)',
            '2026-02-19' => 'Awal Ramadan',
            '2026-03-07' => 'Nuzul Al-Quran',
            '2026-03-21' => 'Hari Raya Aidilfitri',
            '2026-03-22' => 'Hari Raya Aidilfitri (Day 2)',
            '2026-05-01' => 'Labour Day',
            '2026-05-27' => 'Hari Raya Haji',
            '2026-05-28' => 'Hari Raya Haji (Day 2)',
            '2026-05-30' => 'Pesta Kaamatan (Sabah)',
            '2026-05-31' => 'Pesta Kaamatan / Wesak Day',
            '2026-06-01' => 'Gawai Dayak / Agong Birthday',
            '2026-06-02' => 'Gawai Dayak (Sarawak)',
            '2026-06-17' => 'Awal Muharram',
            '2026-07-22' => 'Sarawak Day',
            '2026-08-25' => 'Maulidur Rasul',
            '2026-08-31' => 'National Day',
            '2026-09-16' => 'Malaysia Day',
            '2026-11-08' => 'Deepavali',
            '2026-12-25' => 'Christmas Day',

            // ============ 2027 National Holidays ============
            // Source: BKPP, Jabatan Perdana Menteri (kabinet.gov.my HKA_2027.pdf)
            // CNY, Awal Ramadan, Aidilfitri, Raya Haji and Deepavali are subject to change
            // Replacement days (02-08, 06-08, 08-16) are not in the BKPP list, they follow the Sunday replacement rule
            '2027-01-01' => 'New Year\'s Day',
            '2027-01-22' => 'Thaipusam',
            '2027-02-01' => 'Federal Territory Day',
            '2027-02-06' => 'Chinese New Year',
            '2027-02-07' => 'Chinese New Year (Day 2)',
            '2027-02-08' => 'CNY Replacement (most states) / Awal Ramadan (Johor, Kedah)',
            '2027-02-24' => 'Nuzul Al-Quran',
            '2027-03-10' => 'Hari Raya Aidilfitri',
            '2027-03-11' => 'Hari Raya Aidilfitri (Day 2)',
            '2027-05-01' => 'Labour Day',
            '2027-05-17' => 'Hari Raya Haji',
            '2027-05-18' => 'Hari Raya Haji (Day 2) (Kedah, Kelantan, Perlis, Terengganu)',
            '2027-05-20' => 'Wesak Day',
            '2027-05-30' => 'Pesta Kaamatan (Sabah, Labuan)',
            '2027-05-31' => 'Pesta Kaamatan (Sabah, Labuan)',
            '2027-06-01' => 'Gawai Dayak (Sarawak)',
            '2027-06-02' => 'Gawai Dayak (Sarawak)',
            '2027-06-06' => 'Awal Muharram',
            '2027-06-07' => 'Agong Birthday',
            '2027-06-08' => 'Awal Muharram Replacement (most states)',
            '2027-07-22' => 'Sarawak Day',
            '2027-08-15' => 'Maulidur Rasul',
            '2027-08-16' => 'Maulidur Rasul Replacement (most states)',
            '2027-08-31' => 'National Day',
            '2027-09-16' => 'Malaysia Day',
            '2027-10-28' => 'Deepavali (except Sarawak)',
            '2027-12-25' => 'Christmas Day',
        ];
    }

    private function loadStateHolidays(): array
    {
        return [
            // 2025 State Holidays
            '2025-01-14' => 'Hari Hol Negeri Sembilan',
            '2025-01-19' => 'Sultan Perak Birthday',
            '2025-02-05' => 'Sultan Kedah Birthday',
            '2025-03-04' => 'Israk Mikraj',
            '2025-03-23' => 'Sultan Johor Birthday',
            '2025-04-15' => 'Sultan Terengganu Birthday',
            '2025-04-19' => 'Sultan Perak Declaration',
            '2025-04-26' => 'Sultan Kelantan Birthday',
            '2025-05-17' => 'Raja Perlis Birthday',
            '2025-05-22' => 'Hari Hol Pahang',
            '2025-07-11' => 'Penang Governor Birthday',
            '2025-07-22' => 'Sultan Pahang Birthday',
            '2025-07-30' => 'Sultan Pahang Hol',
            '2025-08-24' => 'Melaka Governor Birthday',
            '2025-09-14' => 'Sultan Selangor Birthday',
            '2025-10-03' => 'Sabah Governor Birthday',
            '2025-10-13' => 'Sarawak Governor Birthday',

            // 2026 State Holidays
            '2026-01-14' => 'Hari Hol Negeri Sembilan',
            '2026-01-17' => 'Israk Mikraj',
            '2026-02-20' => 'Hari Pengisytiharan Kemerdekaan (Melaka)',
            '2026-03-04' => 'Hari Ulang Tahun Pertabalan Sultan Terengganu',
            '2026-03-23' => 'Hari Raya (3rd Day) / Sultan Johor Birthday',
            '2026-04-03' => 'Good Friday',
            '2026-04-26' => 'Sultan Terengganu Birthday',
            '2026-05-17' => 'Raja Perlis Birthday',
            '2026-05-22' => 'Hari Hol Pahang',
            '2026-05-26' => 'Hari Arafah',
            '2026-06-21' => 'Sultan Kedah Birthday',
            '2026-07-07' => 'Hari Warisan Dunia Georgetown (Penang)',
            '2026-07-11' => 'Penang Governor Birthday',
            '2026-07-21' => 'Hari Hol Negeri Johor',
            '2026-07-31' => 'Sultan Pahang Birthday',
            '2026-08-24' => 'Melaka Governor Birthday',
            '2026-09-29' => 'Sultan Kelantan Birthday',
            '2026-09-30' => 'Sultan Kelantan Birthday (Day 2)',
            '2026-10-10' => 'Sarawak Governor Birthday',
            '2026-11-06' => 'Sultan Perak Birthday',
            '2026-12-11' => 'Sultan Selangor Birthday',

            // 2027 State Holidays (same source)
            // State names override national names on the same date, so 05-17 lists both
            '2027-01-06' => 'Israk Mikraj (Kedah, N. Sembilan, Perlis, Terengganu)',
            '2027-01-14' => 'Yang di-Pertuan Besar Negeri Sembilan Birthday',
            '2027-02-20' => 'Hari Pengisytiharan Kemerdekaan (Melaka)',
            '2027-03-04' => 'Hari Ulang Tahun Pertabalan Sultan Terengganu',
            '2027-03-12' => 'Hari Raya Aidilfitri (Day 3) (Melaka)',
            '2027-03-23' => 'Sultan Johor Birthday',
            '2027-03-26' => 'Good Friday (Sabah, Sarawak)',
            '2027-03-30' => 'Sabah Governor Birthday',
            '2027-04-26' => 'Sultan Terengganu Birthday',
            '2027-05-16' => 'Hari Arafah (Kelantan, Terengganu)',
            '2027-05-17' => 'Hari Raya Haji / Raja Perlis Birthday',
            '2027-05-22' => 'Hari Hol Pahang',
            '2027-06-20' => 'Sultan Kedah Birthday',
            '2027-07-07' => 'Hari Warisan Dunia Georgetown (Penang)',
            '2027-07-10' => 'Penang Governor Birthday',
            '2027-07-11' => 'Hari Hol Sultan Iskandar (Johor)',
            '2027-07-30' => 'Sultan Pahang Birthday',
            '2027-08-24' => 'Melaka Governor Birthday',
            '2027-09-29' => 'Sultan Kelantan Birthday',
            '2027-09-30' => 'Sultan Kelantan Birthday (Day 2)',
            '2027-10-09' => 'Sarawak Governor Birthday',
            '2027-11-05' => 'Sultan Perak Birthday',
            '2027-12-11' => 'Sultan Selangor Birthday',
            '2027-12-24' => 'Christmas Eve (Sabah)',
            '2027-12-26' => 'Israk Mikraj (Kedah, N. Sembilan, Perlis, Terengganu)',
        ];
    }

    private function loadSchoolHolidays(): array
    {
        $holidays = [];

        // ============ 2025 School Holidays ============
        // Mid-term 1: May 29 - June 9
        $this->addDateRange($holidays, '2025-05-29', '2025-06-09');
        // Mid-term 2: Sept 13 - Sept 21
        $this->addDateRange($holidays, '2025-09-13', '2025-09-21');
        // Year-end: Dec 20, 2025 - Jan 11, 2026
        $this->addDateRange($holidays, '2025-12-20', '2025-12-31');

        // ============ 2026 School Holidays ============
        // Year-end from 2025 continues: Jan 1 - Jan 11
        $this->addDateRange($holidays, '2026-01-01', '2026-01-11');
        // Mid-term 1: March 19 - March 29
        $this->addDateRange($holidays, '2026-03-19', '2026-03-29');
        // Mid-term 2: May 22 - June 6
        $this->addDateRange($holidays, '2026-05-22', '2026-06-06');
        // Mid-term 3 (Cuti Penggal 2): Aug 28 - Sept 6 (Kump B)
        $this->addDateRange($holidays, '2026-08-28', '2026-09-06');
        // Year-end (Cuti Akhir): Dec 4 - Dec 31 (Kump A)
        $this->addDateRange($holidays, '2026-12-04', '2026-12-31');

        // ============ 2027 School Holidays ============
        // Ranges cover both Kumpulan A (Kedah, Kelantan, Terengganu) and Kumpulan B
        // Year-end from 2026 continues: Jan 1 - Jan 3 (school opens Jan 4)
        $this->addDateRange($holidays, '2027-01-01', '2027-01-03');
        // Penggal 1: A Mar 5 - 13, B Mar 6 - 14
        $this->addDateRange($holidays, '2027-03-05', '2027-03-14');
        // Mid-year: A May 21 - Jun 5, B May 22 - Jun 6
        $this->addDateRange($holidays, '2027-05-21', '2027-06-06');
        // Penggal 2: A Aug 27 - Sept 4, B Aug 28 - Sept 5
        $this->addDateRange($holidays, '2027-08-27', '2027-09-05');
        // Year-end: A from Dec 3, B from Dec 4
        $this->addDateRange($holidays, '2027-12-03', '2027-12-31');

        return $holidays;
    }

    private function addDateRange(array &$holidays, string $start, string $end): void
    {
        $startDate = new \DateTime($start);
        $endDate = new \DateTime($end);
        $endDate->modify('+1 day');

        $interval = new \DateInterval('P1D');
        $period = new \DatePeriod($startDate, $interval, $endDate);

        foreach ($period as $date) {
            $holidays[$date->format('Y-m-d')] = true;
        }
    }

    public function generate(int $year, bool $includeNational = true, bool $includeState = true, bool $includeSchool = true): Spreadsheet
    {
        $this->includeNational = $includeNational;
        $this->includeState = $includeState;
        $this->includeSchool = $includeSchool;

        // Build holidays array based on options
        $this->holidays = [];
        if ($this->includeNational) {
            $this->holidays = array_merge($this->holidays, $this->nationalHolidays);
        }
        if ($this->includeState) {
            $this->holidays = array_merge($this->holidays, $this->stateHolidays);
        }

        $spreadsheet = new Spreadsheet();

        // Remove default sheet
        $spreadsheet->removeSheetByIndex(0);

        // Create 12 month sheets
        for ($month = 1; $month <= 12; $month++) {
            $this->createMonthSheet($spreadsheet, $year, $month);
        }

        // Set first sheet as active
        $spreadsheet->setActiveSheetIndex(0);

        return $spreadsheet;
    }

    private function createMonthSheet(Spreadsheet $spreadsheet, int $year, int $month): void
    {
        $sheet = new Worksheet($spreadsheet, self::MONTHS[$month]);
        $spreadsheet->addSheet($sheet);

        // Set column widths
        foreach (range('A', 'G') as $col) {
            $sheet->getColumnDimension($col)->setWidth(self::COLUMN_WIDTH);
        }

        // Row 1: Year header
        $this->createYearHeader($sheet, $year);

        // Row 2: Month header
        $this->createMonthHeader($sheet, $month);

        // Row 3: Day of week headers
        $this->createDayHeaders($sheet);

        // Calendar grid
        $this->createCalendarGrid($sheet, $year, $month);
    }

    private function createYearHeader(Worksheet $sheet, int $year): void
    {
        $sheet->mergeCells('A1:G1');
        $sheet->setCellValue('A1', $year);
        $sheet->getRowDimension(1)->setRowHeight(self::HEIGHT_YEAR_ROW);

        $sheet->getStyle('A1:G1')->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => 24,
                'color' => ['rgb' => 'FFFFFF'],
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => self::COLOR_YEAR_HEADER],
            ],
            'alignment' => [
                'horizontal' => Alignment::HORIZONTAL_CENTER,
                'vertical' => Alignment::VERTICAL_CENTER,
            ],
        ]);
    }

    private function createMonthHeader(Worksheet $sheet, int $month): void
    {
        $sheet->mergeCells('A2:G2');
        $sheet->setCellValue('A2', self::MONTHS[$month]);
        $sheet->getRowDimension(2)->setRowHeight(self::HEIGHT_MONTH_ROW);

        $sheet->getStyle('A2:G2')->applyFromArray([
            'font' => [
                'bold' => true,
                'size' => 20,
                'color' => ['rgb' => 'FFFFFF'],
            ],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['rgb' => self::COLOR_MONTH_HEADER],
            ],
            'alignment' => [
                'horizontal' => Alignment::HORIZONTAL_CENTER,
                'vertical' => Alignment::VERTICAL_CENTER,
            ],
        ]);
    }

    private function createDayHeaders(Worksheet $sheet): void
    {
        $sheet->getRowDimension(3)->setRowHeight(self::HEIGHT_DAY_HEADER_ROW);

        foreach (self::DAYS as $index => $day) {
            $col = chr(65 + $index); // A, B, C, D, E, F, G
            $sheet->setCellValue($col . '3', $day);

            // Determine background color
            if ($index >= 5) {
                // Weekend (Sat, Sun)
                $bgColor = self::COLOR_WEEKEND_HEADER;
            } else {
                // Striped pattern: dark, light, dark, light, dark
                $bgColor = ($index % 2 === 0) ? self::COLOR_DARK_PURPLE : self::COLOR_LIGHT_PURPLE;
            }

            $sheet->getStyle($col . '3')->applyFromArray([
                'font' => [
                    'bold' => true,
                    'size' => 14,
                    'color' => ['rgb' => 'FFFFFF'],
                ],
                'fill' => [
                    'fillType' => Fill::FILL_SOLID,
                    'startColor' => ['rgb' => $bgColor],
                ],
                'alignment' => [
                    'horizontal' => Alignment::HORIZONTAL_CENTER,
                    'vertical' => Alignment::VERTICAL_CENTER,
                ],
            ]);
        }
    }

    private function createCalendarGrid(Worksheet $sheet, int $year, int $month): void
    {
        $daysInMonth = cal_days_in_month(CAL_GREGORIAN, $month, $year);
        $firstDayOfWeek = $this->getFirstDayOfWeek($year, $month);

        $currentRow = 4;
        $currentDay = 1;
        $dayOfWeek = $firstDayOfWeek;

        // Calculate number of weeks needed
        $totalCells = $firstDayOfWeek + $daysInMonth;
        $totalWeeks = ceil($totalCells / 7);

        for ($week = 0; $week < $totalWeeks; $week++) {
            $dateRow = $currentRow;
            $activityRow = $currentRow + 1;

            // Set row heights
            $sheet->getRowDimension($dateRow)->setRowHeight(self::HEIGHT_DATE_ROW);
            $sheet->getRowDimension($activityRow)->setRowHeight(self::HEIGHT_ACTIVITY_ROW);

            for ($col = 0; $col < 7; $col++) {
                $colLetter = chr(65 + $col);
                $dateCell = $colLetter . $dateRow;
                $activityCell = $colLetter . $activityRow;

                // Check if we should display a date
                $showDate = false;
                $dateNumber = null;

                if ($week === 0 && $col < $firstDayOfWeek) {
                    // Before the first day of the month
                    $showDate = false;
                } elseif ($currentDay <= $daysInMonth) {
                    if ($week === 0 && $col >= $firstDayOfWeek) {
                        $showDate = true;
                        $dateNumber = $currentDay;
                        $currentDay++;
                    } elseif ($week > 0) {
                        $showDate = true;
                        $dateNumber = $currentDay;
                        $currentDay++;
                    }
                }

                // Determine if weekend
                $isWeekend = ($col >= 5);

                // Check for holiday and school holiday
                $holidayName = null;
                $isHoliday = false;
                $isSchoolHoliday = false;
                if ($showDate && $dateNumber !== null) {
                    $dateKey = sprintf('%04d-%02d-%02d', $year, $month, $dateNumber);
                    if (isset($this->holidays[$dateKey])) {
                        $holidayName = $this->holidays[$dateKey];
                        $isHoliday = true;
                    }
                    if ($this->includeSchool && isset($this->schoolHolidays[$dateKey])) {
                        $isSchoolHoliday = true;
                    }
                }

                // Determine background color with priority handling
                if ($isHoliday && $isSchoolHoliday) {
                    // Public holiday + school holiday = bright yellow
                    $bgColor = self::COLOR_HOLIDAY_SCHOOL_BG;
                } elseif ($isHoliday) {
                    // Public holiday only = pink/red
                    $bgColor = self::COLOR_HOLIDAY_BG;
                } elseif ($isSchoolHoliday && $isWeekend) {
                    // School holiday on weekend = darker yellow-gray
                    $bgColor = self::COLOR_SCHOOL_HOLIDAY_WEEKEND_BG;
                } elseif ($isSchoolHoliday) {
                    // School holiday only = yellow
                    $bgColor = self::COLOR_SCHOOL_HOLIDAY_BG;
                } elseif ($isWeekend) {
                    // Weekend only = gray
                    $bgColor = self::COLOR_WEEKEND_CELL;
                } else {
                    $bgColor = 'FFFFFF';
                }

                // Style date cell - no bottom border (merged look with activity row)
                $dateStyle = [
                    'font' => [
                        'size' => 11,
                        'bold' => true,
                    ],
                    'alignment' => [
                        'horizontal' => Alignment::HORIZONTAL_RIGHT,
                        'vertical' => Alignment::VERTICAL_TOP,
                    ],
                    'fill' => [
                        'fillType' => Fill::FILL_SOLID,
                        'startColor' => ['rgb' => $bgColor],
                    ],
                    'borders' => [
                        'top' => [
                            'borderStyle' => Border::BORDER_THIN,
                            'color' => ['rgb' => '000000'],
                        ],
                        'left' => [
                            'borderStyle' => Border::BORDER_THIN,
                            'color' => ['rgb' => '000000'],
                        ],
                        'right' => [
                            'borderStyle' => Border::BORDER_THIN,
                            'color' => ['rgb' => '000000'],
                        ],
                        // No bottom border - seamless with activity row
                    ],
                ];

                // Style activity cell - no top border (merged look with date row)
                $activityStyle = [
                    'font' => [
                        'size' => 10,
                    ],
                    'alignment' => [
                        'horizontal' => Alignment::HORIZONTAL_LEFT,
                        'vertical' => Alignment::VERTICAL_TOP,
                        'wrapText' => true,
                    ],
                    'fill' => [
                        'fillType' => Fill::FILL_SOLID,
                        'startColor' => ['rgb' => $bgColor],
                    ],
                    'borders' => [
                        'bottom' => [
                            'borderStyle' => Border::BORDER_THIN,
                            'color' => ['rgb' => '000000'],
                        ],
                        'left' => [
                            'borderStyle' => Border::BORDER_THIN,
                            'color' => ['rgb' => '000000'],
                        ],
                        'right' => [
                            'borderStyle' => Border::BORDER_THIN,
                            'color' => ['rgb' => '000000'],
                        ],
                        // No top border - seamless with date row
                    ],
                ];

                // Apply holiday text styling
                if ($isHoliday) {
                    $activityStyle['font']['bold'] = true;
                    $activityStyle['font']['color'] = ['rgb' => self::COLOR_HOLIDAY_TEXT];
                }

                // Set cell values
                if ($showDate && $dateNumber !== null) {
                    $sheet->setCellValue($dateCell, $dateNumber);
                    if ($holidayName) {
                        $sheet->setCellValue($activityCell, $holidayName);
                    }
                }

                // Apply styles
                $sheet->getStyle($dateCell)->applyFromArray($dateStyle);
                $sheet->getStyle($activityCell)->applyFromArray($activityStyle);
            }

            $currentRow += 2;
        }

        // Apply thick outer border to entire calendar
        $lastRow = $currentRow - 1;
        $sheet->getStyle("A1:G{$lastRow}")->applyFromArray([
            'borders' => [
                'outline' => [
                    'borderStyle' => Border::BORDER_THICK,
                    'color' => ['rgb' => '000000'],
                ],
            ],
        ]);

        // Thick border below headers
        $sheet->getStyle('A3:G3')->applyFromArray([
            'borders' => [
                'bottom' => [
                    'borderStyle' => Border::BORDER_THICK,
                    'color' => ['rgb' => '000000'],
                ],
            ],
        ]);
    }

    /**
     * Get the day of week for the first day of the month (0 = Monday, 6 = Sunday)
     */
    private function getFirstDayOfWeek(int $year, int $month): int
    {
        $date = new \DateTime("{$year}-{$month}-01");
        $dayOfWeek = (int) $date->format('N'); // 1 (Monday) to 7 (Sunday)
        return $dayOfWeek - 1; // Convert to 0-indexed (0 = Monday)
    }

    /**
     * Generate PDF calendar
     */
    public function generatePdf(int $year, bool $includeNational = true, bool $includeState = true, bool $includeSchool = true): TCPDF
    {
        $this->includeNational = $includeNational;
        $this->includeState = $includeState;
        $this->includeSchool = $includeSchool;

        // Build holidays array based on options
        $this->holidays = [];
        if ($this->includeNational) {
            $this->holidays = array_merge($this->holidays, $this->nationalHolidays);
        }
        if ($this->includeState) {
            $this->holidays = array_merge($this->holidays, $this->stateHolidays);
        }

        // Create PDF in landscape A4
        $pdf = new TCPDF('L', 'mm', 'A4', true, 'UTF-8', false);

        // Set document info
        $pdf->SetCreator('Excel Calendar Generator');
        $pdf->SetAuthor('AHMAD SAIFUL BAHRI');
        $pdf->SetTitle('Calendar ' . $year);

        // Remove default header/footer
        $pdf->setPrintHeader(false);
        $pdf->setPrintFooter(false);

        // Set margins
        $pdf->SetMargins(10, 10, 10);
        $pdf->SetAutoPageBreak(false, 0);

        // Generate 12 pages (one per month)
        for ($month = 1; $month <= 12; $month++) {
            $pdf->AddPage('L', 'A4');
            $this->renderPdfMonth($pdf, $year, $month);
        }

        return $pdf;
    }

    /**
     * Render a single month page in PDF
     */
    private function renderPdfMonth(TCPDF $pdf, int $year, int $month): void
    {
        $pageWidth = 277; // A4 landscape width in mm (297 - 20 margins)
        $pageHeight = 190; // A4 landscape height in mm (210 - 20 margins)
        $startX = 10;
        $startY = 10;

        $colWidth = $pageWidth / 7;
        $headerHeight = 12;
        $monthHeaderHeight = 10;
        $dayHeaderHeight = 8;

        // Year Header
        $pdf->SetFillColor(27, 79, 114); // COLOR_YEAR_HEADER
        $pdf->SetTextColor(255, 255, 255);
        $pdf->SetFont('helvetica', 'B', 18);
        $pdf->SetXY($startX, $startY);
        $pdf->Cell($pageWidth, $headerHeight, $year, 1, 0, 'C', true);

        // Month Header
        $pdf->SetFillColor(46, 134, 171); // COLOR_MONTH_HEADER
        $pdf->SetFont('helvetica', 'B', 14);
        $pdf->SetXY($startX, $startY + $headerHeight);
        $pdf->Cell($pageWidth, $monthHeaderHeight, self::MONTHS[$month], 1, 0, 'C', true);

        // Day Headers
        $currentY = $startY + $headerHeight + $monthHeaderHeight;
        $pdf->SetFont('helvetica', 'B', 10);

        foreach (self::DAYS as $index => $day) {
            $currentX = $startX + ($index * $colWidth);

            if ($index >= 5) {
                $pdf->SetFillColor(128, 128, 128); // Weekend
            } elseif ($index % 2 === 0) {
                $pdf->SetFillColor(91, 44, 111); // Dark purple
            } else {
                $pdf->SetFillColor(175, 122, 197); // Light purple
            }

            $pdf->SetXY($currentX, $currentY);
            $pdf->Cell($colWidth, $dayHeaderHeight, $day, 1, 0, 'C', true);
        }

        // Calendar Grid
        $daysInMonth = cal_days_in_month(CAL_GREGORIAN, $month, $year);
        $firstDayOfWeek = $this->getFirstDayOfWeek($year, $month);

        $gridStartY = $currentY + $dayHeaderHeight;
        $remainingHeight = $pageHeight - ($gridStartY - $startY);
        $totalWeeks = ceil(($firstDayOfWeek + $daysInMonth) / 7);
        $rowHeight = $remainingHeight / $totalWeeks;

        $currentDay = 1;

        for ($week = 0; $week < $totalWeeks; $week++) {
            $rowY = $gridStartY + ($week * $rowHeight);

            for ($col = 0; $col < 7; $col++) {
                $cellX = $startX + ($col * $colWidth);
                $showDate = false;
                $dateNumber = null;

                if ($week === 0 && $col < $firstDayOfWeek) {
                    $showDate = false;
                } elseif ($currentDay <= $daysInMonth) {
                    $showDate = true;
                    $dateNumber = $currentDay;
                    $currentDay++;
                }

                $isWeekend = ($col >= 5);

                // Check holidays
                $holidayName = null;
                $isHoliday = false;
                $isSchoolHoliday = false;

                if ($showDate && $dateNumber !== null) {
                    $dateKey = sprintf('%04d-%02d-%02d', $year, $month, $dateNumber);
                    if (isset($this->holidays[$dateKey])) {
                        $holidayName = $this->holidays[$dateKey];
                        $isHoliday = true;
                    }
                    if ($this->includeSchool && isset($this->schoolHolidays[$dateKey])) {
                        $isSchoolHoliday = true;
                    }
                }

                // Set background color
                if ($isHoliday && $isSchoolHoliday) {
                    $pdf->SetFillColor(255, 235, 59); // Yellow for both
                } elseif ($isHoliday) {
                    $pdf->SetFillColor(250, 219, 216); // Pink
                } elseif ($isSchoolHoliday && $isWeekend) {
                    $pdf->SetFillColor(230, 217, 140); // Darker yellow-gray
                } elseif ($isSchoolHoliday) {
                    $pdf->SetFillColor(255, 249, 196); // Light yellow
                } elseif ($isWeekend) {
                    $pdf->SetFillColor(211, 211, 211); // Gray
                } else {
                    $pdf->SetFillColor(255, 255, 255); // White
                }

                // Draw cell background
                $pdf->SetXY($cellX, $rowY);
                $pdf->Cell($colWidth, $rowHeight, '', 1, 0, '', true);

                // Draw date number
                if ($showDate && $dateNumber !== null) {
                    $pdf->SetTextColor(0, 0, 0);
                    $pdf->SetFont('helvetica', 'B', 10);
                    $pdf->SetXY($cellX + $colWidth - 8, $rowY + 1);
                    $pdf->Cell(6, 5, $dateNumber, 0, 0, 'R');

                    // Draw holiday name
                    if ($holidayName) {
                        $pdf->SetTextColor(192, 57, 43); // Red text
                        $pdf->SetFont('helvetica', 'B', 6);
                        $pdf->SetXY($cellX + 1, $rowY + 7);
                        $pdf->MultiCell($colWidth - 2, 3, $holidayName, 0, 'L');
                    }
                }
            }
        }

        // Reset text color
        $pdf->SetTextColor(0, 0, 0);
    }
}
