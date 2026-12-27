<?php

namespace App\Exports;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\ShouldAutoSize;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithStyles;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class TemplateSuratKeluarExport implements FromArray, ShouldAutoSize, WithHeadings, WithStyles
{
    /**
     * @return list<string>
     */
    public function headings(): array
    {
        return [
            'Nomor Surat',
            'Tanggal Surat',
            'Tujuan Surat',
            'Perihal',
            'Keterangan',
        ];
    }

    /**
     * @return list<list<string>>
     */
    public function array(): array
    {
        return [
            [
                '421.5/045/SMKN1SBG/2026',
                '2026-10-03',
                'Orang Tua / Wali Murid Kelas XII',
                'Pemberitahuan Pelaksanaan Uji Kompetensi Keahlian',
                'Surat edaran resmi semester genap',
            ],
            [
                '421.5/046/SMKN1SBG/2026',
                '2026-10-07',
                'PT Dahana (Persero) Subang',
                'Permohonan Kunjungan Industri Jurusan TKJ',
                'Dilampiri daftar nama peserta didik',
            ],
        ];
    }

    /**
     * @return array<int|string, array<string, mixed>>
     */
    public function styles(Worksheet $sheet): array
    {
        return [
            1 => [
                'font' => [
                    'bold' => true,
                    'color' => ['rgb' => 'FFFFFF'],
                    'size' => 11,
                ],
                'fill' => [
                    'fillType' => Fill::FILL_SOLID,
                    'startColor' => ['rgb' => '1E3A8A'],
                ],
                'alignment' => [
                    'vertical' => Alignment::VERTICAL_CENTER,
                ],
            ],
        ];
    }
}
