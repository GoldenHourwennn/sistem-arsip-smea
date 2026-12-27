<?php

namespace App\Exports;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\ShouldAutoSize;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithStyles;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class TemplateSuratMasukExport implements FromArray, ShouldAutoSize, WithHeadings, WithStyles
{
    /**
     * @return list<string>
     */
    public function headings(): array
    {
        return [
            'Nomor Surat',
            'Tanggal Surat',
            'Tanggal Diterima',
            'Asal Surat',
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
                '421.5/101/DISDIK/2026',
                '2026-10-01',
                '2026-10-02',
                'Dinas Pendidikan Provinsi Jawa Barat',
                'Undangan Rapat Koordinasi SMK Pusat Keunggulan',
                'Diteruskan ke Kepala Sekolah',
            ],
            [
                '005/POLSUB/2026',
                '2026-10-05',
                '2026-10-06',
                'Politeknik Negeri Subang',
                'Permohonan Kerja Sama Praktik Kerja Lapangan',
                'Bidang Kurikulum dan Hubungan Industri',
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
