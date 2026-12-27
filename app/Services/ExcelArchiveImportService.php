<?php

namespace App\Services;

use App\Imports\ArsipSuratImport;
use App\Models\LogAktivitas;
use App\Models\RiwayatImport;
use Illuminate\Support\Facades\Storage;
use Maatwebsite\Excel\Facades\Excel;
use Maatwebsite\Excel\HeadingRowImport;
use RuntimeException;

class ExcelArchiveImportService
{
    /**
     * @var array<string, array<string, string>>
     */
    private const array EXPECTED_HEADERS = [
        'surat_masuk' => [
            'nomor_surat' => 'Nomor Surat',
            'tanggal_surat' => 'Tanggal Surat',
            'tanggal_diterima' => 'Tanggal Diterima',
            'asal_surat' => 'Asal Surat',
            'perihal' => 'Perihal',
            'keterangan' => 'Keterangan',
        ],
        'surat_keluar' => [
            'nomor_surat' => 'Nomor Surat',
            'tanggal_surat' => 'Tanggal Surat',
            'tujuan_surat' => 'Tujuan Surat',
            'perihal' => 'Perihal',
            'keterangan' => 'Keterangan',
        ],
    ];

    /**
     * Memvalidasi struktur kolom dan membuat data pratinjau seluruh baris Excel.
     *
     * @return array<string, mixed>
     */
    public function buildPreview(string $tempPath, string $jenisSurat, int $kategoriId, int $userId): array
    {
        $this->validateColumnHeaders($tempPath, $jenisSurat);

        $importer = new ArsipSuratImport(
            jenisSurat: $jenisSurat,
            kategoriId: $kategoriId,
            userId: $userId,
            previewOnly: true,
        );

        Excel::import($importer, $tempPath, 'local');

        $rows = $importer->getPreviewRows();
        $summary = $importer->getSummary();

        if ($summary['total'] === 0) {
            throw new RuntimeException('File Excel tidak memiliki baris data untuk diimpor. Silakan isi data mulai baris ke-2 di bawah header kolom.');
        }

        return [
            'rows' => $rows,
            'summary' => $summary,
        ];
    }

    /**
     * Mengeksekusi proses import data valid dari file Excel sementara ke database MySQL.
     *
     * @return array<string, mixed>
     */
    public function executeImport(
        string $tempPath,
        string $originalFileName,
        string $jenisSurat,
        int $kategoriId,
        int $userId,
    ): array {
        if (! Storage::disk('local')->exists($tempPath)) {
            throw new RuntimeException('Berkas sementara pratinjau sudah kedaluwarsa atau tidak ditemukan. Silakan unggah ulang file Excel.');
        }

        $this->validateColumnHeaders($tempPath, $jenisSurat);

        $importer = new ArsipSuratImport(
            jenisSurat: $jenisSurat,
            kategoriId: $kategoriId,
            userId: $userId,
            previewOnly: false,
        );

        Excel::import($importer, $tempPath, 'local');

        $summary = $importer->getSummary();
        $errorNotes = $importer->getErrorNotes();

        $riwayat = RiwayatImport::create([
            'nama_file' => $originalFileName,
            'jenis_surat' => $jenisSurat,
            'kategori_id' => $kategoriId,
            'user_id' => $userId,
            'total_baris' => $summary['total'],
            'jumlah_berhasil' => $summary['imported'],
            'jumlah_gagal' => $summary['failed'],
            'catatan_error' => $errorNotes !== [] ? $errorNotes : null,
            'tanggal_import' => now(),
        ]);

        $modulLabel = $jenisSurat === 'surat_masuk' ? 'Surat Masuk' : 'Surat Keluar';
        LogAktivitas::catat(
            'IMPORT_EXCEL',
            $jenisSurat === 'surat_masuk' ? 'SURAT_MASUK' : 'SURAT_KELUAR',
            "Mengimpor data Excel {$modulLabel} ({$originalFileName}): {$summary['imported']} berhasil, {$summary['failed']} gagal.",
            $userId
        );

        Storage::disk('local')->delete($tempPath);

        return [
            'riwayat' => $riwayat,
            'summary' => $summary,
            'error_notes' => $errorNotes,
        ];
    }

    /**
     * Memastikan baris header Excel mengandung seluruh kolom wajib sesuai jenis surat.
     */
    public function validateColumnHeaders(string $tempPath, string $jenisSurat): void
    {
        if (! isset(self::EXPECTED_HEADERS[$jenisSurat])) {
            throw new RuntimeException('Jenis arsip surat tidak valid.');
        }

        $headingsData = (new HeadingRowImport(1))->toArray($tempPath, 'local');
        $firstSheetHeadings = $headingsData[0][0] ?? [];

        if (! is_array($firstSheetHeadings) || $firstSheetHeadings === []) {
            throw new RuntimeException('Baris header (baris pertama) pada file Excel kosong atau lembar kerja tidak terbaca.');
        }

        $presentHeaders = [];
        foreach ($firstSheetHeadings as $heading) {
            if (is_string($heading) && trim($heading) !== '') {
                $presentHeaders[] = trim($heading);
            }
        }

        $expected = self::EXPECTED_HEADERS[$jenisSurat];
        $missingLabels = [];

        foreach ($expected as $slugKey => $displayName) {
            if (! in_array($slugKey, $presentHeaders, true)) {
                $missingLabels[] = $displayName;
            }
        }

        if ($missingLabels !== []) {
            $expectedList = implode(', ', array_values($expected));
            $missingList = implode(', ', $missingLabels);

            throw new RuntimeException(
                "Nama kolom tidak sesuai template ({$missingList} tidak ditemukan). Kolom wajib untuk {$this->getJenisLabel($jenisSurat)}: {$expectedList}."
            );
        }
    }

    private function getJenisLabel(string $jenisSurat): string
    {
        return $jenisSurat === 'surat_masuk' ? 'Surat Masuk' : 'Surat Keluar';
    }
}
