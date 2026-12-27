<?php

namespace App\Imports;

use App\Models\SuratKeluar;
use App\Models\SuratMasuk;
use Carbon\Carbon;
use Illuminate\Support\Collection;
use Illuminate\Support\Facades\DB;
use Maatwebsite\Excel\Concerns\SkipsEmptyRows;
use Maatwebsite\Excel\Concerns\ToCollection;
use Maatwebsite\Excel\Concerns\WithChunkReading;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;
use Throwable;

class ArsipSuratImport implements SkipsEmptyRows, ToCollection, WithChunkReading, WithHeadingRow
{
    private int $currentRowNumber = 1;

    private int $nextAgendaSequence = 1;

    private string $agendaPrefix = '';

    /**
     * @var array<string, bool>
     */
    private array $existingNomorSurat = [];

    /**
     * @var array<string, int>
     */
    private array $seenInFile = [];

    /**
     * @var list<array<string, mixed>>
     */
    private array $previewRows = [];

    /**
     * @var list<array<string, mixed>>
     */
    private array $errorNotes = [];

    private int $totalRows = 0;

    private int $validCount = 0;

    private int $duplicateCount = 0;

    private int $invalidCount = 0;

    private int $importedCount = 0;

    private int $failedCount = 0;

    public function __construct(
        private readonly string $jenisSurat,
        private readonly int $kategoriId,
        private readonly int $userId,
        private readonly bool $previewOnly = true,
    ) {
        $this->preloadExistingRecords();
    }

    public function chunkSize(): int
    {
        return 500;
    }

    /**
     * @param  Collection<int, Collection<string, mixed>>  $collection
     */
    public function collection(Collection $collection): void
    {
        if ($this->previewOnly) {
            foreach ($collection as $row) {
                $this->currentRowNumber++;
                $parsed = $this->validateAndParseRow($row->toArray(), $this->currentRowNumber);
                if ($parsed === null) {
                    continue;
                }

                $this->previewRows[] = $parsed;
            }

            return;
        }

        $recordsToInsert = [];

        foreach ($collection as $row) {
            $this->currentRowNumber++;
            $parsed = $this->validateAndParseRow($row->toArray(), $this->currentRowNumber);
            if ($parsed === null) {
                continue;
            }

            if ($parsed['status'] !== 'valid') {
                $this->failedCount++;
                if (count($this->errorNotes) < 100) {
                    $this->errorNotes[] = [
                        'baris' => $parsed['row_number'],
                        'nomor_surat' => $parsed['nomor_surat'] ?: '-',
                        'alasan' => implode('; ', $parsed['errors']),
                    ];
                }

                continue;
            }

            $recordsToInsert[] = $parsed;
        }

        if ($recordsToInsert === []) {
            return;
        }

        DB::transaction(function () use ($recordsToInsert): void {
            foreach ($recordsToInsert as $item) {
                $nomorAgenda = $this->allocateNomorAgenda();

                if ($this->jenisSurat === 'surat_masuk') {
                    SuratMasuk::create([
                        'nomor_agenda' => $nomorAgenda,
                        'nomor_surat' => $item['nomor_surat'],
                        'tanggal_surat' => $item['tanggal_surat'],
                        'tanggal_terima' => $item['tanggal_diterima'],
                        'pengirim' => $item['asal_surat'],
                        'penerima' => 'Kepala SMKN 1 Subang',
                        'perihal' => $item['perihal'],
                        'isi_ringkas' => $item['keterangan'] !== '' ? $item['keterangan'] : null,
                        'kategori_id' => $this->kategoriId,
                        'file_path' => null,
                        'file_name' => null,
                        'file_size' => null,
                        'status' => 'diterima',
                        'user_id' => $this->userId,
                    ]);
                } else {
                    SuratKeluar::create([
                        'nomor_agenda' => $nomorAgenda,
                        'nomor_surat' => $item['nomor_surat'],
                        'tanggal_surat' => $item['tanggal_surat'],
                        'tujuan' => $item['tujuan_surat'],
                        'perihal' => $item['perihal'],
                        'isi_ringkas' => $item['keterangan'] !== '' ? $item['keterangan'] : null,
                        'kategori_id' => $this->kategoriId,
                        'file_path' => null,
                        'file_name' => null,
                        'file_size' => null,
                        'status_persetujuan' => 'draft',
                        'user_id' => $this->userId,
                    ]);
                }

                $this->importedCount++;
            }
        });
    }

    /**
     * @return list<array<string, mixed>>
     */
    public function getPreviewRows(): array
    {
        return $this->previewRows;
    }

    /**
     * @return array<string, int>
     */
    public function getSummary(): array
    {
        return [
            'total' => $this->totalRows,
            'valid' => $this->validCount,
            'duplicate' => $this->duplicateCount,
            'invalid' => $this->invalidCount,
            'imported' => $this->importedCount,
            'failed' => $this->failedCount,
        ];
    }

    /**
     * @return list<array<string, mixed>>
     */
    public function getErrorNotes(): array
    {
        return $this->errorNotes;
    }

    private function preloadExistingRecords(): void
    {
        $tahun = date('Y');

        if ($this->jenisSurat === 'surat_masuk') {
            $existing = SuratMasuk::query()->pluck('nomor_surat');
            $this->agendaPrefix = "SM/{$tahun}/";
            $lastSurat = SuratMasuk::withTrashed()
                ->where('nomor_agenda', 'like', "{$this->agendaPrefix}%")
                ->orderBy('id', 'desc')
                ->first();
        } else {
            $existing = SuratKeluar::query()->pluck('nomor_surat');
            $this->agendaPrefix = "SK/{$tahun}/";
            $lastSurat = SuratKeluar::withTrashed()
                ->where('nomor_agenda', 'like', "{$this->agendaPrefix}%")
                ->orderBy('id', 'desc')
                ->first();
        }

        foreach ($existing as $nomor) {
            $key = $this->normalizeNomorSurat((string) $nomor);
            if ($key !== '') {
                $this->existingNomorSurat[$key] = true;
            }
        }

        $maxSequence = 0;
        if ($lastSurat) {
            $parts = explode('/', $lastSurat->nomor_agenda);
            $maxSequence = isset($parts[2]) ? (int) $parts[2] : 0;
        }

        $this->nextAgendaSequence = $maxSequence + 1;
    }

    private function allocateNomorAgenda(): string
    {
        while (true) {
            $candidate = $this->agendaPrefix.str_pad((string) $this->nextAgendaSequence, 3, '0', STR_PAD_LEFT);
            $this->nextAgendaSequence++;

            $exists = $this->jenisSurat === 'surat_masuk'
                ? SuratMasuk::withTrashed()->where('nomor_agenda', $candidate)->exists()
                : SuratKeluar::withTrashed()->where('nomor_agenda', $candidate)->exists();

            if (! $exists) {
                return $candidate;
            }
        }
    }

    /**
     * @param  array<string, mixed>  $row
     * @return array<string, mixed>|null
     */
    private function validateAndParseRow(array $row, int $rowNumber): ?array
    {
        $nomorSurat = $this->cleanText($row['nomor_surat'] ?? null);
        $rawTanggalSurat = $row['tanggal_surat'] ?? null;
        $perihal = $this->cleanText($row['perihal'] ?? null);
        $keterangan = $this->cleanText($row['keterangan'] ?? null);

        if ($this->jenisSurat === 'surat_masuk') {
            $rawTanggalDiterima = $row['tanggal_diterima'] ?? null;
            $asalSurat = $this->cleanText($row['asal_surat'] ?? null);

            if ($this->isCompletelyEmpty([$nomorSurat, $rawTanggalSurat, $rawTanggalDiterima, $asalSurat, $perihal, $keterangan])) {
                return null;
            }

            $this->totalRows++;
            $errors = [];

            if ($nomorSurat === '') {
                $errors[] = 'Nomor Surat kosong';
            } elseif (mb_strlen($nomorSurat) > 100) {
                $errors[] = 'Nomor Surat melebihi 100 karakter';
            }

            $tanggalSurat = $this->parseExcelDate($rawTanggalSurat);
            if ($this->isValueEmpty($rawTanggalSurat)) {
                $errors[] = 'Tanggal Surat kosong';
            } elseif ($tanggalSurat === null) {
                $errors[] = 'Format Tanggal Surat tidak valid (gunakan YYYY-MM-DD atau DD/MM/YYYY)';
            }

            $tanggalDiterima = $this->parseExcelDate($rawTanggalDiterima);
            if ($this->isValueEmpty($rawTanggalDiterima)) {
                $errors[] = 'Tanggal Diterima kosong';
            } elseif ($tanggalDiterima === null) {
                $errors[] = 'Format Tanggal Diterima tidak valid (gunakan YYYY-MM-DD atau DD/MM/YYYY)';
            }

            if ($asalSurat === '') {
                $errors[] = 'Asal Surat kosong';
            } elseif (mb_strlen($asalSurat) > 255) {
                $errors[] = 'Asal Surat melebihi 255 karakter';
            }

            if ($perihal === '') {
                $errors[] = 'Perihal kosong';
            } elseif (mb_strlen($perihal) > 255) {
                $errors[] = 'Perihal melebihi 255 karakter';
            }

            $isDuplicate = $this->checkDuplicate($nomorSurat, $rowNumber, $errors);
            $status = $this->resolveRowStatus($errors, $isDuplicate);

            return [
                'row_number' => $rowNumber,
                'nomor_surat' => $nomorSurat,
                'tanggal_surat_raw' => $this->formatRawValue($rawTanggalSurat),
                'tanggal_surat' => $tanggalSurat,
                'tanggal_diterima_raw' => $this->formatRawValue($rawTanggalDiterima),
                'tanggal_diterima' => $tanggalDiterima,
                'asal_surat' => $asalSurat,
                'perihal' => $perihal,
                'keterangan' => $keterangan,
                'status' => $status,
                'errors' => $errors,
            ];
        }

        $tujuanSurat = $this->cleanText($row['tujuan_surat'] ?? null);

        if ($this->isCompletelyEmpty([$nomorSurat, $rawTanggalSurat, $tujuanSurat, $perihal, $keterangan])) {
            return null;
        }

        $this->totalRows++;
        $errors = [];

        if ($nomorSurat === '') {
            $errors[] = 'Nomor Surat kosong';
        } elseif (mb_strlen($nomorSurat) > 100) {
            $errors[] = 'Nomor Surat melebihi 100 karakter';
        }

        $tanggalSurat = $this->parseExcelDate($rawTanggalSurat);
        if ($this->isValueEmpty($rawTanggalSurat)) {
            $errors[] = 'Tanggal Surat kosong';
        } elseif ($tanggalSurat === null) {
            $errors[] = 'Format Tanggal Surat tidak valid (gunakan YYYY-MM-DD atau DD/MM/YYYY)';
        }

        if ($tujuanSurat === '') {
            $errors[] = 'Tujuan Surat kosong';
        } elseif (mb_strlen($tujuanSurat) > 255) {
            $errors[] = 'Tujuan Surat melebihi 255 karakter';
        }

        if ($perihal === '') {
            $errors[] = 'Perihal kosong';
        } elseif (mb_strlen($perihal) > 255) {
            $errors[] = 'Perihal melebihi 255 karakter';
        }

        $isDuplicate = $this->checkDuplicate($nomorSurat, $rowNumber, $errors);
        $status = $this->resolveRowStatus($errors, $isDuplicate);

        return [
            'row_number' => $rowNumber,
            'nomor_surat' => $nomorSurat,
            'tanggal_surat_raw' => $this->formatRawValue($rawTanggalSurat),
            'tanggal_surat' => $tanggalSurat,
            'tujuan_surat' => $tujuanSurat,
            'perihal' => $perihal,
            'keterangan' => $keterangan,
            'status' => $status,
            'errors' => $errors,
        ];
    }

    /**
     * @param  list<string>  $errors
     */
    private function checkDuplicate(string $nomorSurat, int $rowNumber, array &$errors): bool
    {
        $normalized = $this->normalizeNomorSurat($nomorSurat);
        if ($normalized === '') {
            return false;
        }

        $isDuplicate = false;

        if (isset($this->existingNomorSurat[$normalized])) {
            $errors[] = 'Nomor Surat sudah terdaftar di database';
            $isDuplicate = true;
        } elseif (isset($this->seenInFile[$normalized])) {
            $firstRow = $this->seenInFile[$normalized];
            $errors[] = "Duplikat Nomor Surat di dalam file Excel (sama dengan baris {$firstRow})";
            $isDuplicate = true;
        } else {
            $this->seenInFile[$normalized] = $rowNumber;
        }

        return $isDuplicate;
    }

    /**
     * @param  list<string>  $errors
     */
    private function resolveRowStatus(array $errors, bool $isDuplicate): string
    {
        if ($errors === []) {
            $this->validCount++;

            return 'valid';
        }

        if ($isDuplicate && count($errors) === 1) {
            $this->duplicateCount++;

            return 'duplicate';
        }

        if ($isDuplicate) {
            $this->duplicateCount++;
        } else {
            $this->invalidCount++;
        }

        return $isDuplicate ? 'duplicate' : 'invalid';
    }

    private function parseExcelDate(mixed $value): ?string
    {
        if ($this->isValueEmpty($value)) {
            return null;
        }

        if (is_numeric($value)) {
            $floatVal = (float) $value;
            if ($floatVal <= 0) {
                return null;
            }

            try {
                return ExcelDate::excelToDateTimeObject($floatVal)->format('Y-m-d');
            } catch (Throwable) {
                return null;
            }
        }

        $dateStr = trim((string) $value);
        $formats = ['Y-m-d', 'd/m/Y', 'd-m-Y', 'Y/m/d', 'd.m.Y'];

        foreach ($formats as $format) {
            try {
                $parsed = Carbon::createFromFormat('!'.$format, $dateStr);
                if ($parsed !== false && $parsed->format($format) === $dateStr) {
                    return $parsed->format('Y-m-d');
                }
            } catch (Throwable) {
                continue;
            }
        }

        return null;
    }

    private function cleanText(mixed $value): string
    {
        if ($value === null) {
            return '';
        }

        return trim((string) $value);
    }

    private function formatRawValue(mixed $value): string
    {
        if ($this->isValueEmpty($value)) {
            return '';
        }

        if (is_numeric($value)) {
            $parsed = $this->parseExcelDate($value);

            return $parsed ?? (string) $value;
        }

        return trim((string) $value);
    }

    private function isValueEmpty(mixed $value): bool
    {
        return $value === null || trim((string) $value) === '';
    }

    /**
     * @param  list<mixed>  $values
     */
    private function isCompletelyEmpty(array $values): bool
    {
        foreach ($values as $value) {
            if (! $this->isValueEmpty($value)) {
                return false;
            }
        }

        return true;
    }

    private function normalizeNomorSurat(string $nomorSurat): string
    {
        return mb_strtolower(preg_replace('/\s+/', ' ', trim($nomorSurat)) ?? '');
    }
}
