<?php

namespace App\Http\Controllers;

use App\Exports\TemplateSuratKeluarExport;
use App\Exports\TemplateSuratMasukExport;
use App\Models\KategoriSurat;
use App\Models\RiwayatImport;
use App\Services\ExcelArchiveImportService;
use Illuminate\Http\RedirectResponse;
use Illuminate\Http\Request;
use Illuminate\Support\Facades\Storage;
use Illuminate\Support\Str;
use Illuminate\View\View;
use Maatwebsite\Excel\Facades\Excel;
use Symfony\Component\HttpFoundation\BinaryFileResponse;
use Throwable;

class ImportArsipController extends Controller
{
    public function __construct(
        protected ExcelArchiveImportService $importService
    ) {}

    /**
     * Tampilkan halaman Import Data Excel (Form Upload, Preview Data, dan Riwayat Import).
     */
    public function index(Request $request): View
    {
        $kategoriList = KategoriSurat::orderBy('kode_kategori')->get();
        $riwayatImports = RiwayatImport::with(['user', 'kategori'])
            ->latest('tanggal_import')
            ->paginate(10)
            ->withQueryString();

        $preview = session('import_preview');
        $previewRows = [];

        if (is_array($preview) && ! empty($preview['preview_json_path']) && Storage::disk('local')->exists($preview['preview_json_path'])) {
            $decoded = json_decode((string) Storage::disk('local')->get($preview['preview_json_path']), true);
            if (is_array($decoded)) {
                $previewRows = $decoded;
            }
        }

        return view('admin.import.index', [
            'kategoriList' => $kategoriList,
            'riwayatImports' => $riwayatImports,
            'preview' => $preview,
            'previewRows' => $previewRows,
            'selectedJenis' => old('jenis_surat', $preview['jenis_surat'] ?? $request->query('jenis', 'surat_masuk')),
        ]);
    }

    /**
     * Unduh file template Excel sesuai jenis arsip (Surat Masuk atau Surat Keluar).
     */
    public function downloadTemplate(string $jenis): BinaryFileResponse
    {
        if ($jenis === 'surat_masuk') {
            return Excel::download(
                new TemplateSuratMasukExport,
                'Template_Import_Surat_Masuk_SMKN1Subang.xlsx'
            );
        }

        if ($jenis === 'surat_keluar') {
            return Excel::download(
                new TemplateSuratKeluarExport,
                'Template_Import_Surat_Keluar_SMKN1Subang.xlsx'
            );
        }

        abort(404, 'Jenis template arsip tidak ditemukan.');
    }

    /**
     * Unggah, validasi, dan tampilkan pratinjau isi file Excel sebelum diimpor ke database.
     */
    public function preview(Request $request): RedirectResponse
    {
        $validated = $request->validate([
            'jenis_surat' => ['required', 'in:surat_masuk,surat_keluar'],
            'kategori_id' => ['required', 'exists:kategori_surat,id'],
            'file_excel' => ['required', 'file', 'mimes:xlsx,xls', 'max:10240'],
        ], [
            'jenis_surat.required' => 'Pilih jenis arsip surat terlebih dahulu.',
            'jenis_surat.in' => 'Jenis arsip hanya boleh Surat Masuk atau Surat Keluar.',
            'kategori_id.required' => 'Kategori klasifikasi default wajib dipilih.',
            'kategori_id.exists' => 'Kategori klasifikasi yang dipilih tidak valid.',
            'file_excel.required' => 'Silakan pilih file Excel (.xlsx atau .xls) untuk diunggah.',
            'file_excel.mimes' => 'Format file tidak didukung. Gunakan file Excel berekstensi .xlsx atau .xls.',
            'file_excel.max' => 'Ukuran file Excel maksimal 10 MB.',
        ]);

        $file = $request->file('file_excel');
        $extension = strtolower((string) $file->getClientOriginalExtension());

        if (! in_array($extension, ['xlsx', 'xls'], true)) {
            return back()
                ->withInput()
                ->withErrors(['file_excel' => 'Format file tidak didukung. Gunakan file Excel berformat .xlsx atau .xls.']);
        }

        $this->cleanupSessionPreviewFiles();

        $token = Str::uuid()->toString();
        $safeOriginalName = $file->getClientOriginalName();
        $tempPath = $file->storeAs('temp-imports', "{$token}.{$extension}", 'local');

        if (! $tempPath) {
            return back()->withInput()->with('error', 'Gagal menyimpan file Excel sementara di server.');
        }

        try {
            $result = $this->importService->buildPreview(
                tempPath: $tempPath,
                jenisSurat: $validated['jenis_surat'],
                kategoriId: (int) $validated['kategori_id'],
                userId: (int) auth()->id(),
            );
        } catch (Throwable $e) {
            Storage::disk('local')->delete($tempPath);

            return back()
                ->withInput()
                ->with('error', $e->getMessage());
        }

        $previewJsonPath = "temp-imports/preview_{$token}.json";
        Storage::disk('local')->put($previewJsonPath, json_encode($result['rows'], JSON_UNESCAPED_UNICODE));

        $kategori = KategoriSurat::find((int) $validated['kategori_id']);

        session([
            'import_preview' => [
                'token' => $token,
                'temp_path' => $tempPath,
                'preview_json_path' => $previewJsonPath,
                'original_filename' => $safeOriginalName,
                'jenis_surat' => $validated['jenis_surat'],
                'kategori_id' => (int) $validated['kategori_id'],
                'kategori_label' => $kategori ? "{$kategori->kode_kategori} - {$kategori->nama_kategori}" : '-',
                'summary' => $result['summary'],
            ],
        ]);

        $summary = $result['summary'];
        $pesanPreview = "Pratinjau file \"{$safeOriginalName}\" berhasil dimuat: {$summary['total']} baris terbaca ({$summary['valid']} siap diimpor, {$summary['duplicate']} duplikat, {$summary['invalid']} tidak valid).";

        return redirect()->route('admin.import.index')->with('success', $pesanPreview);
    }

    /**
     * Eksekusi penyimpanan data valid dari file Excel hasil pratinjau ke database MySQL.
     */
    public function import(Request $request): RedirectResponse
    {
        $preview = session('import_preview');

        if (! is_array($preview) || empty($preview['temp_path'])) {
            return redirect()->route('admin.import.index')
                ->with('error', 'Tidak ada data pratinjau yang siap diimpor. Silakan unggah file Excel terlebih dahulu.');
        }

        $tempPath = (string) $preview['temp_path'];
        $previewJsonPath = (string) ($preview['preview_json_path'] ?? '');
        $jenisSurat = (string) $preview['jenis_surat'];
        $kategoriId = (int) $preview['kategori_id'];
        $originalFileName = (string) $preview['original_filename'];

        try {
            $result = $this->importService->executeImport(
                tempPath: $tempPath,
                originalFileName: $originalFileName,
                jenisSurat: $jenisSurat,
                kategoriId: $kategoriId,
                userId: (int) auth()->id(),
            );
        } catch (Throwable $e) {
            return redirect()->route('admin.import.index')
                ->with('error', 'Proses import gagal: '.$e->getMessage());
        } finally {
            if ($previewJsonPath !== '' && Storage::disk('local')->exists($previewJsonPath)) {
                Storage::disk('local')->delete($previewJsonPath);
            }
            session()->forget('import_preview');
        }

        $berhasil = $result['summary']['imported'];
        $gagal = $result['summary']['failed'];
        $jenisLabel = $jenisSurat === 'surat_masuk' ? 'Surat Masuk' : 'Surat Keluar';

        if ($berhasil > 0 && $gagal === 0) {
            return redirect()->route('admin.import.index')
                ->with('success', "Import {$jenisLabel} selesai! {$berhasil} data berhasil diimpor dan 0 data gagal.");
        }

        if ($berhasil > 0 && $gagal > 0) {
            return redirect()->route('admin.import.index')
                ->with('warning', "Import {$jenisLabel} selesai dengan catatan: {$berhasil} data berhasil diimpor dan {$gagal} data gagal diimpor (duplikat atau tidak valid).");
        }

        return redirect()->route('admin.import.index')
            ->with('error', "Import {$jenisLabel} dibatalkan/gagal: 0 data berhasil diimpor dan {$gagal} data gagal divalidasi.");
    }

    /**
     * Batalkan pratinjau dan bersihkan file Excel sementara.
     */
    public function cancelPreview(): RedirectResponse
    {
        $this->cleanupSessionPreviewFiles();

        return redirect()->route('admin.import.index')
            ->with('success', 'Pratinjau data Excel telah dibersihkan.');
    }

    private function cleanupSessionPreviewFiles(): void
    {
        $oldPreview = session('import_preview');
        if (is_array($oldPreview)) {
            if (! empty($oldPreview['temp_path']) && Storage::disk('local')->exists($oldPreview['temp_path'])) {
                Storage::disk('local')->delete($oldPreview['temp_path']);
            }
            if (! empty($oldPreview['preview_json_path']) && Storage::disk('local')->exists($oldPreview['preview_json_path'])) {
                Storage::disk('local')->delete($oldPreview['preview_json_path']);
            }
        }

        session()->forget('import_preview');
    }
}
