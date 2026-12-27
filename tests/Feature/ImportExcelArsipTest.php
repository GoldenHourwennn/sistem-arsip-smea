<?php

namespace Tests\Feature;

use App\Models\KategoriSurat;
use App\Models\RiwayatImport;
use App\Models\SuratKeluar;
use App\Models\SuratMasuk;
use App\Models\User;
use Illuminate\Foundation\Testing\DatabaseTransactions;
use Illuminate\Http\UploadedFile;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xls;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use Tests\TestCase;

class ImportExcelArsipTest extends TestCase
{
    use DatabaseTransactions;

    protected User $admin;

    protected User $kepsek;

    protected User $pemohon;

    protected KategoriSurat $kategori;

    /**
     * @var list<string>
     */
    private array $tempFiles = [];

    protected function setUp(): void
    {
        parent::setUp();

        $this->admin = User::factory()->create([
            'role' => 'admin',
            'is_active' => true,
        ]);

        $this->kepsek = User::factory()->create([
            'role' => 'kepala_sekolah',
            'is_active' => true,
        ]);

        $this->pemohon = User::factory()->create([
            'role' => 'pemohon',
            'is_active' => true,
        ]);

        $this->kategori = KategoriSurat::firstOrCreate(
            ['kode_kategori' => '421.5'],
            [
                'nama_kategori' => 'Sekolah Menengah Kejuruan',
                'deskripsi' => 'Klasifikasi arsip persuratan SMK',
            ]
        );
    }

    protected function tearDown(): void
    {
        foreach ($this->tempFiles as $path) {
            if (file_exists($path)) {
                @unlink($path);
            }
        }

        parent::tearDown();
    }

    private function createExcelUploadedFile(string $filename, array $rows): UploadedFile
    {
        $spreadsheet = new Spreadsheet;
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->fromArray($rows, null, 'A1');

        $tempPath = sys_get_temp_dir().DIRECTORY_SEPARATOR.uniqid('test_excel_', true).'_'.$filename;
        $writer = new Xlsx($spreadsheet);
        $writer->save($tempPath);

        $this->tempFiles[] = $tempPath;

        return new UploadedFile(
            $tempPath,
            $filename,
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            null,
            true
        );
    }

    public function test_only_admin_can_access_import_excel_feature(): void
    {
        $this->get(route('admin.import.index'))->assertRedirect(route('login'));

        $this->actingAs($this->kepsek)
            ->get(route('admin.import.index'))
            ->assertRedirect(route('kepsek.dashboard'));

        $this->actingAs($this->pemohon)
            ->get(route('admin.import.index'))
            ->assertRedirect(route('pemohon.dashboard'));

        $this->actingAs($this->admin)
            ->get(route('admin.import.index'))
            ->assertStatus(200)
            ->assertSee('Import Data Excel Arsip Surat');
    }

    public function test_admin_can_download_excel_templates(): void
    {
        $resMasuk = $this->actingAs($this->admin)
            ->get(route('admin.import.template', 'surat_masuk'));
        $resMasuk->assertStatus(200);
        $this->assertStringContainsString(
            'Template_Import_Surat_Masuk_SMKN1Subang.xlsx',
            (string) $resMasuk->headers->get('content-disposition')
        );

        $resKeluar = $this->actingAs($this->admin)
            ->get(route('admin.import.template', 'surat_keluar'));
        $resKeluar->assertStatus(200);
        $this->assertStringContainsString(
            'Template_Import_Surat_Keluar_SMKN1Subang.xlsx',
            (string) $resKeluar->headers->get('content-disposition')
        );
    }

    public function test_preview_rejects_non_excel_file_and_invalid_column_headers(): void
    {
        $invalidFile = UploadedFile::fake()->create('dokumen.pdf', 100, 'application/pdf');

        $resFormat = $this->actingAs($this->admin)
            ->post(route('admin.import.preview'), [
                'jenis_surat' => 'surat_masuk',
                'kategori_id' => $this->kategori->id,
                'file_excel' => $invalidFile,
            ]);
        $resFormat->assertSessionHasErrors('file_excel');

        $badHeaderExcel = $this->createExcelUploadedFile('bad_headers.xlsx', [
            ['Nomor Surat', 'Tanggal Surat', 'Asal', 'Perihal'],
            ['001/TEST/2026', '2026-10-01', 'Dinas', 'Undangan'],
        ]);

        $resHeader = $this->actingAs($this->admin)
            ->post(route('admin.import.preview'), [
                'jenis_surat' => 'surat_masuk',
                'kategori_id' => $this->kategori->id,
                'file_excel' => $badHeaderExcel,
            ]);
        $resHeader->assertRedirect();
        $resHeader->assertSessionHas('error');
        $this->assertStringContainsString('Nama kolom tidak sesuai template', (string) session('error'));
    }

    public function test_preview_and_import_surat_masuk_handles_valid_duplicate_and_invalid_rows(): void
    {
        $uniq = uniqid();
        $existingNomor = "SM-EXIST-{$uniq}";

        SuratMasuk::create([
            'nomor_agenda' => "SM/2026/EX{$uniq}",
            'nomor_surat' => $existingNomor,
            'tanggal_surat' => '2026-10-01',
            'tanggal_terima' => '2026-10-02',
            'pengirim' => 'Instansi Lama',
            'penerima' => 'Kepala SMKN 1 Subang',
            'perihal' => 'Surat Sudah Ada',
            'kategori_id' => $this->kategori->id,
            'file_path' => null,
            'file_name' => null,
            'file_size' => null,
            'status' => 'diterima',
            'user_id' => $this->admin->id,
        ]);

        $excelSerialDate = ExcelDate::PHPToExcel(new \DateTime('2026-10-12'));

        $excelFile = $this->createExcelUploadedFile('surat_masuk_test.xlsx', [
            ['Nomor Surat', 'Tanggal Surat', 'Tanggal Diterima', 'Asal Surat', 'Perihal', 'Keterangan'],
            // Row 2: Valid (string dates)
            ["SM-NEW-1-{$uniq}", '2026-10-10', '11/10/2026', 'Dinas Pendidikan Jabar', 'Rapat Kurikulum Merdeka', 'Catatan 1'],
            // Row 3: Valid (Excel serial date)
            ["SM-NEW-2-{$uniq}", $excelSerialDate, '2026-10-13', 'Bupati Subang', 'Undangan Upacara', ''],
            // Row 4: Duplicate against DB
            [$existingNomor, '2026-10-10', '2026-10-11', 'Instansi Baru', 'Duplikat DB', ''],
            // Row 5: Duplicate inside Excel file
            ["SM-NEW-1-{$uniq}", '2026-10-10', '2026-10-11', 'Dinas Pendidikan Jabar', 'Duplikat File', ''],
            // Row 6: Invalid empty & bad date
            ['', 'tanggal-salah', '2026-10-11', '', 'Perihal tanpa nomor', ''],
        ]);

        $previewRes = $this->actingAs($this->admin)
            ->post(route('admin.import.preview'), [
                'jenis_surat' => 'surat_masuk',
                'kategori_id' => $this->kategori->id,
                'file_excel' => $excelFile,
            ]);

        $previewRes->assertRedirect(route('admin.import.index'));
        $previewData = session('import_preview');
        $this->assertNotNull($previewData);
        $this->assertEquals(5, $previewData['summary']['total']);
        $this->assertEquals(2, $previewData['summary']['valid']);
        $this->assertEquals(2, $previewData['summary']['duplicate']);
        $this->assertEquals(1, $previewData['summary']['invalid']);

        // Execute actual import
        $importRes = $this->actingAs($this->admin)
            ->post(route('admin.import.proses'));

        $importRes->assertRedirect(route('admin.import.index'));
        $importRes->assertSessionHas('warning');
        $this->assertStringContainsString('2 data berhasil diimpor', (string) session('warning'));
        $this->assertStringContainsString('3 data gagal diimpor', (string) session('warning'));

        // Verify records saved in SuratMasuk & displayed on index page
        $this->assertDatabaseHas('surat_masuk', [
            'nomor_surat' => "SM-NEW-1-{$uniq}",
            'pengirim' => 'Dinas Pendidikan Jabar',
            'tanggal_surat' => '2026-10-10',
            'tanggal_terima' => '2026-10-11',
        ]);
        $this->assertDatabaseHas('surat_masuk', [
            'nomor_surat' => "SM-NEW-2-{$uniq}",
            'tanggal_surat' => '2026-10-12',
        ]);

        // Verify RiwayatImport created
        $this->assertDatabaseHas('riwayat_imports', [
            'nama_file' => 'surat_masuk_test.xlsx',
            'jenis_surat' => 'surat_masuk',
            'user_id' => $this->admin->id,
            'jumlah_berhasil' => 2,
            'jumlah_gagal' => 3,
        ]);

        // Verify imported records appear in Surat Masuk list
        $this->actingAs($this->admin)
            ->get(route('admin.surat-masuk.index'))
            ->assertStatus(200)
            ->assertSee("SM-NEW-1-{$uniq}")
            ->assertSee("SM-NEW-2-{$uniq}");
    }

    public function test_preview_and_import_surat_keluar_succeeds_and_displays_in_list(): void
    {
        $uniq = uniqid();
        $excelFile = $this->createExcelUploadedFile('surat_keluar_test.xlsx', [
            ['Nomor Surat', 'Tanggal Surat', 'Tujuan Surat', 'Perihal', 'Keterangan'],
            ["SK-IMP-1-{$uniq}", '2026-10-15', 'Orang Tua Siswa Kelas X', 'Undangan Pengambilan Rapor', 'Semester Ganjil'],
            ["SK-IMP-2-{$uniq}", '16/10/2026', 'PT Subang Sejahtera', 'Pengantar Siswa PKL', ''],
        ]);

        $this->actingAs($this->admin)
            ->post(route('admin.import.preview'), [
                'jenis_surat' => 'surat_keluar',
                'kategori_id' => $this->kategori->id,
                'file_excel' => $excelFile,
            ])
            ->assertRedirect(route('admin.import.index'));

        $importRes = $this->actingAs($this->admin)
            ->post(route('admin.import.proses'));

        $importRes->assertRedirect(route('admin.import.index'));
        $importRes->assertSessionHas('success');
        $this->assertStringContainsString('2 data berhasil diimpor', (string) session('success'));

        $this->assertDatabaseHas('surat_keluar', [
            'nomor_surat' => "SK-IMP-1-{$uniq}",
            'tujuan' => 'Orang Tua Siswa Kelas X',
            'status_persetujuan' => 'draft',
        ]);

        $riwayat = RiwayatImport::where('nama_file', 'surat_keluar_test.xlsx')->first();
        $this->assertNotNull($riwayat);
        $this->assertEquals(2, $riwayat->jumlah_berhasil);
        $this->assertEquals(0, $riwayat->jumlah_gagal);

        $this->actingAs($this->admin)
            ->get(route('admin.surat-keluar.index'))
            ->assertStatus(200)
            ->assertSee("SK-IMP-1-{$uniq}")
            ->assertSee("SK-IMP-2-{$uniq}");

        $this->actingAs($this->admin)
            ->get(route('admin.import.index'))
            ->assertStatus(200)
            ->assertSee('surat_keluar_test.xlsx');

        // Verify imported records open cleanly in show & edit views even without physical file_path
        $importedKeluar = SuratKeluar::where('nomor_surat', "SK-IMP-1-{$uniq}")->firstOrFail();
        $this->actingAs($this->admin)->get(route('admin.surat-keluar.show', $importedKeluar))->assertStatus(200);
        $this->actingAs($this->admin)->get(route('admin.surat-keluar.edit', $importedKeluar))->assertStatus(200);
    }

    public function test_preview_and_import_supports_legacy_xls_format(): void
    {
        $uniq = uniqid();
        $spreadsheet = new Spreadsheet;
        $spreadsheet->getActiveSheet()->fromArray([
            ['Nomor Surat', 'Tanggal Surat', 'Tanggal Diterima', 'Asal Surat', 'Perihal', 'Keterangan'],
            ["SM-XLS-{$uniq}", '2026-10-18', '2026-10-19', 'Kemendikbud', 'Edaran Kurikulum XLS', 'Format XLS'],
        ], null, 'A1');

        $tempPath = sys_get_temp_dir().DIRECTORY_SEPARATOR.uniqid('test_xls_', true).'.xls';
        (new Xls($spreadsheet))->save($tempPath);
        $this->tempFiles[] = $tempPath;

        $xlsFile = new UploadedFile($tempPath, 'arsip_lama.xls', 'application/vnd.ms-excel', null, true);

        $this->actingAs($this->admin)
            ->post(route('admin.import.preview'), [
                'jenis_surat' => 'surat_masuk',
                'kategori_id' => $this->kategori->id,
                'file_excel' => $xlsFile,
            ])
            ->assertRedirect(route('admin.import.index'));

        $this->actingAs($this->admin)
            ->post(route('admin.import.proses'))
            ->assertRedirect(route('admin.import.index'))
            ->assertSessionHas('success');

        $importedMasuk = SuratMasuk::where('nomor_surat', "SM-XLS-{$uniq}")->firstOrFail();
        $this->actingAs($this->admin)->get(route('admin.surat-masuk.show', $importedMasuk))->assertStatus(200);
        $this->actingAs($this->admin)->get(route('admin.surat-masuk.edit', $importedMasuk))->assertStatus(200);
    }
}
