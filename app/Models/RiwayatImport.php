<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Factories\HasFactory;
use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\BelongsTo;

class RiwayatImport extends Model
{
    use HasFactory;

    protected $table = 'riwayat_imports';

    protected $fillable = [
        'nama_file',
        'jenis_surat',
        'kategori_id',
        'user_id',
        'total_baris',
        'jumlah_berhasil',
        'jumlah_gagal',
        'catatan_error',
        'tanggal_import',
    ];

    /**
     * @return array<string, string>
     */
    protected function casts(): array
    {
        return [
            'total_baris' => 'integer',
            'jumlah_berhasil' => 'integer',
            'jumlah_gagal' => 'integer',
            'catatan_error' => 'array',
            'tanggal_import' => 'datetime',
        ];
    }

    public function user(): BelongsTo
    {
        return $this->belongsTo(User::class, 'user_id');
    }

    public function kategori(): BelongsTo
    {
        return $this->belongsTo(KategoriSurat::class, 'kategori_id');
    }

    public function getJenisSuratLabelAttribute(): string
    {
        return match ($this->jenis_surat) {
            'surat_masuk' => 'Surat Masuk',
            'surat_keluar' => 'Surat Keluar',
            default => ucfirst(str_replace('_', ' ', $this->jenis_surat)),
        };
    }
}
