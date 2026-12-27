<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

return new class extends Migration
{
    /**
     * Run the migrations.
     */
    public function up(): void
    {
        Schema::create('riwayat_imports', function (Blueprint $table) {
            $table->id();
            $table->string('nama_file', 255);
            $table->enum('jenis_surat', ['surat_masuk', 'surat_keluar'])->index();
            $table->foreignId('kategori_id')->nullable()->constrained('kategori_surat')->nullOnDelete();
            $table->foreignId('user_id')->constrained('users')->cascadeOnDelete();
            $table->unsignedInteger('total_baris')->default(0);
            $table->unsignedInteger('jumlah_berhasil')->default(0);
            $table->unsignedInteger('jumlah_gagal')->default(0);
            $table->json('catatan_error')->nullable();
            $table->timestamp('tanggal_import');
            $table->timestamps();
        });

        Schema::table('surat_masuk', function (Blueprint $table) {
            $table->string('file_path', 255)->nullable()->change();
            $table->string('file_name', 255)->nullable()->change();
            $table->unsignedBigInteger('file_size')->nullable()->change();
        });

        Schema::table('surat_keluar', function (Blueprint $table) {
            $table->string('file_path', 255)->nullable()->change();
            $table->string('file_name', 255)->nullable()->change();
            $table->unsignedBigInteger('file_size')->nullable()->change();
        });
    }

    /**
     * Reverse the migrations.
     */
    public function down(): void
    {
        Schema::dropIfExists('riwayat_imports');

        Schema::table('surat_masuk', function (Blueprint $table) {
            $table->string('file_path', 255)->nullable(false)->change();
            $table->string('file_name', 255)->nullable(false)->change();
            $table->unsignedBigInteger('file_size')->nullable(false)->change();
        });

        Schema::table('surat_keluar', function (Blueprint $table) {
            $table->string('file_path', 255)->nullable(false)->change();
            $table->string('file_name', 255)->nullable(false)->change();
            $table->unsignedBigInteger('file_size')->nullable(false)->change();
        });
    }
};
