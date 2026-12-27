@extends('layouts.admin')

@section('title', 'Import Data Excel')

@section('content')
<div class="space-y-6">

    <!-- Header -->
    <x-page-header
        badge="Pengelolaan Arsip • Migrasi Excel"
        title="Import Data Excel Arsip Surat"
        description="Unggah catatan arsip Surat Masuk atau Surat Keluar dari Microsoft Excel (.xlsx / .xls), lakukan pratinjau dan validasi otomatis sebelum disimpan ke sistem."
    >
        <x-slot:actions>
            <a href="{{ route('admin.surat-masuk.index') }}" class="inline-flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-semibold transition-colors">
                <svg class="w-4 h-4 text-blue-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M20 13V6a2 2 0 00-2-2H6a2 2 0 00-2 2v7m16 0v5a2 2 0 01-2 2H6a2 2 0 01-2-2v-5m16 0h-2.586a1 1 0 00-.707.293l-2.414 2.414a1 1 0 01-.707.293h-3.172a1 1 0 01-.707-.293l-2.414-2.414A1 1 0 006.586 13H4"/></svg>
                <span>Daftar Surat Masuk</span>
            </a>
            <a href="{{ route('admin.surat-keluar.index') }}" class="inline-flex items-center gap-1.5 px-3.5 py-2 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-xl text-xs font-semibold transition-colors">
                <svg class="w-4 h-4 text-indigo-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 19l9 2-9-18-9 18 9-2zm0 0v-8"/></svg>
                <span>Daftar Surat Keluar</span>
            </a>
        </x-slot:actions>
    </x-page-header>

    <!-- Inline Status Banner -->
    @if(session('success') || session('warning') || session('error'))
        @php
            $alertType = session('error') ? 'error' : (session('warning') ? 'warning' : 'success');
            $alertMessage = session('error') ?? session('warning') ?? session('success');
            $alertStyles = match($alertType) {
                'error' => 'bg-rose-50 border-rose-200 text-rose-900',
                'warning' => 'bg-amber-50 border-amber-200 text-amber-900',
                default => 'bg-emerald-50 border-emerald-200 text-emerald-900',
            };
        @endphp
        <div class="p-4 rounded-2xl border {{ $alertStyles }} flex items-start gap-3 shadow-2xs">
            <div class="shrink-0 mt-0.5">
                @if($alertType === 'error')
                    <svg class="w-5 h-5 text-rose-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 8v4m0 4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>
                @elseif($alertType === 'warning')
                    <svg class="w-5 h-5 text-amber-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"/></svg>
                @else
                    <svg class="w-5 h-5 text-emerald-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>
                @endif
            </div>
            <div class="text-xs sm:text-sm font-medium leading-relaxed">
                {{ $alertMessage }}
            </div>
        </div>
    @endif

    <!-- Upload Form & Download Template Section -->
    <div class="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">

        <!-- Left: Upload & Preview Form (7 Cols) -->
        <div class="lg:col-span-7 bg-white rounded-2xl border border-slate-200/80 shadow-xs overflow-hidden">
            <div class="px-6 py-4 bg-slate-50/80 border-b border-slate-200/80 flex items-center justify-between">
                <h2 class="text-xs font-bold uppercase tracking-wider text-slate-700 flex items-center gap-2">
                    <svg class="w-4 h-4 text-blue-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12"/></svg>
                    <span>1. Unggah File Excel untuk Pratinjau</span>
                </h2>
                <span class="text-[11px] font-semibold text-slate-500">Format: .xlsx / .xls</span>
            </div>

            <form action="{{ route('admin.import.preview') }}" method="POST" enctype="multipart/form-data" class="p-6 space-y-5">
                @csrf

                <!-- Pilihan Jenis Arsip -->
                <div>
                    <label class="block text-xs font-semibold text-slate-700 mb-2">
                        Pilih Jenis Arsip Surat <span class="text-rose-500">*</span>
                    </label>
                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
                        <label class="relative flex items-start gap-3 p-3.5 rounded-xl border cursor-pointer transition-all {{ $selectedJenis === 'surat_masuk' ? 'border-blue-500 bg-blue-50/50 ring-1 ring-blue-500' : 'border-slate-200 hover:border-slate-300' }}" id="labelJenisMasuk">
                            <input
                                type="radio"
                                name="jenis_surat"
                                value="surat_masuk"
                                class="mt-0.5 text-blue-600 focus:ring-blue-500"
                                {{ $selectedJenis === 'surat_masuk' ? 'checked' : '' }}
                                onchange="updateJenisGuide('surat_masuk')"
                            >
                            <div>
                                <span class="block text-xs font-bold text-slate-900">Surat Masuk</span>
                                <span class="block text-[11px] text-slate-500 mt-0.5">Impor ke daftar arsip surat masuk</span>
                            </div>
                        </label>

                        <label class="relative flex items-start gap-3 p-3.5 rounded-xl border cursor-pointer transition-all {{ $selectedJenis === 'surat_keluar' ? 'border-blue-500 bg-blue-50/50 ring-1 ring-blue-500' : 'border-slate-200 hover:border-slate-300' }}" id="labelJenisKeluar">
                            <input
                                type="radio"
                                name="jenis_surat"
                                value="surat_keluar"
                                class="mt-0.5 text-blue-600 focus:ring-blue-500"
                                {{ $selectedJenis === 'surat_keluar' ? 'checked' : '' }}
                                onchange="updateJenisGuide('surat_keluar')"
                            >
                            <div>
                                <span class="block text-xs font-bold text-slate-900">Surat Keluar</span>
                                <span class="block text-[11px] text-slate-500 mt-0.5">Impor ke daftar arsip surat keluar</span>
                            </div>
                        </label>
                    </div>
                    @error('jenis_surat')
                        <p class="text-[11px] text-rose-500 mt-1">{{ $message }}</p>
                    @enderror
                </div>

                <!-- Pilihan Kategori Klasifikasi Default -->
                <div>
                    <label for="kategori_id" class="block text-xs font-semibold text-slate-700 mb-1.5">
                        Kategori Klasifikasi Arsip <span class="text-rose-500">*</span>
                    </label>
                    <select
                        id="kategori_id"
                        name="kategori_id"
                        required
                        class="w-full px-3.5 py-2.5 text-xs sm:text-sm rounded-xl border {{ $errors->has('kategori_id') ? 'border-rose-400 bg-rose-50/30' : 'border-slate-200' }} focus:outline-none focus:border-blue-500 focus:ring-1 focus:ring-blue-500 text-slate-700"
                    >
                        @foreach($kategoriList as $kat)
                            <option value="{{ $kat->id }}" {{ (string) old('kategori_id', $preview['kategori_id'] ?? '') === (string) $kat->id ? 'selected' : '' }}>
                                {{ $kat->kode_kategori }} - {{ $kat->nama_kategori }}
                            </option>
                        @endforeach
                    </select>
                    <p class="text-[11px] text-slate-400 mt-1">Seluruh baris data yang diimpor dari file ini akan diklasifikasikan ke kategori terpilih.</p>
                    @error('kategori_id')
                        <p class="text-[11px] text-rose-500 mt-1">{{ $message }}</p>
                    @enderror
                </div>

                <!-- Upload Dropzone -->
                <div>
                    <label for="file_excel" class="block text-xs font-semibold text-slate-700 mb-1.5">
                        File Excel (.xlsx / .xls) <span class="text-rose-500">*</span>
                    </label>
                    <div class="border-2 border-dashed {{ $errors->has('file_excel') ? 'border-rose-400 bg-rose-50/20' : 'border-slate-200 bg-slate-50/60' }} hover:border-blue-400 transition-colors rounded-2xl p-6 text-center relative">
                        <input
                            type="file"
                            id="file_excel"
                            name="file_excel"
                            accept=".xlsx,.xls"
                            required
                            onchange="handleExcelSelect(this)"
                            class="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
                        >
                        <div id="excelDropDefault" class="space-y-1.5">
                            <div class="w-11 h-11 rounded-xl bg-emerald-100 text-emerald-700 flex items-center justify-center mx-auto">
                                <svg class="w-6 h-6" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                            </div>
                            <p class="text-xs sm:text-sm text-slate-700">
                                <span class="font-bold text-blue-600">Pilih file Excel</span> atau seret berkas ke area ini
                            </p>
                            <p class="text-[11px] text-slate-400">Hanya mendukung format Microsoft Excel .xlsx atau .xls (Maksimal 10 MB)</p>
                        </div>

                        <div id="excelDropSelected" class="hidden space-y-1">
                            <div class="w-11 h-11 rounded-xl bg-blue-100 text-blue-700 flex items-center justify-center mx-auto">
                                <svg class="w-6 h-6" fill="currentColor" viewBox="0 0 20 20"><path fill-rule="evenodd" d="M10 18a8 8 0 100-16 8 8 0 000 16zm3.707-9.293a1 1 0 00-1.414-1.414L9 10.586 7.707 9.293a1 1 0 00-1.414 1.414l2 2a1 1 0 001.414 0l4-4z" clip-rule="evenodd"/></svg>
                            </div>
                            <p id="excelFileName" class="text-xs font-bold text-slate-900 font-mono"></p>
                            <p id="excelFileSize" class="text-[11px] text-slate-500"></p>
                        </div>
                    </div>
                    @error('file_excel')
                        <p class="text-[11px] text-rose-500 mt-1">{{ $message }}</p>
                    @enderror
                </div>

                <!-- Submit Preview Button -->
                <div class="flex items-center justify-end pt-2 border-t border-slate-100">
                    <button
                        type="submit"
                        class="inline-flex items-center gap-2 px-5 py-2.5 bg-blue-600 hover:bg-blue-700 text-white rounded-xl text-xs sm:text-sm font-semibold transition-all shadow-sm shadow-blue-500/20 cursor-pointer"
                    >
                        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z"/><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M2.458 12C3.732 7.943 7.523 5 12 5c4.478 0 8.268 2.943 9.542 7-1.274 4.057-5.064 7-9.542 7-4.477 0-8.268-2.943-9.542-7z"/></svg>
                        <span>Preview Data Excel</span>
                    </button>
                </div>
            </form>
        </div>

        <!-- Right: Download Template & Validation Info (5 Cols) -->
        <div class="lg:col-span-5 space-y-5">

            <!-- Card Download Template -->
            <div class="bg-white rounded-2xl border border-slate-200/80 shadow-xs overflow-hidden">
                <div class="px-6 py-4 bg-slate-50/80 border-b border-slate-200/80">
                    <h2 class="text-xs font-bold uppercase tracking-wider text-slate-700 flex items-center gap-2">
                        <svg class="w-4 h-4 text-emerald-600" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/></svg>
                        <span>Download Template Excel</span>
                    </h2>
                </div>

                <div class="p-5 space-y-3">
                    <p class="text-xs text-slate-500 leading-relaxed">
                        Unduh template resmi agar nama kolom header dan format tanggal sesuai dengan validasi sistem:
                    </p>

                    <div class="grid grid-cols-1 gap-2.5">
                        <a
                            href="{{ route('admin.import.template', 'surat_masuk') }}"
                            class="flex items-center justify-between px-4 py-3 rounded-xl bg-blue-50/70 hover:bg-blue-100/80 border border-blue-200 text-blue-900 transition-colors group"
                        >
                            <div class="flex items-center gap-3">
                                <span class="w-8 h-8 rounded-lg bg-blue-600 text-white flex items-center justify-center shrink-0">
                                    <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                </span>
                                <div>
                                    <span class="block text-xs font-bold">Template Surat Masuk (.xlsx)</span>
                                    <span class="block text-[10px] text-blue-700/80">6 Kolom: Nomor, Tgl Surat, Tgl Diterima, Asal, Perihal, Keterangan</span>
                                </div>
                            </div>
                            <span class="text-[11px] font-semibold text-blue-700 group-hover:translate-x-0.5 transition-transform">Unduh</span>
                        </a>

                        <a
                            href="{{ route('admin.import.template', 'surat_keluar') }}"
                            class="flex items-center justify-between px-4 py-3 rounded-xl bg-emerald-50/70 hover:bg-emerald-100/80 border border-emerald-200 text-emerald-900 transition-colors group"
                        >
                            <div class="flex items-center gap-3">
                                <span class="w-8 h-8 rounded-lg bg-emerald-600 text-white flex items-center justify-center shrink-0">
                                    <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                </span>
                                <div>
                                    <span class="block text-xs font-bold">Template Surat Keluar (.xlsx)</span>
                                    <span class="block text-[10px] text-emerald-700/80">5 Kolom: Nomor, Tgl Surat, Tujuan, Perihal, Keterangan</span>
                                </div>
                            </div>
                            <span class="text-[11px] font-semibold text-emerald-700 group-hover:translate-x-0.5 transition-transform">Unduh</span>
                        </a>
                    </div>
                </div>
            </div>

            <!-- Card Panduan Struktur Kolom -->
            <div class="bg-white rounded-2xl border border-slate-200/80 shadow-xs p-5 space-y-3">
                <h3 class="text-xs font-bold uppercase tracking-wider text-slate-700">Struktur Kolom & Ketentuan Validasi</h3>

                <div id="guideSuratMasuk" class="{{ $selectedJenis === 'surat_masuk' ? '' : 'hidden' }} space-y-2 text-xs">
                    <p class="font-semibold text-blue-900">Kolom Wajib Surat Masuk:</p>
                    <div class="flex flex-wrap gap-1.5">
                        @foreach(['Nomor Surat', 'Tanggal Surat', 'Tanggal Diterima', 'Asal Surat', 'Perihal', 'Keterangan'] as $col)
                            <span class="px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 font-mono text-[11px] text-slate-700">{{ $col }}</span>
                        @endforeach
                    </div>
                </div>

                <div id="guideSuratKeluar" class="{{ $selectedJenis === 'surat_keluar' ? '' : 'hidden' }} space-y-2 text-xs">
                    <p class="font-semibold text-emerald-900">Kolom Wajib Surat Keluar:</p>
                    <div class="flex flex-wrap gap-1.5">
                        @foreach(['Nomor Surat', 'Tanggal Surat', 'Tujuan Surat', 'Perihal', 'Keterangan'] as $col)
                            <span class="px-2 py-0.5 rounded-md bg-slate-100 border border-slate-200 font-mono text-[11px] text-slate-700">{{ $col }}</span>
                        @endforeach
                    </div>
                </div>

                <ul class="text-[11px] text-slate-500 space-y-1 list-disc list-inside pt-2 border-t border-slate-100">
                    <li>Format tanggal mendukung <code>YYYY-MM-DD</code>, <code>DD/MM/YYYY</code>, atau sel tanggal Excel.</li>
                    <li>Kolom <span class="font-semibold text-slate-700">Keterangan</span> bersifat opsional (boleh dikosongkan).</li>
                    <li>Data dengan Nomor Surat ganda (sudah ada di database atau berulang di file) otomatis ditolak agar tidak terjadi duplikasi.</li>
                </ul>
            </div>
        </div>
    </div>

    <!-- Preview Data Section -->
    @if(is_array($preview) && count($previewRows) > 0)
        @php
            $summary = $preview['summary'];
            $isMasuk = $preview['jenis_surat'] === 'surat_masuk';
        @endphp
        <div class="bg-white rounded-2xl border border-blue-200 shadow-sm overflow-hidden">
            <!-- Preview Header -->
            <div class="px-6 py-4 bg-blue-50/70 border-b border-blue-200/80 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                <div>
                    <div class="flex flex-wrap items-center gap-2">
                        <span class="px-2.5 py-0.5 rounded-full text-[10px] font-bold uppercase tracking-wider bg-blue-600 text-white">
                            2. Pratinjau Data Excel
                        </span>
                        <span class="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-white text-slate-700 border border-slate-200">
                            {{ $isMasuk ? 'Surat Masuk' : 'Surat Keluar' }}
                        </span>
                        <span class="px-2.5 py-0.5 rounded-full text-[11px] font-medium bg-white text-slate-600 border border-slate-200">
                            Kategori: {{ $preview['kategori_label'] }}
                        </span>
                    </div>
                    <p class="text-xs text-slate-600 mt-1.5 font-mono">
                        File: <strong>{{ $preview['original_filename'] }}</strong>
                    </p>
                </div>

                <!-- Summary Counters -->
                <div class="flex flex-wrap items-center gap-2 text-xs">
                    <span class="px-3 py-1.5 rounded-xl bg-white border border-slate-200 font-semibold text-slate-700">
                        Total: {{ number_format($summary['total']) }}
                    </span>
                    <span class="px-3 py-1.5 rounded-xl bg-emerald-50 border border-emerald-200 font-semibold text-emerald-700">
                        Valid: {{ number_format($summary['valid']) }}
                    </span>
                    <span class="px-3 py-1.5 rounded-xl bg-amber-50 border border-amber-200 font-semibold text-amber-800">
                        Duplikat: {{ number_format($summary['duplicate']) }}
                    </span>
                    <span class="px-3 py-1.5 rounded-xl bg-rose-50 border border-rose-200 font-semibold text-rose-700">
                        Tidak Valid: {{ number_format($summary['invalid']) }}
                    </span>
                </div>
            </div>

            <!-- Filter Bar -->
            <div class="px-6 py-3 bg-slate-50/70 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-3">
                <div class="flex items-center gap-2 text-xs">
                    <button type="button" onclick="filterPreviewRows('all', this)" class="preview-filter-btn px-3 py-1.5 rounded-lg font-semibold bg-slate-900 text-white cursor-pointer">
                        Semua ({{ $summary['total'] }})
                    </button>
                    <button type="button" onclick="filterPreviewRows('valid', this)" class="preview-filter-btn px-3 py-1.5 rounded-lg font-semibold bg-white border border-slate-200 text-slate-600 hover:bg-slate-100 cursor-pointer">
                        Siap Diimpor ({{ $summary['valid'] }})
                    </button>
                    <button type="button" onclick="filterPreviewRows('error', this)" class="preview-filter-btn px-3 py-1.5 rounded-lg font-semibold bg-white border border-slate-200 text-slate-600 hover:bg-slate-100 cursor-pointer">
                        Bermasalah ({{ $summary['duplicate'] + $summary['invalid'] }})
                    </button>
                </div>

                <span class="text-[11px] text-slate-500">
                    Hanya baris berstatus <strong>Valid</strong> yang akan disimpan ke database MySQL.
                </span>
            </div>

            <!-- Preview Table -->
            <div class="max-h-[460px] overflow-auto">
                <table class="w-full text-left border-collapse">
                    <thead class="sticky top-0 z-10 bg-slate-100 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wider text-slate-600">
                        <tr>
                            <th class="py-3 px-4">Baris</th>
                            <th class="py-3 px-4">Nomor Surat</th>
                            <th class="py-3 px-4">Tanggal Surat</th>
                            @if($isMasuk)
                                <th class="py-3 px-4">Tanggal Diterima</th>
                                <th class="py-3 px-4">Asal Surat</th>
                            @else
                                <th class="py-3 px-4">Tujuan Surat</th>
                            @endif
                            <th class="py-3 px-4">Perihal</th>
                            <th class="py-3 px-4">Keterangan</th>
                            <th class="py-3 px-4">Status Validasi</th>
                        </tr>
                    </thead>
                    <tbody class="divide-y divide-slate-100 text-xs">
                        @foreach($previewRows as $row)
                            @php
                                $rowGroup = $row['status'] === 'valid' ? 'valid' : 'error';
                                $rowBg = match($row['status']) {
                                    'duplicate' => 'bg-amber-50/40',
                                    'invalid' => 'bg-rose-50/40',
                                    default => 'hover:bg-slate-50/70',
                                };
                            @endphp
                            <tr class="preview-row {{ $rowBg }}" data-status-group="{{ $rowGroup }}">
                                <td class="py-3 px-4 font-mono text-slate-500 whitespace-nowrap">#{{ $row['row_number'] }}</td>
                                <td class="py-3 px-4 font-semibold text-slate-900 whitespace-nowrap">{{ $row['nomor_surat'] ?: '-' }}</td>
                                <td class="py-3 px-4 whitespace-nowrap font-mono text-slate-700">
                                    {{ $row['tanggal_surat'] ?? ($row['tanggal_surat_raw'] ?: '-') }}
                                </td>
                                @if($isMasuk)
                                    <td class="py-3 px-4 whitespace-nowrap font-mono text-slate-700">
                                        {{ $row['tanggal_diterima'] ?? ($row['tanggal_diterima_raw'] ?: '-') }}
                                    </td>
                                    <td class="py-3 px-4 text-slate-700 max-w-[200px]">{{ $row['asal_surat'] ?: '-' }}</td>
                                @else
                                    <td class="py-3 px-4 text-slate-700 max-w-[200px]">{{ $row['tujuan_surat'] ?: '-' }}</td>
                                @endif
                                <td class="py-3 px-4 text-slate-800 max-w-[240px]">{{ $row['perihal'] ?: '-' }}</td>
                                <td class="py-3 px-4 text-slate-500 max-w-[200px]">{{ $row['keterangan'] !== '' ? $row['keterangan'] : '-' }}</td>
                                <td class="py-3 px-4 align-top">
                                    @if($row['status'] === 'valid')
                                        <span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200">
                                            <span class="w-1.5 h-1.5 rounded-full bg-emerald-500"></span>
                                            Valid
                                        </span>
                                    @elseif($row['status'] === 'duplicate')
                                        <span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-800 border border-amber-200">
                                            <span class="w-1.5 h-1.5 rounded-full bg-amber-500"></span>
                                            Duplikat
                                        </span>
                                        <p class="text-[10px] text-amber-800 mt-1 leading-snug">{{ implode('; ', $row['errors']) }}</p>
                                    @else
                                        <span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-rose-50 text-rose-700 border border-rose-200">
                                            <span class="w-1.5 h-1.5 rounded-full bg-rose-500"></span>
                                            Tidak Valid
                                        </span>
                                        <p class="text-[10px] text-rose-700 mt-1 leading-snug">{{ implode('; ', $row['errors']) }}</p>
                                    @endif
                                </td>
                            </tr>
                        @endforeach
                    </tbody>
                </table>
            </div>

            <!-- Preview Action Footer -->
            <div class="px-6 py-4 bg-slate-50 border-t border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                <form action="{{ route('admin.import.batal') }}" method="POST">
                    @csrf
                    @method('DELETE')
                    <button type="submit" class="px-4 py-2 bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl text-xs font-semibold transition-colors cursor-pointer">
                        Batalkan Pratinjau
                    </button>
                </form>

                <form action="{{ route('admin.import.proses') }}" method="POST">
                    @csrf
                    <button
                        type="submit"
                        {{ $summary['valid'] === 0 ? 'disabled' : '' }}
                        class="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-xs sm:text-sm font-bold transition-all shadow-sm {{ $summary['valid'] > 0 ? 'bg-emerald-600 hover:bg-emerald-700 text-white cursor-pointer' : 'bg-slate-200 text-slate-400 cursor-not-allowed' }}"
                    >
                        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M5 13l4 4L19 7"/></svg>
                        <span>Import Data ({{ number_format($summary['valid']) }} Data Valid)</span>
                    </button>
                </form>
            </div>
        </div>
    @endif

    <!-- Riwayat Import Section -->
    <div class="bg-white rounded-2xl border border-slate-200/80 shadow-xs overflow-hidden">
        <div class="px-6 py-4 bg-slate-50/80 border-b border-slate-200/80 flex items-center justify-between">
            <div>
                <h2 class="text-xs font-bold uppercase tracking-wider text-slate-700 flex items-center gap-2">
                    <svg class="w-4 h-4 text-slate-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>
                    <span>Riwayat Import Data Excel</span>
                </h2>
                <p class="text-[11px] text-slate-400 mt-0.5">Rekap aktivitas import arsip surat masuk dan surat keluar yang dilakukan petugas.</p>
            </div>
            <span class="text-xs font-semibold text-slate-500">Total: {{ $riwayatImports->total() }}</span>
        </div>

        <div class="overflow-x-auto">
            <table class="w-full text-left border-collapse">
                <thead>
                    <tr class="bg-slate-50/75 border-b border-slate-200 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                        <th class="py-3.5 px-4">Tanggal Import</th>
                        <th class="py-3.5 px-4">Nama File</th>
                        <th class="py-3.5 px-4">Jenis Surat</th>
                        <th class="py-3.5 px-4">Nama Petugas</th>
                        <th class="py-3.5 px-4 text-center">Berhasil</th>
                        <th class="py-3.5 px-4 text-center">Gagal</th>
                        <th class="py-3.5 px-4 text-right">Detail</th>
                    </tr>
                </thead>
                <tbody class="divide-y divide-slate-100 text-xs">
                    @forelse($riwayatImports as $riwayat)
                        <tr class="hover:bg-slate-50/60 transition-colors">
                            <td class="py-3.5 px-4 whitespace-nowrap text-slate-600">
                                <span class="font-medium text-slate-800 block">{{ $riwayat->tanggal_import->isoFormat('D MMM Y') }}</span>
                                <span class="text-[10px] text-slate-400 font-mono">{{ $riwayat->tanggal_import->format('H:i:s') }} WIB</span>
                            </td>
                            <td class="py-3.5 px-4">
                                <span class="font-mono font-semibold text-slate-800 break-all">{{ $riwayat->nama_file }}</span>
                                @if($riwayat->kategori)
                                    <span class="block text-[10px] text-slate-400 mt-0.5">
                                        Kategori: {{ $riwayat->kategori->kode_kategori }} - {{ $riwayat->kategori->nama_kategori }}
                                    </span>
                                @endif
                            </td>
                            <td class="py-3.5 px-4 whitespace-nowrap">
                                @if($riwayat->jenis_surat === 'surat_masuk')
                                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-blue-50 text-blue-700 border border-blue-200">
                                        Surat Masuk
                                    </span>
                                @else
                                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200">
                                        Surat Keluar
                                    </span>
                                @endif
                            </td>
                            <td class="py-3.5 px-4 whitespace-nowrap text-slate-700 font-medium">
                                {{ $riwayat->user->name ?? '-' }}
                            </td>
                            <td class="py-3.5 px-4 text-center whitespace-nowrap">
                                <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-emerald-50 text-emerald-700 border border-emerald-200">
                                    {{ number_format($riwayat->jumlah_berhasil) }}
                                </span>
                            </td>
                            <td class="py-3.5 px-4 text-center whitespace-nowrap">
                                @if($riwayat->jumlah_gagal > 0)
                                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-rose-50 text-rose-700 border border-rose-200">
                                        {{ number_format($riwayat->jumlah_gagal) }}
                                    </span>
                                @else
                                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-slate-100 text-slate-500">
                                        0
                                    </span>
                                @endif
                            </td>
                            <td class="py-3.5 px-4 text-right whitespace-nowrap">
                                @if(!empty($riwayat->catatan_error))
                                    <button
                                        type="button"
                                        onclick="toggleErrorDetail({{ $riwayat->id }})"
                                        class="px-2.5 py-1 bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 rounded-lg text-[11px] font-semibold transition-colors cursor-pointer"
                                    >
                                        Lihat Kendala
                                    </button>
                                @else
                                    <span class="text-[11px] text-emerald-600 font-medium">Lengkap</span>
                                @endif
                            </td>
                        </tr>
                        @if(!empty($riwayat->catatan_error))
                            <tr id="errorDetailRow-{{ $riwayat->id }}" class="hidden bg-rose-50/40">
                                <td colspan="7" class="px-6 py-3">
                                    <p class="text-[11px] font-bold text-rose-800 mb-1.5">Rincian Baris yang Gagal Diimpor:</p>
                                    <ul class="space-y-1 text-[11px] text-rose-700 list-disc list-inside max-h-40 overflow-y-auto">
                                        @foreach($riwayat->catatan_error as $err)
                                            <li>
                                                <span class="font-mono font-semibold">Baris #{{ $err['baris'] ?? '-' }}</span>
                                                ({{ $err['nomor_surat'] ?? '-' }}):
                                                {{ $err['alasan'] ?? '-' }}
                                            </li>
                                        @endforeach
                                    </ul>
                                </td>
                            </tr>
                        @endif
                    @empty
                        <tr>
                            <td colspan="7" class="py-10 px-4 text-center text-slate-400 text-xs">
                                Belum ada riwayat import data Excel.
                            </td>
                        </tr>
                    @endforelse
                </tbody>
            </table>
        </div>

        @if($riwayatImports->hasPages())
            <div class="px-5 py-3.5 bg-slate-50/75 border-t border-slate-200">
                {{ $riwayatImports->links() }}
            </div>
        @endif
    </div>
</div>
@endsection

@push('scripts')
<script>
    function updateJenisGuide(jenis) {
        const masukGuide = document.getElementById('guideSuratMasuk');
        const keluarGuide = document.getElementById('guideSuratKeluar');
        const labelMasuk = document.getElementById('labelJenisMasuk');
        const labelKeluar = document.getElementById('labelJenisKeluar');

        if (jenis === 'surat_masuk') {
            masukGuide.classList.remove('hidden');
            keluarGuide.classList.add('hidden');
            labelMasuk.classList.add('border-blue-500', 'bg-blue-50/50', 'ring-1', 'ring-blue-500');
            labelMasuk.classList.remove('border-slate-200');
            labelKeluar.classList.remove('border-blue-500', 'bg-blue-50/50', 'ring-1', 'ring-blue-500');
            labelKeluar.classList.add('border-slate-200');
        } else {
            masukGuide.classList.add('hidden');
            keluarGuide.classList.remove('hidden');
            labelKeluar.classList.add('border-blue-500', 'bg-blue-50/50', 'ring-1', 'ring-blue-500');
            labelKeluar.classList.remove('border-slate-200');
            labelMasuk.classList.remove('border-blue-500', 'bg-blue-50/50', 'ring-1', 'ring-blue-500');
            labelMasuk.classList.add('border-slate-200');
        }
    }

    function handleExcelSelect(input) {
        const defaultBox = document.getElementById('excelDropDefault');
        const selectedBox = document.getElementById('excelDropSelected');
        const nameEl = document.getElementById('excelFileName');
        const sizeEl = document.getElementById('excelFileSize');

        if (input.files && input.files[0]) {
            const file = input.files[0];
            nameEl.textContent = file.name;
            sizeEl.textContent = (file.size / 1024).toFixed(2) + ' KB';
            defaultBox.classList.add('hidden');
            selectedBox.classList.remove('hidden');
        } else {
            defaultBox.classList.remove('hidden');
            selectedBox.classList.add('hidden');
        }
    }

    function filterPreviewRows(group, btn) {
        document.querySelectorAll('.preview-filter-btn').forEach(b => {
            b.classList.remove('bg-slate-900', 'text-white');
            b.classList.add('bg-white', 'border', 'border-slate-200', 'text-slate-600');
        });
        btn.classList.add('bg-slate-900', 'text-white');
        btn.classList.remove('bg-white', 'border', 'border-slate-200', 'text-slate-600');

        document.querySelectorAll('.preview-row').forEach(row => {
            if (group === 'all' || row.dataset.statusGroup === group) {
                row.classList.remove('hidden');
            } else {
                row.classList.add('hidden');
            }
        });
    }

    function toggleErrorDetail(id) {
        const row = document.getElementById('errorDetailRow-' + id);
        if (row) {
            row.classList.toggle('hidden');
        }
    }
</script>
@endpush
