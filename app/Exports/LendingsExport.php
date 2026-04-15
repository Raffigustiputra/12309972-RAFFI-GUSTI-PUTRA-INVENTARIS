<?php

namespace App\Exports;

use App\Models\Lending;
use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Events\AfterSheet;

class LendingsExport implements FromCollection, WithHeadings, WithTitle, WithEvents
{
    public function collection()
    {
        $number = 1;
        return Lending::with('item', 'user')->orderByDesc('id')->get()->map(function ($lend) use (&$number) {
            return [
                $number++,
                $lend->item->name ?? '-',
                $lend->total,
                $lend->name,
                $lend->ket,
                $lend->created_at ? $lend->created_at->format('d F, Y') : '-',
                $lend->returned_at ? $lend->returned_at->format('d F, Y') : '-',
                $lend->user->name ?? 'operator',
            ];
        });
    }

    public function headings(): array
    {
        return ['No', 'Item', 'Total', 'Name', 'Ket', 'Date', 'Return Date', 'Edited By'];
    }

    public function title(): string
    {
        return 'Lending Export';
    }

    public function registerEvents(): array
    {
        return [
            AfterSheet::class => function (AfterSheet $event) {
                $sheet = $event->sheet->getDelegate();
                $sheet->insertNewRowBefore(1, 2);
                $sheet->setCellValue('A1', 'Lending Export');
                $sheet->mergeCells('A1:H1');

                $sheet->getStyle('A1')->getAlignment()->setHorizontal(\PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_CENTER);
            },
        ];
    }
}
