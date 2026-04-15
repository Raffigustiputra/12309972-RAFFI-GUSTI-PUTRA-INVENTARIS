<?php

namespace App\Exports;

use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Events\AfterSheet;

class ItemsExport implements FromCollection, WithHeadings, WithTitle, WithEvents
{
    protected $items;

    public function __construct($items)
    {
        $this->items = $items;
    }

    public function collection()
    {
        $number = 1;
        return $this->items->map(function ($item) use (&$number) {
            return [
                $number++,
                optional($item->category)->name ?? '-',
                $item->name,
                $item->total,
                $item->repair && $item->repair > 0 ? $item->repair : '-',
                $item->available >= 0 ? $item->available : '-',
                $item->updated_at ? $item->updated_at->format('M d, Y') : '-',
            ];
        });
    }

    public function headings(): array
    {
        return ['No', 'Category', 'Name Item', 'Total', 'Repair Total', 'Available', 'Last Updated'];
    }

    public function title(): string
    {
        return 'Item Export';
    }

    public function registerEvents(): array
    {
        return [
            AfterSheet::class => function (AfterSheet $event) {
                $sheet = $event->sheet->getDelegate();
                $sheet->insertNewRowBefore(1, 2);
                $sheet->setCellValue('A1', 'Item Export');
                $sheet->mergeCells('A1:G1');

                $sheet->getStyle('A1')->getAlignment()->setHorizontal(\PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_CENTER);
            },
        ];
    }
}
