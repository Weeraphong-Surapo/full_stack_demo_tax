<?php

namespace App\Http\Controllers;

use Illuminate\Http\Request;
use Illuminate\Support\Facades\Log;
use setasign\Fpdi\Fpdi;
use Throwable;

class PdfMergeController extends Controller
{
    public function merge(Request $request)
    {
        $validated = $request->validate([
            'files' => ['required', 'array', 'min:1'],
            'files.*' => ['required', 'file', 'mimes:pdf', 'max:51200'],
        ]);

        $pdf = new Fpdi();

        try {
            foreach ($validated['files'] as $file) {
                $pageCount = $pdf->setSourceFile($file->getRealPath());

                for ($pageNumber = 1; $pageNumber <= $pageCount; $pageNumber++) {
                    $templateId = $pdf->importPage($pageNumber);
                    $size = $pdf->getTemplateSize($templateId);
                    $orientation = $size['width'] > $size['height'] ? 'L' : 'P';

                    $pdf->AddPage($orientation, [$size['width'], $size['height']]);
                    $pdf->useTemplate($templateId);
                }
            }
        } catch (Throwable $exception) {
            Log::error('PDF merge failed', [
                'message' => $exception->getMessage(),
                'files' => collect($validated['files'])->map(fn ($file) => [
                    'name' => $file->getClientOriginalName(),
                    'size' => $file->getSize(),
                ])->all(),
            ]);

            return response()->json([
                'message' => 'ไม่สามารถรวมไฟล์ PDF ได้',
                'detail' => $exception->getMessage(),
            ], 422);
        }

        $filename = 'merged-'.now()->format('Ymd-His').'.pdf';

        return response($pdf->Output('S'), 200, [
            'Content-Type' => 'application/pdf',
            'Content-Disposition' => 'attachment; filename="'.$filename.'"',
        ]);
    }
}
