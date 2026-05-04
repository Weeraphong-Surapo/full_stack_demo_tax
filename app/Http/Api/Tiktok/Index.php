<?php
namespace App\Http\Controllers\Api\Tiktok;

// use
    use Mpdf\Mpdf;
    use Carbon\Carbon;
    use Inertia\Inertia;
    use App\Excel\Exports;
    use Illuminate\Http\Request;
    use App\Traits\DB\Reconnection;
    use App\Traits\Helper\UserRight;
    use Mpdf\Config\ConfigVariables;
    use Illuminate\Support\Facades\DB;
    use Illuminate\Support\Facades\Log;
    use Spatie\Browsershot\Browsershot;
    use Spatie\Browsershot\Exceptions\CouldNotTakeBrowsershot;
    use Symfony\Component\Process\Exception\ProcessFailedException;
    use Illuminate\Support\Facades\File;
    use Maatwebsite\Excel\Facades\Excel;
    use Symfony\Component\Process\Process;
    use Illuminate\Support\Facades\Storage;
    use Illuminate\Support\Facades\Cache;
    use Illuminate\Support\Arr;
    use Illuminate\Database\Query\Expression;
    use App\Traits\Helper\Set;
    use Illuminate\Database\Connection;
    use App\Exceptions\UserMessageException;
    use Illuminate\Database\QueryException;
    use App\Http\Controllers\Controller as BaseController;
// use

class Index extends BaseController {
	public function index(){
		return Inertia::render('api/tiktok/index');
	}
}
