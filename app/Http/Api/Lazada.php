<?php
namespace App\Http\Controllers\Api;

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
	use App\Helpers\Globals;
	use Illuminate\Support\Facades\Http;
	use App\Http\Controllers\Controller as BaseController;
// use

class Lazada extends BaseController {
	// ตัวแปร
		public $appKey;
		public $appSecret;
		public $baseUrl;
		public $accessToken;
		public string $transKey =    'Api-Lazada-Products';

		public array $mF =    [
			'SLKSysTRFormat' => [
				'SortBy'     =>    [
					[
						'field' =>    'แพลตฟอร์ม',
						'sort'  =>    'DESC',
					]
				],
				'PrimaryKey' =>    'แพลตฟอร์ม',
				'Title'      =>    '',
				'Connection' =>    'mssqlReconnection',
				'HTMLThead'  =>    [
					[
						[
							'Sort'     => 'แพลตฟอร์ม',
							'ColText'  => 'Platform',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'ยี่ห้อ',
							'ColText'  => 'Brand',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'Order_Status_V2',
							'ColText'  => 'Order Status',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'ใบกํากับภาษี',
							'ColText'  => 'E-Tax',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'จำนวนรายการ',
							'ColText'  => 'จำนวนรายการ',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'ปี',
							'ColText'  => 'ปี',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'เดือน',
							'ColText'  => 'เดือน',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'เลขที่เอกสาร',
							'ColText'  => 'เลขที่เอกสาร',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'วันที่เอกสาร',
							'ColText'  => 'วันที่',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'มูลค่าก่อนภาษี',
							'ColText'  => 'มูลค่าก่อนภาษี',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'ภาษีขาย',
							'ColText'  => 'ภาษีขาย',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						[
							'Sort'     => 'รวมจำนวนเงินทั้งสิ้น',
							'ColText'  => 'รวมจำนวนเงินทั้งสิ้น',
							'ColWidth' => '150px',
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 1,
						],
						// [
						//     'Sort'     => '',
						//     'ColText'  => 'Transaction Date',
						//     'ColWidth' => '150px',
						//     'ColAlign' => 0,
						//     'TrIndex'  => 1,
						//     'ColSpan'  => 1,
						//     'RowSpan'  => 1,
						// ],
						// [
						//     'Sort'     => '',
						//     'ColText'  => 'Transaction Number',
						//     'ColWidth' => '150px',
						//     'ColAlign' => 0,
						//     'TrIndex'  => 1,
						//     'ColSpan'  => 1,
						//     'RowSpan'  => 1,
						// ],
					],
				],
				'fromTo' => [
					'tables' =>    'tiktok',
					'type'   =>    'main',
					'fields' =>    [
						"เลขที่เอกสาร" => [
							"label"     =>    "เลขที่เอกสาร",
							"field"     =>    "เลขที่เอกสาร",
							"inputType" =>    null,
							"whereType" =>    null,
						],
						"วันที่เอกสาร" => [
							"label"     =>    "วันที่เอกสาร",
							"field"     =>    "วันที่เอกสาร",
							"inputType" =>    'date',
							"whereType" =>    'date',
						],
						"วันที่ยื่น" => [
							"label"     =>    "วันที่ยื่น",
							"field"     =>    "วันที่ยื่น",
							"inputType" =>    'date',
							"whereType" =>    'date',
						],
						"รหัสลูกค้า" => [
							"label"     =>    "รหัสลูกค้า",
							"field"     =>    "รหัสลูกค้า",
							"inputType" =>    null,
							"whereType" =>    null,
						],
					],
				]
			],
			'SLKSysTRFind' => [
				[
					'TransKey'  =>    'tester',
					'FieldName' =>    'แพลตฟอร์ม',
					'ColText'   =>    'Platform',
					'ColAlign'  =>    0,
					'TypeField' =>    '',
					'TypeData'  =>    '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'ยี่ห้อ',
					'ColText'   => 'Brand',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'Order_Status_V2',
					'ColText'   => 'Order Status',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'ใบกํากับภาษี',
					'ColText'   => 'E-Tax',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'จำนวนรายการ',
					'ColText'   => 'จำนวนรายการ',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'ปี',
					'ColText'   => 'ปี',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'เดือน',
					'ColText'   => 'เดือน',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'เลขที่เอกสาร',
					'ColText'   => 'เลขที่เอกสาร',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'วันที่เอกสาร',
					'ColText'   => 'วันที่',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'มูลค่าก่อนภาษี',
					'ColText'   => 'มูลค่าก่อนภาษี',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'ภาษีขาย',
					'ColText'   => 'ภาษีขาย',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'TransKey'  => 'tester',
					'FieldName' => 'รวมจำนวนเงินทั้งสิ้น',
					'ColText'   => 'รวมจำนวนเงินทั้งสิ้น',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],


				// [
				//     'TransKey'  => 'tester',
				//     'FieldName' => '',
				//     'ColText'   => '',
				//     'ColAlign'  => 0,
				//     'TypeField' => '',
				//     'TypeData'  => '',
				// ],
				// [
				//     'TransKey'  => 'tester',
				//     'FieldName' => '',
				//     'ColText'   => '',
				//     'ColAlign'  => 0,
				//     'TypeField' => '',
				//     'TypeData'  => '',
				// ],
			],
			'SLKSysTRReport' => [
				// salesReport
					[
						'id'         =>    'report1',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานภาษีขาย',
						'titleEng'   =>    'รายงานภาษีขาย',
						'statusShow' =>    'show',
						'group'      =>    'salesReport',
						'HTMLThead'  =>    [
							[
								[
									'Sort'     => 'วันที่ยื่น',
									'ColText'  => 'วันที่ยื่น',
									'ColWidth' => '150px',
									'ColAlign' => 0,
									'TrIndex'  => 1,
									'ColSpan'  => 1,
									'RowSpan'  => 1,
								],
								[
									'Sort'     => 'วันที่เอกสาร',
									'ColText'  => 'วันที่เอกสาร',
									'ColWidth' => '150px',
									'ColAlign' => 0,
									'TrIndex'  => 1,
									'ColSpan'  => 1,
									'RowSpan'  => 1,
								],
							],
						],
						'SLKSysTRFind' => [
							[
								'FieldName' =>    'วันที่ยื่น',
								'ColText'   =>    'วันที่ยื่น',
								'ColAlign'  =>    0,
								'TypeField' =>    '',
								'TypeData'  =>    '',
							],
							[
								'FieldName' =>    'วันที่เอกสาร',
								'ColText'   =>    'วันที่เอกสาร',
								'ColAlign'  =>    0,
								'TypeField' =>    '',
								'TypeData'  =>    '',
							],
						],
						'HtmlTdLast' => [
							[
								'FieldName' =>    '',
								'ColText'   =>    '-',
								'ColAlign'  =>    0,
								'TypeField' =>    '',
								'TypeData'  =>    '',
							],
							[
								'FieldName' =>    '',
								'ColText'   =>    '-',
								'ColAlign'  =>    0,
								'TypeField' =>    '',
								'TypeData'  =>    '',
							],
						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report2',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานขายสินค้า',
						'titleEng'   =>    'รายงานขายสินค้า',
						'statusShow' =>    'show',
						'group'      =>    'salesReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report3',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานแยกประเภท',
						'titleEng'   =>    'รายงานแยกประเภท',
						'statusShow' =>    'show',
						'group'      =>    'salesReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report4',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานสมุดรายวัน',
						'titleEng'   =>    'รายงานสมุดรายวัน',
						'statusShow' =>    'show',
						'group'      =>    'salesReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report5',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานซื้อสินค้า',
						'titleEng'   =>    'รายงานซื้อสินค้า',
						'statusShow' =>    'show',
						'group'      =>    'salesReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report6',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานภาษีซื้อ',
						'titleEng'   =>    'รายงานภาษีซื้อ',
						'statusShow' =>    'show',
						'group'      =>    'salesReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
				// salesReport

				// รายงานภาษีขาย
					[
						'id'         =>    'report8',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'BILL ใบกำกับภาษี-ใบเสร็จรับเงิน.BMF',
						'titleEng'   =>    'BILL ใบกำกับภาษี-ใบเสร็จรับเงิน.BMF',
						'statusShow' =>    'show',
						'group'      =>    'รายงานภาษีขาย',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report9',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'BILL ใบกำกับภาษี-ใบส่งของ.BMF',
						'titleEng'   =>    'BILL ใบกำกับภาษี-ใบส่งของ.BMF',
						'statusShow' =>    'show',
						'group'      =>    'รายงานภาษีขาย',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report10',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'BILL ใบส่งของ-ใบแจ้งหนี้.BMF',
						'titleEng'   =>    'BILL ใบส่งของ-ใบแจ้งหนี้.BMF',
						'statusShow' =>    'show',
						'group'      =>    'รายงานภาษีขาย',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report11',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'BILL ใบแจ้งหนี้.BMF',
						'titleEng'   =>    'BILL ใบแจ้งหนี้.BMF',
						'statusShow' =>    'show',
						'group'      =>    'รายงานภาษีขาย',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
				// รายงานภาษีขาย

				// revenueDepartmentReport
					[
						'id'         =>    'report12',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'กระดาษทําการรายงานภาษีขาย การออกใบกํากับภาษีแบบ E-tax invoice และแบบกระดาษ',
						'titleEng'   =>    'กระดาษทําการรายงานภาษีขาย การออกใบกํากับภาษีแบบ E-tax invoice และแบบกระดาษ',
						'statusShow' =>    'show',
						'group'      =>    'revenueDepartmentReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report13',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'กระดาษทําการสรุปรายการตามรายงานภาษีขาย จัดกลุ่มประเภทรายได้',
						'titleEng'   =>    'กระดาษทําการสรุปรายการตามรายงานภาษีขาย จัดกลุ่มประเภทรายได้',
						'statusShow' =>    'show',
						'group'      =>    'revenueDepartmentReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report14',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'กระดาษทําการสรุปรายการตามรายงานภาษีซื้อ จัดกลุ่มประเภทภาษีซื้อ',
						'titleEng'   =>    'กระดาษทําการสรุปรายการตามรายงานภาษีซื้อ จัดกลุ่มประเภทภาษีซื้อ',
						'statusShow' =>    'show',
						'group'      =>    'revenueDepartmentReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
					[
						'id'         =>    'report15',
						'TrFormId'   =>    '1',
						'titleThai'  =>    'รายงานที่4',
						'titleEng'   =>    'รายงานที่4',
						'statusShow' =>    'show',
						'group'      =>    'revenueDepartmentReport',
						'HTMLThead'  =>    [

						],
						'SLKSysTRFind' => [

						],
						'HtmlTdLast' => [

						],
						'fromTo' => [
							'tables' => 'tiktok',
							'fields' => [
								"เลขที่เอกสาร" => [
									"label"     =>    "เลขที่เอกสาร",
									"field"     =>    "เลขที่เอกสาร",
									"inputType" =>    null,
									"whereType" =>    null,
								],
								"วันที่เอกสาร" => [
									"label"     =>    "วันที่เอกสาร",
									"field"     =>    "วันที่เอกสาร",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"วันที่ยื่น" => [
									"label"     =>    "วันที่ยื่น",
									"field"     =>    "วันที่ยื่น",
									"inputType" =>    'date',
									"whereType" =>    'date',
								],
								"รหัสลูกค้า" => [
									"label"     =>    "รหัสลูกค้า",
									"field"     =>    "รหัสลูกค้า",
									"inputType" =>    null,
									"whereType" =>    null,
								],
							],
						]
					],
				// revenueDepartmentReport
			],
			'SLKSysTRForm' => [
				[
					'id'       =>    1,
					'path'     =>    'Broker/Policy/Form/Index',
					'name'     =>    'รายงานภาษีขาย'
				],
				[
					'id'       =>    2,
					'path'     =>    'Broker/Policy/Form/IndexPurchase',
					'name'     =>    'รายงานภาษีซื้อ'
				],
			]
		];

		public array $applySet;

		public array $fnGlobals;
	// ตัวแปร

    public function __construct() {
		Reconnection::run();

		$this->applySet = [
			'platform' => (
				function(
					$q,
					string $platformKey,
					$pl,
					$all
				)
				{
					if (
						$pl['checkbox']['platform'][$platformKey]['status'] === false
					) {
						$q->whereRaw('1 = 0');
						return;
					}

					$plFields = [
						'brands' => array_keys(
							array_filter(
								$pl['checkbox']['platform'][$platformKey]['brands'],
								function($v) {
									return $v; // true
								}
							)

							// ดึงคีย์
						),
						'order_status' => array_keys(
							array_filter(
								$pl['checkbox']['platform'][$platformKey]['order_status'],
								function($v) {
									return $v; // true
								}
							)

							// ดึงคีย์
						)

						// กรองที่ status เป็น true
					];

					if (
						empty($plFields['brands'])
						||
						empty($plFields['order_status'])
					) {
						$q->whereRaw('1 = 0');
						return;
					}

					$q
						->where(function ($q) use ($all, $platformKey, $plFields) {
							$orderStatus = array_map(function ($v) {
								return "N'".str_replace("'", "''", $v)."'";
							}, $plFields['order_status']);

							$brand = array_map(function ($v) {
								return "N'".str_replace("'", "''", $v)."'";
							}, $plFields['brands']);

							$q
								->whereRaw(
									$all[$platformKey]['ยังไม่รวม']['ยี่ห้อ']['field']
									.' IN ('.implode(',', $brand).')'
								)
								->whereRaw(
									$all[$platformKey]['ยังไม่รวม']['Order_Status_V2']['field']
									.' IN ('.implode(',', $orderStatus).')'
								)
							;
						}

						// เพราะไม่สร้าง 'N
							// ->where(function ($q) use ($all, $platformKey, $plFields) {
							// 	$q
							// 		->whereIn(
							// 			DB::raw($all[$platformKey]['ยังไม่รวม']['ยี่ห้อ']['field']),
							// 			$plFields['brands']
							// 		)
							// 		->whereIn(
							// 			DB::raw($all[$platformKey]['ยังไม่รวม']['Order_Status_V2']['field']),
							// 			$plFields['order_status']
							// 		)
							// 	;
							// }
						// เพราะไม่สร้าง 'N
					);

					return $q;
				}
			),
			'search' => (
				function(
					$q,
					string $platformKey,
					$pl,
					$all,
					$mF
				){
					$all       =    $all[$platformKey]['ยังไม่รวม'];
					$value     =    $pl['select']['search']['value'];
					$fieldName =    $pl['select']['search']['field'];

					if (!$value) {
						return $q;
					}

					if ($fieldName) {
						$rawField  =    $all[$fieldName]['field'];
						$findField =    collect($mF['SLKSysTRFind'])
							->firstWhere(
								'FieldName',
								$fieldName
							)
						;

						if (
							$findField
							&&
							$findField['TypeField'] === 'date'
						) {
							$q
								->having(
									DB::raw("
										FORMAT
											(
												DATEADD
													(
														YEAR,
														543,
														{$rawField}
													),
													'dd/MM/yyyy'
												-- End DATEADD
											)
										-- End FORMAT
									"),
									'like',
									"%{$value}%"
								)
							;
						}
						else {
							if (app('global')->isQuotedString($rawField)) {
								// ค่าคงที่

								$literal = trim($rawField, "'\"");

								$q
									->orHavingRaw(
										'? LIKE ?',
										[$literal, "%{$value}%"]
									)
								;
							}
							else {
								// ฟิลด์

								$q
									->orHaving(
										DB::raw($rawField),
										'like',
										"%{$value}%"
									)
								;
							}
						}

						return $q;
					}

					$q
						->having(function ($q) use ($mF, $all, $value) {
							foreach ($mF['SLKSysTRFind'] as $row) {
								if (
									isset($row['TypeData'])
									&&
									$row['TypeData'] !== ''
								) {
									continue;
								}

								$fieldName =    $row['FieldName'];

								if (
									!isset($all[$fieldName])
									||
									!isset($all[$fieldName]['field'])
								) {
									continue;
								}

								$rawField  =    $all[$fieldName]['field'];


								if ($row['TypeField'] === 'date') {
									$q
										->orHaving(
											DB::raw("
												FORMAT(
													DATEADD(
														YEAR,
														543,
														{$rawField}
													),
													'dd/MM/yyyy'
												)
											"),
											'like',
											"%{$value}%"
										)
									;
								}
								else {
									if (app('global')->isQuotedString($rawField)) {
										// ค่าคงที่

										$literal = trim($rawField, "'\"");

										$q
											->orHavingRaw(
												'? LIKE ?',
												[$literal, "%{$value}%"]
											)
										;
									}
									else {
										// ฟิลด์
										$q
											->orHaving(
												DB::raw($rawField),
												'like',
												"%{$value}%"
											)
										;
									}
								}
							}
						})
					;

					return $q;
				}
			),
			'fromTo' => (
				function(
					$q,
					string $platformKey,
					$pl,
					$all
				)
				{
					$q
						->where(function ($q) use ($pl, $all, $platformKey) {
							$selectFromats =    $pl['select'];
							$fromTo        =    $pl['select']['fromTo'];
							$type          =    $fromTo['type'];
							$select        =    $fromTo['select'];

							foreach ($select as $item) {
								$field          =    $item['field'];
								$from           =    trim($item['from'] ?? '');
								$to             =    trim($item['to']   ?? '');
								$platformKeyLow =    strtolower($platformKey);
								$rawField       =    $all[$platformKeyLow]['ยังไม่รวม'][$field]['field'];

								if (
									empty($from)
									||
									empty($to)
								) {
									continue;
								}

								if($type === 'date'){
									$q
										->orWhere(function ($q) use ($rawField, $from, $to) {
											$q
												->where(
													DB::raw($rawField),
													'>=',
													Carbon::parse($from)->startOfDay()
												)
												->where(
													DB::raw($rawField),
													'<',
													Carbon::parse($to)->addDay()->startOfDay()
												)
											;
										})
									;
								}
								else {
									$q
										->orWhere(function ($q) use ( $rawField, $from, $to) {
											if (app('global')->isQuotedString($rawField)) {
												// ค่าคงที่

												$literal = trim($rawField, "'\"");

												$q
													->orWhereRaw(
														'? BETWEEN ? AND ?',
														[
															$literal,
															$from,
															$to
														]
													)
												;
											}
											else {
												// ฟิลด์

												$q
													->orWhereBetween(
														DB::raw($rawField),
														[
															$from,
															$to
														]
													)
												;
											}
										})
									;
								}
							}
						})
					;

					return $q;
				}
			),
			'customerReport' => (
				function(
					$q,
					string $platformKey,
					$pl,
					$all
				)
				{
					$plFields = [
						'statusList' => array_keys(
							array_filter(
								$pl['checkbox']['statusList'],
								function($v) {
									return $v; // true
								}
							)

							// ดึงคีย์
						),
						'remarkStatusList' => array_keys(
							array_filter(
								$pl['checkbox']['remarkStatusList'],
								function($v) {
									return $v; // true
								}
							)

							// ดึงคีย์
						)

						// กรองที่ status เป็น true
					];

					if (
						empty($plFields['statusList'])
						||
						empty($plFields['remarkStatusList'])
					) {
						$q->whereRaw('1 = 0');
						return;
					}

					Log::info($plFields);

					$q
						->where(function ($q) use ($all, $platformKey, $plFields) {
							$q
								->whereIn(
									DB::raw($all[$platformKey]['ยังไม่รวม']['Status_ตรงตามรายงานลูกค้าไหม']['field']),
									$plFields['statusList']
								)
								->whereIn(
									DB::raw($all[$platformKey]['ยังไม่รวม']['Remark_ตรงตามรายงานลูกค้าไหม']['field']),
									$plFields['remarkStatusList']
								)
							;
						}
					);

					return $q;
				}
			),
		];

		$this->fnGlobals = [
			'connection' => (
				function(
					array $pl = []
				)
				:Connection
				{
					$pl = [
						'connection' => (function() use($pl){
							$default =    'sqlsrv';
							$result  =    data_get(
								$pl,
								'connection',
								$default
							);

							return $result;
						})(),
					];

					if($pl['connection'] === 'sqlsrv'){
						return DB::connection('sqlsrv');
					}
					else if($pl['connection'] === 'mssqlReconnection'){
						return DB::connection('mssqlReconnection');
					}
					else {
						return DB::connection('mssqlReconnection');
					}
				}
			),
			'getTableColumnTypes' => (
				function(
					\Illuminate\Database\Query\Builder $baseQb,
					\Illuminate\Database\Connection $connection
				)
				:array
				{
					$schemaQb = (
						(clone $baseQb)
						->cloneWithout(['orders', 'limit', 'offset'])
						->cloneWithoutBindings(['orders'])

						// ตัด order / limit / offset ออก
					);
					$schemaSql = (
						"SELECT TOP (0) * FROM ({$schemaQb->toSql()}) AS t"
						// SQL Server: ใช้ TOP (0) เพื่อเอาเฉพาะ schema
					);
					$pdo = (
						$connection
							->getPdo()

						// อธิบาย
							// คืนค่า PDO instance (ออบเจ็กต์ของ PHP Data Objects)
							// ของ connection ปัจจุบัน
						// อธิบาย
					);
					$stmt = $pdo->prepare($schemaSql);
					$stmt->execute($schemaQb->getBindings());

					$result      =    [];
					$columnCount =    $stmt->columnCount();

					for ($i = 0; $i < $columnCount; $i++) {
						$m    =    $stmt->getColumnMeta($i);
						$name =    $m['name'] ?? '#'.$i;

						$result[$name] = [
							'decl'      =>    $m['sqlsrv:decl_type'] ?? null,     // ชนิดจริงจาก SQL Server
							'native'    =>    $m['native_type'] ?? null,          // ชนิดที่ PDO map
							'precision' =>    $m['precision'] ?? null,
							'scale'     =>    $m['scale'] ?? null,
							'nullable'  =>    $m['nullable'] ?? null,
						];
					}

					return $result;
				}
			)
		];

        $this->appKey      =    config('services.lazada.app_key');
        $this->appSecret   =    config('services.lazada.app_secret');
        $this->baseUrl     =    config('services.lazada.base_url');
        $this->accessToken =    '50000201124yxrfZ0gUhkw9wOgAeDtAPzxDn1db7d78fhQlVIwvndX9vv6SbhQ0v';
    }

	public function connect() {
		$params = http_build_query([
			'response_type' => 'code',
			'client_id'     => config('services.lazada.client_id'),
			'redirect_uri'  => config('services.lazada.redirect_uri'),
			'state'         => csrf_token(),
			'country'       => 'th',
		]);

		$url = config('services.lazada.auth_url') . "?$params";

		return redirect($url);
	}
	public function callback(Request $request) {
		// เตรียมข้อมูล
			$code = $request->get('code');

			if (!$code) {
				return 'No code returned';
			}

			$appKey    = $this->appKey;
			$appSecret = $this->appSecret;
			$baseUrl   = $this->baseUrl;

			$timestamp = round(microtime(true) * 1000);
			$apiPath   = '/auth/token/create';

			$params = [
				'app_key'     => $appKey,
				'code'        => $code,
				'timestamp'   => (string) $timestamp,
				'sign_method' => 'sha256',
			];

			ksort($params);

			$stringToSign = $apiPath;
			foreach ($params as $key => $value) {
				$stringToSign .= $key . $value;
			}

			$params['sign'] = strtoupper(
				hash_hmac('sha256', $stringToSign, $appSecret)
			);
		// เตรียมข้อมูล

		// ขอข้อมูล
			$response = Http::get(
				$baseUrl . $apiPath,
				$params
			);
		// ขอข้อมูล

		// รับค่า
			$res = $response->json();

			if (
				!isset($res['access_token'])
			) {
				return response()->json($res, 400);
			}
		// รับค่า

		// เก็บ token
			DB::beginTransaction();

			try {
				$userId = session('index_login.id');
				if (
					!$userId
				) {
					return response()->json([
						'message' => 'User not found'
					], 404);
				}

				$existing = DB::table('lazada_accounts')
					->where('user_id', $userId)
					->first()
				;

				if ($existing) {
					// เช็คว่ามี account เดิมไหม
					// update แทน insert

					DB::table('lazada_accounts')
						->where(
							'id',
							'=',
							$existing->id
						)
						->update([
							'account'            => $res['account'] ?? null,
							'account_platform'   => $res['account_platform'] ?? null,
							'access_token'       => $res['access_token'],
							'refresh_token'      => $res['refresh_token'],
							'expires_at'         => now()->addSeconds($res['expires_in']),
							'refresh_expires_at' => now()->addSeconds($res['refresh_expires_in']),
							'country'            => $res['country'] ?? null,
							'updated_at'         => now(),
						])
					;

					$lazadaAccountId = $existing->id;
				}
				else {
					// insert ใหม่

					$lazadaAccountId = DB::table('lazada_accounts')->insertGetId([
						'user_id'            => $userId,
						'account'            => $res['account'] ?? null,
						'account_platform'   => $res['account_platform'] ?? null,
						'access_token'       => $res['access_token'],
						'refresh_token'      => $res['refresh_token'],
						'expires_at'         => now()->addSeconds($res['expires_in']),
						'refresh_expires_at' => now()->addSeconds($res['refresh_expires_in']),
						'country'            => $res['country'] ?? null,
						'created_at'         => now(),
						'updated_at'         => now(),
					]);
				}

				if (
					!empty($res['country_user_info'])
				) {
					foreach ($res['country_user_info'] as $item) {
						DB::table('lazada_account_countries')
							->insert([
								'lazada_account_id' => $lazadaAccountId,
								'country'           => $item['country'] ?? null,
								'user_id'           => $item['user_id'] ?? null,
								'seller_id'         => $item['seller_id'] ?? null,
								'short_code'        => $item['short_code'] ?? null,
								'created_at'        => now(),
							])
						;
					}
				}

				DB::commit();
			}
			catch (\Throwable $e) {
				DB::rollBack();
				throw $e;
			}
		// เก็บ token

		return redirect('/api/lazada');
	}
	public function get(Request $req){
		$pl = json_decode(
			$req->input(
				'obj',
				"{}"
			),
			true
		);
		if(!is_array($pl)){
			return response()->json(
				[
					'message' => 'รูปแบบข้อมูลที่ส่งมาไม่ถูกต้อง',
				],
				400
			);
		}
		$pl = [
			...$pl,

			'conditional1' => data_get(
				$pl,
				'conditional1',
				null
			)
		];

		$appKey      =    $this->appKey;
		$appSecret   =    $this->appSecret;
		$accessToken =    $this->accessToken;

		// if($pl['conditional1'] === 'productsPaginate'){
		// 	// ส่วนที่ 1: ดึง orders จาก Lazada
		// 		$apiOrders = '/orders/get';

		// 		// --------- ดึงแค่ 1 order (อันเดิม) ----------
		// 		$paramsOrders1 = [
		// 			'app_key'       => $appKey,
		// 			'timestamp'     => (int)(microtime(true) * 1000),
		// 			'access_token'  => $accessToken,
		// 			'sign_method'   => 'sha256',
		// 			'created_after' => now()->subDays(7)->format('Y-m-d\TH:i:sP'),
		// 			'limit'         => 1,
		// 			'offset'        => 0,
		// 		];

		// 		ksort($paramsOrders1);

		// 		$baseStringOrders = $apiOrders;
		// 		foreach ($paramsOrders1 as $k => $v) {
		// 			$baseStringOrders .= $k . $v;
		// 		}

		// 		$paramsOrders1['sign'] = strtoupper(
		// 			hash_hmac('sha256', $baseStringOrders, $appSecret)
		// 		);

		// 		$responseOrders = Http::get(
		// 			'https://api.lazada.co.th/rest' . $apiOrders,
		// 			$paramsOrders1
		// 		)->json();

		// 		$orders  = $responseOrders['data']['orders'] ?? [];
		// 		$orderId = $orders[0]['order_id'] ?? null;

		// 		Log::info('[Lazada] /orders/get', [
		// 			'response' => $responseOrders,
		// 		]);
		// 	// ส่วนที่ 1: ดึง orders จาก Lazada

		// 	// --------- ดึง 10 orders ----------
		// 		$paramsOrders10 = [
		// 			'app_key'       => $appKey,
		// 			'timestamp'     => (int)(microtime(true) * 1000),
		// 			'access_token'  => $accessToken,
		// 			'sign_method'   => 'sha256',
		// 			'created_after' => now()->subDays(7)->format('Y-m-d\TH:i:sP'),
		// 			'limit'         => 10,
		// 			'offset'        => 0,
		// 		];

		// 		ksort($paramsOrders10);

		// 		$baseStringOrders10 = $apiOrders;
		// 		foreach ($paramsOrders10 as $k => $v) {
		// 			$baseStringOrders10 .= $k . $v;
		// 		}

		// 		$paramsOrders10['sign'] = strtoupper(
		// 			hash_hmac('sha256', $baseStringOrders10, $appSecret)
		// 		);

		// 		$responseOrders10 = Http::get(
		// 			'https://api.lazada.co.th/rest' . $apiOrders,
		// 			$paramsOrders10
		// 		)->json();

		// 		$orders10 = $responseOrders10['data']['orders'] ?? [];

		// 		Log::info('[Lazada] /orders/get (limit 10)', [
		// 			'response' => $responseOrders10,
		// 		]);
		// 	// --------- ดึง 10 orders ----------

		// 	// ส่วนที่ 2: ดึง order items โดยใช้ order_id จากส่วนที่ 1
		// 		$apiItems = '/order/items/get';

		// 		$paramsItems = [
		// 			'app_key'      => $appKey,
		// 			'timestamp'    => (int)(microtime(true) * 1000),
		// 			'access_token' => $accessToken,
		// 			'sign_method'  => 'sha256',
		// 			'order_id'     => $orderId,
		// 		];

		// 		ksort($paramsItems);

		// 		$baseStringItems = $apiItems;
		// 		foreach ($paramsItems as $k => $v) {
		// 			$baseStringItems .= $k . $v;
		// 		}

		// 		$paramsItems['sign'] = strtoupper(
		// 			hash_hmac('sha256', $baseStringItems, $appSecret)
		// 		);

		// 		$responseItems = Http::get(
		// 			'https://api.lazada.co.th/rest' . $apiItems,
		// 			$paramsItems
		// 		)->json();

		// 		Log::info('[Lazada] /order/items/get', [
		// 			'order_id' => $orderId,
		// 			'response' => $responseItems,
		// 		]);
		// 	// ส่วนที่ 2: ดึง order items โดยใช้ order_id จากส่วนที่ 1

		// 	return response()->json(
		// 		[
		// 			'order_id' => $orderId,
		// 			'items'    => $responseItems,
		// 		],
		// 		200,
		// 		[],
		// 		JSON_UNESCAPED_UNICODE
		// 	);
		// }
		// old
			if($pl['conditional1'] === 'productsPaginate'){
				$perPage = max(1, (int) data_get($pl, 'perPage', 10));
				$page    = max(1, (int) data_get($pl, 'page',    1));
				$offset  = ($page - 1) * $perPage;
				$search  = trim((string) data_get($pl, 'search', ''));

				$api       = '/products/get';
				$timestamp = now()->timestamp * 1000;

				$params = [
					'app_key'      => $appKey,
					'timestamp'    => $timestamp,
					'access_token' => $accessToken,
					'sign_method'  => 'sha256',
					'filter'       => 'all',
					'limit'        => $perPage,
					'offset'       => $offset,
				];

				if ($search !== '') {
					$params['search'] = $search;
				}

				ksort($params);

				$baseString = $api;
				foreach ($params as $k => $v) {
					$baseString .= $k . $v;
				}

				$params['sign'] = strtoupper(hash_hmac('sha256', $baseString, $appSecret));

				$url      = 'https://api.lazada.co.th/rest' . $api;
				$response = Http::get($url, $params)->json();

				$total    = (int) ($response['data']['total_products'] ?? 0);
				$lastPage = $perPage > 0 ? (int) ceil($total / $perPage) : 1;

				return response()->json(
					[
						'data'         => $response['data']['products'] ?? [],
						'total'        => $total,
						'current_page' => $page,
						'per_page'     => $perPage,
						'last_page'    => max(1, $lastPage),
					],
					200,
					[],
					JSON_UNESCAPED_UNICODE
				);
			}
		// old
		else if($pl['conditional1'] === 'sellerPaginate'){
			$api = '/seller/get';

			$timestamp = now()->timestamp * 1000;

			$params = [
				'app_key'      => $appKey,
				'timestamp'    => $timestamp,
				'access_token' => $accessToken,
				'sign_method'  => 'sha256',
			];

			ksort($params);

			$baseString = $api;
			foreach ($params as $k => $v) {
				$baseString .= $k . $v;
			}

			$params['sign'] = strtoupper(hash_hmac('sha256', $baseString, $appSecret));

			$url = 'https://api.lazada.co.th/rest' . $api;

			$response = Http::get($url, $params);

			return response()->json(
				$response->json(),
				200,
				[],
				JSON_UNESCAPED_UNICODE
			);
		}
		else if($pl['conditional1'] === 'financePaginate'){
			$api = '/finance/payout/status/get';

			$timestamp = now()->timestamp * 1000;

			// 🔥 ต้องเป็น string datetime
			// $createdAfter = now()
			// 	->subDays(7)
			// 	->format('Y-m-d\TH:i:sP');

			$createdAfter = now()
				->subMonth() // 👈 เปลี่ยนตรงนี้
				->format('Y-m-d\TH:i:sP')
			;

			$params = [
				'app_key'        => $appKey,
				'timestamp'      => $timestamp,
				'access_token'   => $accessToken,
				'sign_method'    => 'sha256',

				// ✅ REQUIRED
				'created_after'  => $createdAfter,
			];

			ksort($params);

			$baseString = $api;
			foreach ($params as $k => $v) {
				$baseString .= $k . $v;
			}

			$params['sign'] = strtoupper(
				hash_hmac('sha256', $baseString, $appSecret)
			);

			$url = 'https://api.lazada.co.th/rest' . $api;

			$response = Http::get($url, $params);

			return response()->json(
				$response->json(),
				200,
				[],
				JSON_UNESCAPED_UNICODE
			);
		}
		else if ($pl['conditional1'] === 'orderItemsPaginate') {

			$apiOrders = '/orders/get';
			$apiItems  = '/order/items/get';

			$limit  = 50;
			$offset = 0;

			$allOrders = [];
			$allItems  = [];

			do {

				// =========================
				// STEP 1: GET ORDERS (pagination)
				// =========================
				$paramsOrders = [
					'app_key'        => $appKey,
					'timestamp'      => now()->timestamp * 1000,
					'access_token'   => $accessToken,
					'sign_method'    => 'sha256',

					'created_after'  => now()->subDays(7)->format('Y-m-d\TH:i:sP'),

					'limit'          => $limit,
					'offset'         => $offset,
				];

				ksort($paramsOrders);

				$baseString = $apiOrders;
				foreach ($paramsOrders as $k => $v) {
					$baseString .= $k . $v;
				}

				$paramsOrders['sign'] = strtoupper(
					hash_hmac('sha256', $baseString, $appSecret)
				);

				$urlOrders = 'https://api.lazada.co.th/rest' . $apiOrders;

				$responseOrders = Http::get($urlOrders, $paramsOrders)->json();

				$orders = $responseOrders['data']['orders'] ?? [];

				// ถ้าไม่มี order แล้ว → หยุด
				if (empty($orders)) {
					break;
				}

				$allOrders = array_merge($allOrders, $orders);

				// =========================
				// STEP 2: LOOP ORDER → GET ITEMS
				// =========================
				foreach ($orders as $order) {

					$orderId = $order['order_id'];

					$paramsItems = [
						'app_key'      => $appKey,
						'timestamp'    => now()->timestamp * 1000,
						'access_token' => $accessToken,
						'sign_method'  => 'sha256',
						'order_id'     => $orderId,
					];

					ksort($paramsItems);

					$baseString = $apiItems;
					foreach ($paramsItems as $k => $v) {
						$baseString .= $k . $v;
					}

					$paramsItems['sign'] = strtoupper(
						hash_hmac('sha256', $baseString, $appSecret)
					);

					$urlItems = 'https://api.lazada.co.th/rest' . $apiItems;

					$responseItems = Http::get($urlItems, $paramsItems)->json();

					// $allItems[] = [
					// 	'order_id'   => $orderId,
					// 	'created_at' => $order['created_at'], // ⭐ เพิ่มตรงนี้
					// 	'items'      => $responseItems['data'] ?? []
					// ];

					$shipping = $order['address_shipping'] ?? [];

					$allItems[] = [
						'order_id'   => $orderId,
						'created_at' => $order['created_at'],

						// ✅ เพิ่มตรงนี้
						'customer' => $shipping,

						'items' => $responseItems['data'] ?? []
					];
				}

				$offset += $limit;

				// กัน loop ไม่จบ (optional)
				if ($offset > 5000) break;

			} while (count($orders) == $limit);

			return response()->json([
				'total_orders' => count($allOrders),
				'total_items'  => count($allItems),
				'data'         => $allItems,
			], 200, [], JSON_UNESCAPED_UNICODE);
		}
		// old
			// else if ($pl['conditional1'] === 'ordersGetPaginate') {

			// 	$apiOrders = '/orders/get';

			// 	$limit  = 50;
			// 	$offset = 0;

			// 	$allOrders = [];

			// 	do {

			// 		$paramsOrders = [
			// 			'app_key'        => $appKey,
			// 			'timestamp'      => now()->timestamp * 1000,
			// 			'access_token'   => $accessToken,
			// 			'sign_method'    => 'sha256',

			// 			'created_after'  => now()->subDays(7)->format('Y-m-d\TH:i:sP'),

			// 			'limit'          => $limit,
			// 			'offset'         => $offset,
			// 		];

			// 		ksort($paramsOrders);

			// 		$baseString = $apiOrders;
			// 		foreach ($paramsOrders as $k => $v) {
			// 			$baseString .= $k . $v;
			// 		}

			// 		$paramsOrders['sign'] = strtoupper(
			// 			hash_hmac('sha256', $baseString, $appSecret)
			// 		);

			// 		$urlOrders = 'https://api.lazada.co.th/rest' . $apiOrders;

			// 		$responseOrders = Http::get($urlOrders, $paramsOrders)->json();

			// 		$orders = $responseOrders['data']['orders'] ?? [];

			// 		if (empty($orders)) {
			// 			break;
			// 		}

			// 		// =========================
			// 		// 🔥 map + extract customer
			// 		// =========================
			// 		foreach ($orders as $order) {

			// 			$shipping = $order['address_shipping'] ?? [];

			// 			$allOrders[] = [
			// 				'order_id'   => $order['order_id'],
			// 				'created_at' => $order['created_at'],
			// 				'status'     => $order['statuses'] ?? null,
			// 				'buyer_id'   => $order['buyer_id'] ?? null,

			// 				'customer' => [
			// 					'name' => trim(
			// 						($shipping['first_name'] ?? '') . ' ' .
			// 						($shipping['last_name'] ?? '')
			// 					),
			// 					'phone' => $shipping['phone'] ?? null,

			// 					'address1' => $shipping['address1'] ?? null,
			// 					'address2' => $shipping['address2'] ?? null,
			// 					'district' => $shipping['city'] ?? null,
			// 					'province' => $shipping['region'] ?? null,
			// 					'postcode' => $shipping['post_code'] ?? null,

			// 					'address' => trim(
			// 						($shipping['address1'] ?? '') . ' ' .
			// 						($shipping['address2'] ?? '') . ' ' .
			// 						($shipping['city'] ?? '') . ' ' .
			// 						($shipping['region'] ?? '') . ' ' .
			// 						($shipping['post_code'] ?? '')
			// 					),
			// 				],
			// 			];
			// 		}

			// 		$offset += $limit;

			// 		if ($offset > 5000) break;

			// 	} while (count($orders) == $limit);

			// 	return response()->json([
			// 		'total_orders' => count($allOrders),
			// 		'data'         => $allOrders,
			// 	], 200, [], JSON_UNESCAPED_UNICODE);
			// }
		// old
		else if ($pl['conditional1'] === 'customerPaginate') {
			$apiOrders = '/orders/get';

			$limit  = 50;
			$offset = 0;

			$allOrders = [];

			do {

				// =========================
				// STEP 1: GET ORDERS
				// =========================
				$paramsOrders = [
					'app_key'        => $appKey,
					'timestamp'      => now()->timestamp * 1000,
					'access_token'   => $accessToken,
					'sign_method'    => 'sha256',

					'created_after'  => now()->subDays(7)->format('Y-m-d\TH:i:sP'),

					'limit'          => $limit,
					'offset'         => $offset,
				];

				ksort($paramsOrders);

				$baseString = $apiOrders;
				foreach ($paramsOrders as $k => $v) {
					$baseString .= $k . $v;
				}

				$paramsOrders['sign'] = strtoupper(
					hash_hmac('sha256', $baseString, $appSecret)
				);

				$urlOrders = 'https://api.lazada.co.th/rest' . $apiOrders;

				$responseOrders = Http::get($urlOrders, $paramsOrders)->json();

				$orders = $responseOrders['data']['orders'] ?? [];

				// ถ้าไม่มี order → หยุด
				if (empty($orders)) {
					break;
				}

				// =========================
				// STEP 2: PUSH DATA (ไม่ map)
				// =========================
				foreach ($orders as $order) {

					$allOrders[] = [
						'order_id'   => $order['order_id'] ?? null,
						'created_at' => $order['created_at'] ?? null,
						'status'     => $order['statuses'] ?? null,
						'buyer_id'   => $order['buyer_id'] ?? null,

						// 🔥 ใช้ raw ตรง ๆ
						'customer' => $order['address_shipping'] ?? [],

						// 🔥 optional: เก็บ raw ทั้ง order
						'raw' => $order,
					];
				}

				$offset += $limit;

				// กัน loop ยาวเกิน
				if ($offset > 5000) break;

			} while (count($orders) == $limit);

			return response()->json([
				'total_orders' => count($allOrders),
				'data'         => $allOrders,
			], 200, [], JSON_UNESCAPED_UNICODE);
		}
	}
	public function index(){
		return Inertia::render('api/lazada/index');
	}
	public function report($pl){
		$pl = [
			...$pl,

			'conditional1' => data_get(
				$pl,
				'conditional1',
				null
			)
		];

		$appKey      = '137655';
		$appSecret   = 'jXspJ9fXayIXT2XsL5sbIFX2vECiKqTr';
		$accessToken = '50000401708i4enqbxqi1882fa858fEU8m0uDkiNo2DuVBebjopBPsZwsMf8R32L';

		if($pl['conditional1'] === 'productsPaginate'){
			// api
				$api = '/products/get';

				$timestamp = now()->timestamp * 1000;

				$params = [
					'app_key'      => $appKey,
					'timestamp'    => $timestamp,
					'access_token' => $accessToken,
					'sign_method'  => 'sha256',

					// 🔥 ต้องมี
					'filter' => 'all',   // all / live / inactive
					'limit'  => 10,      // จำนวนต่อหน้า
					'offset' => 0,       // หน้าแรก
				];

				ksort($params);

				$baseString = $api;
				foreach ($params as $k => $v) {
					$baseString .= $k . $v;
				}

				$params['sign'] = strtoupper(hash_hmac('sha256', $baseString, $appSecret));

				$url = 'https://api.lazada.co.th/rest' . $api;

				$response = Http::get($url, $params);
			// api

			$mF = $this->mF;

			$query = [
				'connection' =>    $this->fnGlobals['connection']([
					'connection' => $mF['SLKSysTRFormat']['Connection']
				]),
			];

			// ชื่อบริษัท
				$SLKConfigurations = (array) $query['connection']
					->table(
						'SLKConfigurations'
					)
					->select([
						'CompanyName',
						'CompanyNameEng',
						'Address',
						'ManagerName',
						'TaxNumber',
						'DefaultTaxRate',
					])
					->first()
				;
			// ชื่อบริษัท

			return [
				'excel'    =>    Exports\Api\Lazada\Products::class,
				'filename' =>    'products',

				'data' => [
					'loopData' =>    $response->json(),
					'SLKConfigurations' =>    $SLKConfigurations,
				],
				'pdf' => [
					'view'   =>    'pdf.api.lazada.products',
					'format' =>    [
						'page' => [
							'y'            =>    '223mm',
							'x'            =>    '210mm',
							'paper_format' =>    'A4',
						],
						'page_direction' => 'landscape'
					]
				],
			];
		}
		else if ($pl['conditional1'] === 'customerPaginate') {
			// api
				$apiOrders = '/orders/get';

				$limit  = 50;
				$offset = 0;

				$allOrders = [];

				do {

					// =========================
					// STEP 1: GET ORDERS
					// =========================
					$paramsOrders = [
						'app_key'        => $appKey,
						'timestamp'      => now()->timestamp * 1000,
						'access_token'   => $accessToken,
						'sign_method'    => 'sha256',

						'created_after'  => now()->subDays(7)->format('Y-m-d\TH:i:sP'),

						'limit'          => $limit,
						'offset'         => $offset,
					];

					ksort($paramsOrders);

					$baseString = $apiOrders;
					foreach ($paramsOrders as $k => $v) {
						$baseString .= $k . $v;
					}

					$paramsOrders['sign'] = strtoupper(
						hash_hmac('sha256', $baseString, $appSecret)
					);

					$urlOrders = 'https://api.lazada.co.th/rest' . $apiOrders;

					$responseOrders = Http::get($urlOrders, $paramsOrders)->json();

					$orders = $responseOrders['data']['orders'] ?? [];

					// ถ้าไม่มี order → หยุด
					if (empty($orders)) {
						break;
					}

					// =========================
					// STEP 2: PUSH DATA (ไม่ map)
					// =========================
					foreach ($orders as $order) {

						$allOrders[] = [
							'order_id'   => $order['order_id'] ?? null,
							'created_at' => $order['created_at'] ?? null,
							'status'     => $order['statuses'] ?? null,
							'buyer_id'   => $order['buyer_id'] ?? null,

							// 🔥 ใช้ raw ตรง ๆ
							'customer' => $order['address_shipping'] ?? [],

							// 🔥 optional: เก็บ raw ทั้ง order
							'raw' => $order,
						];
					}

					$offset += $limit;

					// กัน loop ยาวเกิน
					if ($offset > 5000) break;

				} while (count($orders) == $limit);
			// api

			$mF = $this->mF;

			$query = [
				'connection' =>    $this->fnGlobals['connection']([
					'connection' => $mF['SLKSysTRFormat']['Connection']
				]),
			];

			// ชื่อบริษัท
				$SLKConfigurations = (array) $query['connection']
					->table(
						'SLKConfigurations'
					)
					->select([
						'CompanyName',
						'CompanyNameEng',
						'Address',
						'ManagerName',
						'TaxNumber',
						'DefaultTaxRate',
					])
					->first()
				;
			// ชื่อบริษัท

			return [
				'excel'    =>    Exports\Api\Lazada\Customer::class,
				'filename' =>    'ordersGet',

				'data' => [
					'loopData'          =>    $allOrders,
					'SLKConfigurations' =>    $SLKConfigurations,
				],
				'pdf' => [
					'view'   =>    'pdf.api.lazada.customer',
					'format' =>    [
						'page' => [
							'y'            =>    '223mm',
							'x'            =>    '210mm',
							'paper_format' =>    'A4',
						],
						'page_direction' => 'landscape'
					]
				],
			];
		}
		else if($pl['conditional1'] === 'financePaginate'){
			// api
				$api = '/finance/payout/status/get';

				$timestamp = now()->timestamp * 1000;

				// 🔥 ต้องเป็น string datetime
				// $createdAfter = now()
				// 	->subDays(7)
				// 	->format('Y-m-d\TH:i:sP');

				$createdAfter = now()
					->subMonth() // 👈 เปลี่ยนตรงนี้
					->format('Y-m-d\TH:i:sP')
				;

				$params = [
					'app_key'        => $appKey,
					'timestamp'      => $timestamp,
					'access_token'   => $accessToken,
					'sign_method'    => 'sha256',

					// ✅ REQUIRED
					'created_after'  => $createdAfter,
				];

				ksort($params);

				$baseString = $api;
				foreach ($params as $k => $v) {
					$baseString .= $k . $v;
				}

				$params['sign'] = strtoupper(
					hash_hmac('sha256', $baseString, $appSecret)
				);

				$url = 'https://api.lazada.co.th/rest' . $api;

				$response = Http::get($url, $params);
			// api

			$mF = $this->mF;

			$query = [
				'connection' =>    $this->fnGlobals['connection']([
					'connection' => $mF['SLKSysTRFormat']['Connection']
				]),
			];

			// ชื่อบริษัท
				$SLKConfigurations = (array) $query['connection']
					->table(
						'SLKConfigurations'
					)
					->select([
						'CompanyName',
						'CompanyNameEng',
						'Address',
						'ManagerName',
						'TaxNumber',
						'DefaultTaxRate',
					])
					->first()
				;
			// ชื่อบริษัท

			return [
				'excel'    => Exports\Api\Lazada\Finance::class,
				'filename' => 'Finance',

				'data' => [
					'SLKConfigurations' =>    $SLKConfigurations,
					'loopData' => $response->json(), // ✅ full data + flat
				],

				'pdf' => [
					'view'   =>    'pdf.api.lazada.finance',
					'format' =>    [
						'page' => [
							'y'            =>    '223mm',
							'x'            =>    '210mm',
							'paper_format' =>    'A4',
						],
						'page_direction' => 'landscape'
					]
				],
			];
		}
		else if ($pl['conditional1'] === 'orderItemsPaginate') {
			// api
				// =========================
				// HELPER: flatten array
				// =========================
				function flattenArray($array, $prefix = '')
				{
					$result = [];

					foreach ($array as $key => $value) {

						$newKey = $prefix ? $prefix . '_' . $key : $key;

						if (is_array($value)) {
							$result += flattenArray($value, $newKey);
						} else {
							$result[$newKey] = $value;
						}
					}

					return $result;
				}

				$apiOrders = '/orders/get';
				$apiItems  = '/order/items/get';

				$limit  = 50;
				$offset = 0;

				$rows = [];

				do {

					// =========================
					// STEP 1: GET ORDERS
					// =========================
					$paramsOrders = [
						'app_key'        => $appKey,
						'timestamp'      => (int)(microtime(true) * 1000),
						'access_token'   => $accessToken,
						'sign_method'    => 'sha256',

						'created_after'  => now()->subDays(7)->format('Y-m-d\TH:i:sP'),

						'limit'          => $limit,
						'offset'         => $offset,
					];

					ksort($paramsOrders);

					$baseString = $apiOrders;
					foreach ($paramsOrders as $k => $v) {
						$baseString .= $k . $v;
					}

					$paramsOrders['sign'] = strtoupper(
						hash_hmac('sha256', $baseString, $appSecret)
					);

					$urlOrders = 'https://api.lazada.co.th/rest' . $apiOrders;

					$responseOrders = Http::get($urlOrders, $paramsOrders)->json();

					$orders = $responseOrders['data']['orders'] ?? [];

					if (empty($orders)) {
						break;
					}

					// =========================
					// STEP 2: LOOP ORDER → ITEMS → FLATTEN
					// =========================
					foreach ($orders as $order) {

						$orderId = $order['order_id'];

						$paramsItems = [
							'app_key'      => $appKey,
							'timestamp'    => (int)(microtime(true) * 1000),
							'access_token' => $accessToken,
							'sign_method'  => 'sha256',
							'order_id'     => $orderId,
						];

						ksort($paramsItems);

						$baseString = $apiItems;
						foreach ($paramsItems as $k => $v) {
							$baseString .= $k . $v;
						}

						$paramsItems['sign'] = strtoupper(
							hash_hmac('sha256', $baseString, $appSecret)
						);

						$urlItems = 'https://api.lazada.co.th/rest' . $apiItems;

						$responseItems = Http::get($urlItems, $paramsItems)->json();

						if (!isset($responseItems['data'])) {
							continue;
						}

						$items    = $responseItems['data'];
						$shipping = $order['address_shipping'] ?? [];

						// flatten order + customer
						$orderFlat    = flattenArray($order, 'order');
						$customerFlat = flattenArray($shipping, 'customer');

						foreach ($items as $item) {

							// flatten item
							$itemFlat = flattenArray($item, 'item');

							// merge ทั้งหมด
							$rows[] = array_merge(
								$orderFlat,
								$customerFlat,
								$itemFlat
							);
						}
					}

					$offset += $limit;

					if ($offset > 5000) break;

				} while (count($orders) == $limit);
			// api

			$mF = $this->mF;

			$query = [
				'connection' =>    $this->fnGlobals['connection']([
					'connection' => $mF['SLKSysTRFormat']['Connection']
				]),
			];

			// ชื่อบริษัท
				$SLKConfigurations = (array) $query['connection']
					->table(
						'SLKConfigurations'
					)
					->select([
						'CompanyName',
						'CompanyNameEng',
						'Address',
						'ManagerName',
						'TaxNumber',
						'DefaultTaxRate',
					])
					->first()
				;
			// ชื่อบริษัท

			return [
				'excel'    => Exports\Api\Lazada\OrderItems::class,
				'filename' => 'orderItems',

				'data' => [
					'SLKConfigurations' =>    $SLKConfigurations,
					'loopData' => $rows, // ✅ full data + flat
				],

				'pdf' => [
					'view'   =>    'pdf.api.lazada.order-items',
					'format' =>    [
						'page' => [
							'y'            =>    '223mm',
							'x'            =>    '210mm',
							'paper_format' =>    'A4',
						],
						'page_direction' => 'landscape'
					]
				],
			];
		}
		else {
			throw new UserMessageException(
				'ไม่พบประเภทรายงานที่ระบุ',
				422
			);
		}
	}
	public function excelDownload(Request $req){
		$pl = json_decode(
			$req->input(
				'obj',
				"{}"
			),
			true
		);
		if(!is_array($pl)){
			return response()->json(
				[
					'message' => 'รูปแบบข้อมูลที่ส่งมาไม่ถูกต้อง',
				],
				400
			);
		}

		$data = $this->report($pl);
		Log::info("{$data['filename']}.xlsx");

		return Excel::download(
			new $data['excel'](
				$data['data']
			),
			"{$data['filename']}.xlsx"
		);
	}
	public function pdfCalculate(Request $req){
		$pl = json_decode(
			$req->input(
				'obj',
				"{}"
			),
			true
		);
		if(!is_array($pl)){
			return response()->json(
				[
					'message' => 'รูปแบบข้อมูลที่ส่งมาไม่ถูกต้อง',
				],
				400
			);
		}

		return app('myPdf')->calculate([
			'type'     =>    'cache',
			'cacheKey' =>    'Intrepid:WorkingPaperRevenueTypeSummary:Index',
			'data'     =>    $this->report($pl)
		]);
	}
	public function pdfPreview(Request $req){
		$payload = json_decode(
			$req->payload,
			true
		);
		$cacheKey  = $payload['cacheKey'];

		$baseData = Cache::store('db_center_cache')
			->get(Set::mykey().":Intrepid:WorkingPaperRevenueTypeSummary:Index:pdf")
		;
		$subData = Cache::store('db_center_cache')
			->get(Set::mykey().":Intrepid:WorkingPaperRevenueTypeSummary:Index:pdf:part:{$cacheKey}")
		;

		if(
			$baseData
			&&
			$subData
		){
			$myarray    =    $subData;
			$data       =    $myarray['data'];
			$filename   =    $myarray['filename'];
			$startPages =    $myarray['เริ่มหน้าที่'];
			$endGroup   =    $myarray['endGroup'] ?? false;

			$baseData['data']['loopData'] = $data;

			$html =
				view(
					$baseData['pdf']['view'],
					[
						'endGroup' =>    $endGroup,
						'format'   =>    $baseData['pdf']['format'],

						'playlod'    =>    $baseData,
						'totalPages' =>    $baseData['totalPages'],
						'startPages' =>    $startPages,     // totalPages ไม่ -1    แต่ startPages ปกติจะ -1
					]
				)
				->render()
			;
			$base = (
				tap(
					Browsershot::html($html)
						->setNodeBinary(config('browsershot.node_binary'))
						->setNpmBinary(config('browsershot.npm_binary'))
					,
					function (Browsershot $shot) {
						if ($chrome = config('browsershot.chrome_path')) {
							$shot->setChromePath($chrome);
						}
					}
				)
				->setOption('baseURL', config('app.url'))
				->showBackground()
				->emulateMedia('print')
				->setOption('preferCSSPageSize', true)
				->setDelay(5000)
			);

			$consoleMessages = (clone $base)->consoleMessages();
			$pageErrors      = (clone $base)->pageErrors();
			$failedRequests  = (clone $base)->failedRequests();

			Log::info([
				$consoleMessages,
				$pageErrors,
				$failedRequests,
			]);

			// html
				// $chromium = (
				// tap(
				//     Browsershot::html($html)
				//         ->setNodeBinary(config('browsershot.node_binary'))
				//         ->setNpmBinary(config('browsershot.npm_binary'))
				//     ,
				//     function (Browsershot $shot) {
				//         if ($chrome = config('browsershot.chrome_path')) {
				//             $shot->setChromePath($chrome);
				//         }
				//     }
				// )
				//     ->emulateMedia('print')
				//     ->setOption('preferCSSPageSize', true)
				//     ->setDelay(2000)
				// );

				// // ดึง HTML หลังจาก JS รันเสร็จ
				// $renderedHtml = $chromium->bodyHtml();
				// // เซฟเป็นไฟล์
				// $filePath = storage_path('app/public/reports/sales-report-rendered.html');
				// file_put_contents($filePath, $renderedHtml);
			// html

			return response(
				(clone $base)->pdf(),
				200,
				[
					'Content-Type'        => 'application/pdf',
					'Content-Disposition' => 'inline; filename="preview.pdf"',
				]
			);
		}
	}
	public function checkToken(){
		$userId = session('index_login.id');
		if (
			!$userId
		) {
			return response()->json([
				'message' => 'User not found'
			], 404);
		}

		$existing = DB::table('lazada_accounts')
			->where('user_id', $userId)
			->first()
		;

		if ($existing) {
			return [
				'canToken' => true,
			];
		}
		else {
			return [
				'canToken' => false,
			];
		}

	}
	public function save(Request $req){
		$pl = json_decode(
			$req->input(
				'obj',
				"{}"
			),
			true
		);
		if(!is_array($pl)){
			return response()->json(
				[
					'message' => 'รูปแบบข้อมูลที่ส่งมาไม่ถูกต้อง',
				],
				400
			);
		}
		$pl = [
			...$pl,

			'conditional1' => data_get(
				$pl,
				'conditional1',
				null
			)
		];

		if($pl['conditional1'] === 'all'){
			// data: ดึง orders จาก Lazada /orders/get
				$appKey      =    $this->appKey;
				$appSecret   =    $this->appSecret;
				$accessToken =    $this->accessToken;

				$apiOrders = '/orders/get';

				$paramsOrders = [
					'app_key'       => $appKey,
					'timestamp'     => (int)(microtime(true) * 1000),
					'access_token'  => $accessToken,
					'sign_method'   => 'sha256',
					'created_after' => now()->subDays(30)->format('Y-m-d\TH:i:sP'),
					'limit'         => 1,
					'offset'        => 0,
				];

				ksort($paramsOrders);

				$baseString = $apiOrders;
				foreach ($paramsOrders as $k => $v) {
					$baseString .= $k . $v;
				}

				$paramsOrders['sign'] = strtoupper(
					hash_hmac('sha256', $baseString, $appSecret)
				);

				$responseOrders = Http::get(
					'https://api.lazada.co.th/rest' . $apiOrders,
					$paramsOrders
				)->json();

				$allOrders = $responseOrders['data']['orders'] ?? [];

				Log::info('[Lazada] order_id', [
					'order_id' => $allOrders[0]['order_id'] ?? null,
				]);
			// data: ดึง orders จาก Lazada /orders/get

			// SLKARINVOICE
				DB::beginTransaction();

				try {
					foreach ($allOrders as $order) {
						$docNo  = (string) ($order['order_id'] ?? '');

						if ($docNo === '') {
							continue;
						}

						$shipping = $order['address_shipping'] ?? [];

						$arName = trim(
							($shipping['first_name'] ?? '') . ' ' .
							($shipping['last_name']  ?? '')
						);
						$arAddress = trim(implode(' ', array_filter([
							$shipping['address1'] ?? '',
							$shipping['address2'] ?? '',
							$shipping['city']      ?? '',
							$shipping['region']    ?? '',
							$shipping['post_code'] ?? '',
						])));

						$totalAmount = (float) ($order['price'] ?? 0);
						$subtotal    = round($totalAmount / 1.07, 2);
						$vat         = round($totalAmount - $subtotal, 2);

						$docDate = $order['created_at']
							? Carbon::parse($order['created_at'])->format('Y-m-d H:i:s')
							: now()
						;

						$data = [
							'docdate'         => $docDate,
							'arcode'          => 'LAZADA',
							'arname'          => $arName    ?: 'LAZADA',
							'araddress'       => $arAddress ?: null,
							'taxrate'         => 7,
							'sumofitemamount' => $subtotal,
							'taxamount'       => $vat,
							'totalamount'     => $totalAmount,
							'netdebtamount'   => $totalAmount,
							'homeamount'      => $totalAmount,
							'billtype'        => 1,
							'iscompletesave'  => 1,
							'isexport'        => 1,
						];

						$exists = DB::table('SLKARINVOICE')
							->where('docno', $docNo)
							->exists()
						;

						if ($exists) {
							DB::table('SLKARINVOICE')
								->where('docno', $docNo)
								->update($data)
							;
						}
						else {
							DB::table('SLKARINVOICE')
								->insert(array_merge([
									'docno'          => $docNo,
									'creatorcode'    => 'SYSTEM',
									'createdatetime' => now(),
								], $data))
							;
						}

						Log::info("[Lazada] SLKARINVOICE upsert docno={$docNo}");
					}

					DB::commit();
				}
				catch (\Throwable $e) {
					DB::rollBack();
					throw $e;
				}
			// SLKARINVOICE

			return response()->json([
				'message' => 'บันทึกสำเร็จ',
				// 'total'   => count($allOrders),
			]);
		}
	}
}
