<?php
namespace App\Http\Controllers\Api\Lazada\Order;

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

class Index extends BaseController {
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

		if ($pl['conditional1'] === 'orderPaginate') {
			$payload = $this->lazadaOrderPaginatePayload($pl);

			return response()->json(
				$payload,
				200,
				[],
				JSON_UNESCAPED_UNICODE
			);
		}

		if ($pl['conditional1'] === 'orderItemsByOrder') {
			$orderId = data_get($pl, 'order_id');
			if ($orderId === null || $orderId === '') {
				return response()->json(
					[
						'message' => 'ต้องระบุ order_id',
					],
					422,
					[],
					JSON_UNESCAPED_UNICODE
				);
			}

			$apiItems = '/order/items/get';

			$paramsItems = [
				'app_key'      => $appKey,
				'timestamp'    => (int) (microtime(true) * 1000),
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

			$urlItems       = 'https://api.lazada.co.th/rest' . $apiItems;
			$responseItems  = Http::get($urlItems, $paramsItems)->json();
			$items          = [];
			if (
				is_array($responseItems)
				&&
				isset($responseItems['data'])
				&&
				is_array($responseItems['data'])
			) {
				$items = $responseItems['data'];
			}

			return response()->json(
				[
					'data' => $items,
				],
				200,
				[],
				JSON_UNESCAPED_UNICODE
			);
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
	public function updateOrdersInDatabase(Request $req){
		// date
			$pl = json_decode($req->input('obj', '{}'), true);
			$dateFrom = data_get($pl, 'dateFrom');
			$dateTo   = data_get($pl, 'dateTo');

			if (!$dateFrom || !$dateTo) {
				return response()->json(['message' => 'กรุณาระบุช่วงวันที่'], 400, [], JSON_UNESCAPED_UNICODE);
			}

			try {
				$dateFrom = Carbon::createFromFormat('Y-m-d', $dateFrom)->startOfDay();
				$dateTo   = Carbon::createFromFormat('Y-m-d', $dateTo)->endOfDay();
			} catch (\Throwable $e) {
				return response()->json(['message' => 'รูปแบบวันที่ไม่ถูกต้อง'], 400, [], JSON_UNESCAPED_UNICODE);
			}

			$createdAfter  = $dateFrom->format('Y-m-d\TH:i:sP');
			$createdBefore = $dateTo->format('Y-m-d\TH:i:sP');
		// date

		$appKey      = $this->appKey;
		$appSecret   = $this->appSecret;
		$accessToken = $this->accessToken;

		// orders/get
			// ตรวจสอบจํานวน
				// url
					$apiOrders = '/orders/get';
					$paramsOrders = [
						'app_key'        =>    $appKey,
						'timestamp'      =>    (int) (microtime(true) * 1000),
						'access_token'   =>    $accessToken,
						'sign_method'    =>    'sha256',
						'created_after'  =>    $createdAfter,
						'created_before' =>    $createdBefore,
						'limit'          =>    1,
						'offset'         =>    0,
					];

					ksort($paramsOrders);
					$baseString = $apiOrders;
					foreach ($paramsOrders as $k => $v) {
						$baseString .= $k . $v;
					}
					$paramsOrders['sign'] = strtoupper(
						hash_hmac('sha256', $baseString, $appSecret)
					);
				// url

				// response
					$responseOrders =    Http::get('https://api.lazada.co.th/rest' . $apiOrders, $paramsOrders);
					$ordersData     =    $responseOrders->json();
				// response

				// totalCount
					$totalCount = 0;

					if (
						isset($ordersData['data']['count_total'])
					) {
						$totalCount = (int) $ordersData['data']['count_total'];
					}
					elseif (
						isset($ordersData['data']['countTotal'])
					) {
						$totalCount = (int) $ordersData['data']['countTotal'];
					}
					else {
						$totalCount = 0;
					}
				// totalCount

				// db count
					$dbCount = DB::table('SLKARINVOICE_test')
						->whereBetween('DocDate', [
							$dateFrom->format('Y-m-d H:i:s'),
							$dateTo->format('Y-m-d H:i:s'),
						])
						->count()
					;
				// db count

				if(
					$dbCount === $totalCount
				){
					Log::info("จำนวนข้อมูลในฐานข้อมูลตรงกับจำนวนที่ดึงมาจาก Lazada ({$totalCount} รายการ) ไม่จำเป็นต้องอัปเดต");
					return;
				}
				else {
					Log::info("จำนวนข้อมูลในฐานข้อมูล ({$dbCount} รายการ) ไม่ตรงกับจำนวนที่ดึงมาจาก Lazada ({$totalCount} รายการ) จำเป็นต้องอัปเดต");
				}
			// ตรวจสอบจํานวน

			$allOrders   = []
				// เก็บออเดอร์ทั้งหมดที่ดึงมา (ข้อมูลดิบ)

				// [
				// 	{
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 		'items': [
				// 			{
				// 				'item_id': '1234567890',
				// 			}
				// 		]
				// 	},
				// 	{
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 		'items': [
				// 			{
				// 				'item_id': '1234567890',
				// 			}
				// 		]
				// 	},
				// ]
			;
			// ดึงข้อมูลจาก Lazada
				$fetchLimit  = 100;	// Lazada API กำหนด limit สูงสุดที่ 100
				$fetchOffset = 0;	// เริ่มที่ offset 0

				do {
					// url
						$fetchParams = [ // เก็บพารามิเตอร์ที่จะยิง Lazada API ในรอบนี้
							// Common Parameters
							'app_key'        => $appKey,
							'timestamp'      => (int) (microtime(true) * 1000),
							'access_token'   => $accessToken,
							'sign_method'    => 'sha256',

							// Parameters
							'created_after'  => $createdAfter,
							'created_before' => $createdBefore,
							'limit'          => $fetchLimit,
							'offset'         => $fetchOffset,
						];

						ksort($fetchParams);

						$fetchBase = $apiOrders; // เก็บสตริงสำหรับสร้างลายเซ็น sign
						foreach ($fetchParams as $k => $v) {
							$fetchBase .= $k . $v;
						}

						$fetchParams['sign'] = strtoupper(
							hash_hmac('sha256', $fetchBase, $appSecret)
						);
					// url

					// response
						$fetchResponse = Http:: // เก็บ response JSON ที่ได้จาก Lazada API
							get(
								'https://api.lazada.co.th/rest' . $apiOrders,
								$fetchParams
							)
							->json()
						;
					// response

					// orders
						$batch = $fetchResponse['data']['orders'] ?? []; // เก็บ orders เฉพาะรอบปัจจุบัน

						if ($batch === []) {
							break;
						}
					// orders

					$allOrders    =    array_merge($allOrders, $batch);    // รวมกับชุดก่อนหน้า
					$fetchOffset +=    $fetchLimit;                        // เลื่อนไปชุดถัดไป

					if (
						$totalCount > 0
						&&
						count($allOrders) >= $totalCount		// ถ้าดึงครบจำนวนที่คาดหวังแล้ว
					) {
						break;
					}
				}
				while (
					count($batch) === $fetchLimit

					// ถ้า count($batch) === 100 	→ TRUE 		→ loop ต่อ
					// ถ้า count($batch) !== 100 	→ FALSE 	→ loop หยุด
				);
			// ดึงข้อมูลจาก Lazada

			$ordersByDocNo = []
				// เก็บข้อมูล order ตาม docNo

				// [
				// 	'docNo1': {
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 		'items': [
				// 			{
				// 				'item_id': '1234567890',
				// 			}
				// 		]
				// 	},
				// 	'docNo2': {
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 		'items': [
				// 			{
				// 				'item_id': '1234567890',
				// 			}
				// 		]
				// 	},
				// ]
			;
			// ตั้ง order_number เป็นคีย์
				foreach ($allOrders as $order) { // $order = ข้อมูลออเดอร์ 1 รายการจาก Lazada
					// order_number
						$orderNumber = '';

						if (
							isset($order['order_number'])
						) {
							$orderNumber = (string) $order['order_number'];
						}
						elseif (
							isset($order['order_id'])
						) {
							$orderNumber = (string) $order['order_id'];
						}
						else {
							$orderNumber = '';
						}

						if (
							$orderNumber === ''
						) {
							continue;
						}
					// order_number

					$docNo = substr(
						preg_replace('/[^\x20-\x7E]/', '', $orderNumber),
						0,
						20
					);
					$ordersByDocNo[$docNo] =    $order;
				}
			// ตั้ง order_number เป็นคีย์

			$existingDocNos =    []
				// เก็บ docNo ที่มีอยู่ในฐานข้อมูล

				// [
				// 	'docNo1': true,
				// 	'docNo2': true,
				// ]
			;
			// หา order_number ที่มีในตาราง
				$docNos         =    array_keys($ordersByDocNo);    // เก็บ docNo ทั้งหมด

				foreach (array_chunk($docNos, 1000) as $docNoChunk) {
					$chunkExisting = DB::table('SLKARINVOICE_test')
						->whereIn('DocNo', $docNoChunk)
						->pluck('DocNo')
						->all()
					;

					foreach ($chunkExisting as $existingDocNo) {
						$key = (string) $existingDocNo;
						$existingDocNos[$key] = true;	// เก็บข้อมูลที่มีอยู่ในฐานข้อมูล
					}
				}
			// หา order_number ที่มีในตาราง

			$missingDocNos = []
			    // เก็บเลขที่เอกสารที่ไม่มีในฐานข้อมูล

				// [
				// 	'docNo1': '1234567890',
				// 	'docNo2': '1234567890',
				// ]
			;
			$missingOrdersByDocNo = []
				// เก็บเฉพาะ order ที่ยังไม่มีในฐานข้อมูล

				// [
				// 	'docNo1': {
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 		'items': [
				// 			{
				// 				'item_id': '1234567890',
				// 			}
				// 		]
				// 	},
				// 	'docNo2': {
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 		'items': [
				// 			{
				// 				'item_id': '1234567890',
				// 			}
				// 		]
				// 	},
				// ]
			;
			// กรองข้อมูลให้เหลือเฉพาะส่วนที่ไม่มีในตาราง
				$skippedCount =    0;       // เก็บจำนวนข้อมูลที่ข้าม

				foreach ($ordersByDocNo as $docNo => $order) {
					if (
						isset($existingDocNos[$docNo])

						// ถ้ามีอยู่ในฐานข้อมูลแล้ว → ข้าม
					) {
						$skippedCount++;	// เพิ่มจำนวนข้อมูลที่ข้าม
						continue;
					}

					$missingDocNos[]              =    $docNo;
					$missingOrdersByDocNo[$docNo] =    $order;
				}
			// กรองข้อมูลให้เหลือเฉพาะส่วนที่ไม่มีในตาราง

			$insertRows = []
				// เก็บข้อมูลที่จะสร้างในฐานข้อมูล

				// [
				// 	'DocNo': '1234567890',
				// 	'DocDate': '2021-01-01 00:00:00',
				// 	'ArCode': '1234567890',
				// ],
				// [
				// 	'DocNo': '1234567890',
				// 	'DocDate': '2021-01-01 00:00:00',
				// 	'ArCode': '1234567890',
				// ],
			;
			// กรองข้อมูลพร้อมเพิ่มลงตาราง
				foreach ($missingOrdersByDocNo as $docNo => $order) {
					// docDate, created_at
						$docDate = now()->format('Y-m-d H:i:s'); // เก็บวันที่เอกสาร (ค่าเริ่มต้นเป็นเวลาปัจจุบัน)

						try {
							if (
								!empty($order['created_at'])
							) {
								$docDate = Carbon::parse($order['created_at'])
									->format('Y-m-d H:i:s')
								;
							}
						}
						catch (\Throwable $e) {
							// ใช้เวลาปัจจุบันแทน หาก parse created_at ไม่ได้
						}
					// docDate, created_at

					$insertRows[] = [
						'DocNo'   => $docNo,
						'DocDate' => $docDate,
						'ArCode'  => $docNo,
					];
				}

				$preparedTotal = count($insertRows); // จำนวนข้อมูลที่เตรียมไว้ในขั้นตอนสุดท้าย
			// กรองข้อมูลพร้อมเพิ่มลงตาราง

			// insert
				if (
					$insertRows !== []

					// ถ้ามีข้อมูลที่จะสร้างในฐานข้อมูล
				) {
					DB::table('SLKARINVOICE_test')
						->insert($insertRows)

						// เพิ่มข้อมูล api lazada ที่ไม่มีอยู่ในฐานข้อมูล
						// ลงฐานข้อมูล
					;
				}
			// insert
		// orders/get

		// orders/items/get
			$missingOrdersFromAllOrders = []
				// เก็บข้อมูลออเดอร์ที่ docNo อยู่ใน missingDocNos

				// [
				// 	{
				// 		'order_number': '1234567890',
				// 		'order_id': '1234567890',
				// 		'created_at': '2021-01-01 00:00:00',
				// 	},
				// ]
			;
			// ตั้งค่า
				$missingDocNoLookup = array_fill_keys($missingDocNos, true)
					// [
					// 	'docNo1' => true,
					// 	'docNo2' => true,
					// ]
				;

				foreach ($allOrders as $order) {
					// order_number
						$orderNumber = (string) ($order['order_number'] ?? $order['order_id'] ?? '');

						if ($orderNumber === '') {
							continue;
						}
					// order_number

					$docNo = substr(
						preg_replace('/[^\x20-\x7E]/', '', $orderNumber),
						0,
						20
					);

					if (
						$docNo === ''
						||
						!isset($missingDocNoLookup[$docNo])

						// ถ้า docNo ไม่มี
						// หรือ ไม่อยู่ใน missingDocNoLookup
						//  → ข้าม
					) {
						continue;
					}

					$missingOrdersFromAllOrders[] = $order;
				}
			// ตั้งค่า

			// ดึงข้อมูล
				$apiItems = '/orders/items/get';

				// order_id
					$missingOrderIds = []
						// เก็บ order_id ที่ยังไม่มีในฐานข้อมูล

						// [
						// 	'1234567890' => true,
						// 	'1234567890' => true,
						// ]
					;

					foreach ($missingOrdersFromAllOrders as $order) {
						// order_id
							$orderId = (string) ($order['order_id'] ?? '');

							if ($orderId === '') {
								continue;
							}
						// order_id

						$missingOrderIds[$orderId] = true;
					}
				// order_id

				$missingOrderIds = array_keys($missingOrderIds)
					// [
					// 	'1234567890',
					// 	'1234567890',
					// ]
				;

				$allOrderItems = []
					// [
					// 	{
					// 		"order_number": "300029225",
					// 		"order_id": "32793",
					// 	},
					// 	{
					// 		"order_number": "300029225",
					// 		"order_id": "32793",
					// 	},
					// ]

					// ทั้งหมด
				;
				foreach (array_chunk($missingOrderIds, 50) as $orderIdChunk) {
					// อธิบาย
						// $missingOrderIds = [
						// 	'1001',
						// 	'1002',
						// 	'1003',
						// 	'1004',
						// 	'1005',
						// ];

						// ถ้าเขียน
						// 		foreach (array_chunk($missingOrderIds, 2) as $orderIdChunk) {
						// 			print_r($orderIdChunk);
						// 		}

						// ผลลัพธ์แต่ละรอบจะเป็น
							// รอบที่ 1
								// [
								// 	'1001',
								// 	'1002',
								// ]

							// รอบที่ 2
								// [
								// 	'1003',
								// 	'1004',
								// ]

							// รอบที่ 3
								// [
								// 	'1005',
								// ]

						// ดังนั้น $orderIdChunk เป็น array ครับ
					// อธิบาย

					// url
						$orderIdsParam = '[' . implode(',', $orderIdChunk) . ']'
							// $orderIdChunk = [
							// 	'1001',
							// 	'1002',
							// 	'1003',
							// ];

							// ส่วนนี้
							// 	implode(',', $orderIdChunk)

							// จะได้:
							// 	1001,1002,1003

							// แล้วเอา [ กับ ] มาครอบ:
							// 	'[' . '1001,1002,1003' . ']'
							// ผลลัพธ์สุดท้ายคือ:
							// 	[1001,1002,1003]
						;

						$paramsItems = [
							'app_key'      => $appKey,
							'timestamp'    => (int) (microtime(true) * 1000),
							'access_token' => $accessToken,
							'sign_method'  => 'sha256',
							'order_ids'    => $orderIdsParam,
						];

						ksort($paramsItems);

						$baseString = $apiItems;
						foreach ($paramsItems as $k => $v) {
							$baseString .= $k . $v;
						}

						$paramsItems['sign'] = strtoupper(
							hash_hmac('sha256', $baseString, $appSecret)
						);
					// url

					// response
						$responseItems = Http::get(
							'https://api.lazada.co.th/rest' . $apiItems,
							$paramsItems
						)->json();
					// response

					$items = []
						// [
						// 	{
						// 		"order_number": "300029225",
						// 		"order_id": "32793",
						// 	},
						// 	{
						// 		"order_number": "300029225",
						// 		"order_id": "32793",
						// 	},
						// ]

						// 50 รายการ
					;
					// data
						if (
							is_array($responseItems)
							&&
							isset($responseItems['data'])
							&&
							is_array($responseItems['data'])
						) {
							$items = $responseItems['data'];
						}

						if ($items === []) {
							continue;
						}
					// data

					$allOrderItems = array_merge($allOrderItems, $items);
				}
			// ดึงข้อมูล

			// insert
				$subRows           =    [];
				$lineNumberByDocNo =    [];
				$rowKeySeen        =    [];
				$subSkippedCount   =    0;

				$existingSubDocNos = [];
				if ($missingDocNos !== []) {
					$existingSubDocNos = DB::table('SLKARINVOICESUB_test')
						->whereIn('DocNo', $missingDocNos)
						->pluck('DocNo')
						->all()
					;
				}
				$existingSubDocNoLookup = [];
				foreach ($existingSubDocNos as $existingSubDocNo) {
					$existingSubDocNoLookup[(string) $existingSubDocNo] = true;
				}

				foreach ($allOrderItems as $orderBlock) {
					if (! is_array($orderBlock)) {
						continue;
					}

					$orderNumber = (string) ($orderBlock['order_number'] ?? $orderBlock['order_id'] ?? '');
					if ($orderNumber === '') {
						continue;
					}

					$docNo = substr(
						preg_replace('/[^\x20-\x7E]/', '', $orderNumber),
						0,
						20
					);
					if (
						$docNo === ''
						||
						! isset($missingDocNoLookup[$docNo])
						||
						isset($existingSubDocNoLookup[$docNo])
					) {
						continue;
					}

					$orderItems = $orderBlock['order_items'] ?? [];
					if (! is_array($orderItems) || $orderItems === []) {
						continue;
					}

					$lineNumberByDocNo[$docNo] = $lineNumberByDocNo[$docNo] ?? 0;

					foreach ($orderItems as $orderItem) {
						if (! is_array($orderItem)) {
							continue;
						}

						$orderItemId = (string) ($orderItem['order_item_id'] ?? '');
						$rowKey = $docNo . '|' . $orderItemId . '|' . ($lineNumberByDocNo[$docNo] + 1);
						if (isset($rowKeySeen[$rowKey])) {
							$subSkippedCount++;
							continue;
						}
						$rowKeySeen[$rowKey] = true;

						$lineNumberByDocNo[$docNo]++;

						$docDate = now()->format('Y-m-d H:i:s');
						$rawCreatedAt = $orderItem['created_at'] ?? $orderBlock['created_at'] ?? null;
						try {
							if ($rawCreatedAt !== null && $rawCreatedAt !== '') {
								if (is_numeric($rawCreatedAt)) {
									$createdAtNumber = (string) $rawCreatedAt;
									$timestamp = strlen($createdAtNumber) > 10
										? ((int) $createdAtNumber / 1000)
										: (int) $createdAtNumber;
									$docDate = Carbon::createFromTimestamp($timestamp)->format('Y-m-d H:i:s');
								}
								else {
									$docDate = Carbon::parse((string) $rawCreatedAt)->format('Y-m-d H:i:s');
								}
							}
						}
						catch (\Throwable $e) {
							// ใช้เวลาปัจจุบันแทน หาก parse created_at ไม่ได้
						}

						$qty = (float) ($orderItem['quantity'] ?? 1);
						if ($qty <= 0) {
							$qty = 1.0;
						}

						$price = (float) ($orderItem['paid_price'] ?? $orderItem['item_price'] ?? 0);
						$amount = $qty * $price;

						$itemCode = (string) (
							$orderItem['sku']
							?? $orderItem['shop_sku']
							?? $orderItem['order_item_id']
							?? ''
						);
						$itemName = (string) ($orderItem['name'] ?? '');
						$currency = (string) ($orderItem['currency'] ?? '');
						$invoiceNumber = (string) ($orderItem['invoice_number'] ?? '');

						$subRows[] = [
							'DocNo'         => substr($docNo, 0, 20),
							'DocDate'       => $docDate,
							'ArCode'        => substr($docNo, 0, 20),
							'TaxNo'         => substr($invoiceNumber, 0, 20),
							'ItemCode'      => substr($itemCode, 0, 25),
							'ItemName'      => substr($itemName, 0, 255),
							'MyDescription' => substr($itemName, 0, 255),
							'Qty'           => $qty,
							'Price'         => $price,
							'Amount'        => $amount,
							'NetAmount'     => $amount,
							'HomeAmount'    => $amount,
							'LineNumber'    => $lineNumberByDocNo[$docNo],
							'CurrencyCode'  => substr($currency, 0, 10),
							'ExchangeRate'  => 1,
						];
					}
				}

				if ($subRows !== []) {
					foreach (array_chunk($subRows, 1000) as $subRowsChunk) {
						DB::table('SLKARINVOICESUB_test')->insert($subRowsChunk);
					}
				}
			// insert
		// orders/items/get

		return response()->json([
			'message'           => 'อัปเดตข้อมูลสำเร็จ',
			'fetched_total'     => count($allOrders),
			'prepared_total'    => $preparedTotal,
			'inserted_total'    => count($insertRows),
			'skipped_total'     => $skippedCount,
			'missing_doc_count' => count($missingDocNos),
			'missing_doc_nos'   => $missingDocNos,
			'order_items_total' => count($allOrderItems),
			'sub_inserted_total'=> count($subRows),
			'sub_skipped_total' => $subSkippedCount,
		], 200, [], JSON_UNESCAPED_UNICODE);
	}

	/**
	 * ชุดแถวเดียวกับ orderPaginate (ดึงจาก Lazada ฝั่งเซิร์ฟเวอร์)
	 *
	 * @param  array<string, mixed>  $p  page, perPage, search, searchField, sortField, sortDir
	 * @return array{data: array<int, array<string, mixed>>, total: int, current_page: int, per_page: int, last_page: int}
	 */
	private function lazadaOrderPaginatePayload(array $p): array
	{
		$appKey      = $this->appKey;
		$appSecret   = $this->appSecret;
		$accessToken = $this->accessToken;

		$apiOrders = '/orders/get';

		$perPage = max(1, (int) data_get($p, 'perPage', 10));
		$page    = max(1, (int) data_get($p, 'page',    1));
		$search  = trim((string) data_get($p, 'search', ''));
		$searchField = (string) data_get($p, 'searchField', '');
		$sortField = (string) data_get($p, 'sortField', '');
		$sortDir   = strtoupper((string) data_get($p, 'sortDir', 'ASC'));

		$allowedFields = [
			'order',
			'price',
			'items_count',
			'shipping_fee',
			'statuses',
			'payment',
			'customer',
			'created_at',
			'warehouse',
		];
		if ($searchField !== '' && ! in_array($searchField, $allowedFields, true)) {
			$searchField = '';
		}
		if ($sortField !== '' && ! in_array($sortField, $allowedFields, true)) {
			$sortField = '';
		}
		if (! in_array($sortDir, ['ASC', 'DESC'], true)) {
			$sortDir = 'ASC';
		}

		$createdAfter = now()->subDays(7)->format('Y-m-d\TH:i:sP');

		$needsFullScan = ($search !== '' || $sortField !== '');

		if (! $needsFullScan) {
			$offset = ($page - 1) * $perPage;

			$paramsOrders = [
				'app_key'       => $appKey,
				'timestamp'     => (int) (microtime(true) * 1000),
				'access_token'  => $accessToken,
				'sign_method'   => 'sha256',
				'created_after' => $createdAfter,
				'limit'         => $perPage,
				'offset'        => $offset,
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

			$orders    = $responseOrders['data']['orders'] ?? [];
			$dataBlock = $responseOrders['data']         ?? [];
			$total     = (int) (
				$dataBlock['count_total']
				?? $dataBlock['countTotal']
				?? 0
			);
			$lastPage  = $perPage > 0 ? (int) max(1, (int) ceil($total / $perPage)) : 1;

			return [
				'data'         => $orders,
				'total'        => $total,
				'current_page' => $page,
				'per_page'     => $perPage,
				'last_page'    => $lastPage,
			];
		}

		$allOrders = self::orderPaginateFetchAllFromLazada(
			$apiOrders,
			$createdAfter,
			$appKey,
			$appSecret,
			$accessToken
		);

		if ($search !== '') {
			$qLower    = mb_strtolower($search, 'UTF-8');
			$allOrders = array_values(array_filter(
				$allOrders,
				function ($order) use ($qLower, $searchField) {
					return self::orderRowMatchesSearch($order, $qLower, $searchField);
				}
			));
		}

		if ($sortField !== '') {
			self::orderSortOrders($allOrders, $sortField, $sortDir);
		}

		$total    = count($allOrders);
		$lastPage = $perPage > 0 ? (int) max(1, (int) ceil($total / $perPage)) : 1;
		$page     = min($page, $lastPage);
		$sliceOff = ($page - 1) * $perPage;
		$pageRows = array_slice($allOrders, $sliceOff, $perPage);

		return [
			'data'         => $pageRows,
			'total'        => $total,
			'current_page' => $page,
			'per_page'     => $perPage,
			'last_page'    => $lastPage,
		];
	}

	private static function orderPaginateFetchAllFromLazada(
		string $apiOrders,
		string $createdAfter,
		string $appKey,
		string $appSecret,
		string $accessToken
	): array {
		$fetchLimit  = 50;
		$fetchOffset = 0;
		$allOrders   = [];

		do {
			$paramsOrders = [
				'app_key'       => $appKey,
				'timestamp'     => (int) (microtime(true) * 1000),
				'access_token'  => $accessToken,
				'sign_method'   => 'sha256',
				'created_after' => $createdAfter,
				'limit'         => $fetchLimit,
				'offset'        => $fetchOffset,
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

			$batch = $responseOrders['data']['orders'] ?? [];

			if ($batch === []) {
				break;
			}

			foreach ($batch as $o) {
				$allOrders[] = $o;
			}

			$fetchOffset += $fetchLimit;

			if ($fetchOffset > 5000) {
				break;
			}
		} while (count($batch) === $fetchLimit);

		return $allOrders;
	}

	private static function orderRowSortComparable(array $order, string $field)
	{
		switch ($field) {
			case 'order':
				return (string) ($order['order_id'] ?? $order['order_number'] ?? '');
			case 'price':
				return (float) ($order['price'] ?? 0);
			case 'items_count':
				return (int) ($order['items_count'] ?? 0);
			case 'shipping_fee':
				return (float) ($order['shipping_fee'] ?? 0);
			case 'statuses':
				$statuses = $order['statuses'] ?? [];
				$s = is_array($statuses) ? implode(', ', $statuses) : (string) $statuses;

				return mb_strtolower($s, 'UTF-8');
			case 'payment':
				return mb_strtolower((string) ($order['payment_method'] ?? ''), 'UTF-8');
			case 'customer':
				$shipAddr = $order['address_shipping'] ?? [];
				if (! is_array($shipAddr)) {
					$shipAddr = [];
				}
				$name = ($shipAddr['first_name'] ?? '') !== ''
					? $shipAddr['first_name']
					: ($order['customer_first_name'] ?? '');

				return mb_strtolower((string) $name, 'UTF-8');
			case 'created_at':
				$raw = (string) ($order['created_at'] ?? '');
				if ($raw === '') {
					return 0.0;
				}
				try {
					return (float) Carbon::parse($raw)->timestamp;
				} catch (\Throwable $e) {
					return 0.0;
				}
			case 'warehouse':
				return mb_strtolower((string) ($order['warehouse_code'] ?? ''), 'UTF-8');
			default:
				return '';
		}
	}

	private static function orderSortOrders(array &$orders, string $field, string $dir): void
	{
		if ($field === '' || ! in_array($dir, ['ASC', 'DESC'], true)) {
			return;
		}

		$mult = $dir === 'DESC' ? -1 : 1;

		$numericFields = ['price', 'items_count', 'shipping_fee', 'created_at'];

		usort($orders, function ($a, $b) use ($field, $mult, $numericFields) {
			if (! is_array($a)) {
				$a = [];
			}
			if (! is_array($b)) {
				$b = [];
			}

			$va = self::orderRowSortComparable($a, $field);
			$vb = self::orderRowSortComparable($b, $field);

			if (in_array($field, $numericFields, true)) {
				$fa = (float) $va;
				$fb = (float) $vb;
				if ($fa === $fb) {
					return 0;
				}

				return ($fa < $fb ? -1 : 1) * $mult;
			}

			$cmp = strnatcasecmp((string) $va, (string) $vb);
			if ($cmp === 0) {
				return 0;
			}

			return $cmp * $mult;
		});
	}

	private static function orderRowSearchStrings(array $order): array
	{
		$id = (string) ($order['order_id'] ?? $order['order_number'] ?? '');
		$price = (string) ($order['price'] ?? '');
		$items = (string) ($order['items_count'] ?? '');
		$ship = (string) ($order['shipping_fee'] ?? '');
		$statuses = $order['statuses'] ?? [];
		$stat = is_array($statuses) ? implode(', ', $statuses) : (string) $statuses;
		$pay = (string) ($order['payment_method'] ?? '');
		$shipAddr = $order['address_shipping'] ?? [];
		if (! is_array($shipAddr)) {
			$shipAddr = [];
		}
		$cust = (string) (($shipAddr['first_name'] ?? '') !== ''
			? $shipAddr['first_name']
			: ($order['customer_first_name'] ?? ''));
		$dtRaw = (string) ($order['created_at'] ?? '');
		$dtDisp = '';
		if ($dtRaw !== '') {
			try {
				$dtDisp = Carbon::parse($dtRaw)->locale('th')->isoFormat('D MMM YYYY HH:mm');
			} catch (\Throwable $e) {
				$dtDisp = '';
			}
		}
		$wh = (string) ($order['warehouse_code'] ?? '');

		return [
			'order'        => trim('#' . $id . ' ' . $id),
			'price'        => $price,
			'items_count'  => $items,
			'shipping_fee' => $ship,
			'statuses'     => $stat,
			'payment'      => $pay,
			'customer'     => $cust,
			'created_at'   => trim($dtRaw . ' ' . $dtDisp),
			'warehouse'    => $wh,
		];
	}

	/**
	 * ทำให้ข้อความปลอดภัยสำหรับ SQL Server / SQLSRV UCS-2
	 */
	private function ucs2Safe(?string $value): string
	{
		if ($value === null) {
			return '';
		}

		// normalize / force UTF-8
		$value = mb_convert_encoding($value, 'UTF-8', 'UTF-8');

		// ลบ replacement character: �
		$value = str_replace(["�", "\xEF\xBF\xBD"], '', $value);

		// ลบ Unicode นอก BMP เช่น emoji
		$value = preg_replace('/[\x{10000}-\x{10FFFF}]/u', '', $value);

		// ลบ control characters แปลก ๆ ยกเว้น \r \n \t
		$value = preg_replace('/[^\P{C}\r\n\t]+/u', '', $value);

		return trim((string) $value);
	}

	private static function orderRowMatchesSearch(array $order, string $qLower, string $field): bool
	{
		$strings = self::orderRowSearchStrings($order);
		if ($field === '') {
			foreach ($strings as $val) {
				if (mb_strpos(mb_strtolower((string) $val, 'UTF-8'), $qLower) !== false) {
					return true;
				}
			}

			return false;
		}

		$val = $strings[$field] ?? '';

		return mb_strpos(mb_strtolower((string) $val, 'UTF-8'), $qLower) !== false;
	}
}
