<?php
namespace App\Http\Controllers\Api\Shopee;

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

class Income extends BaseController {
   	// ตัวแปร
        public array $mF =    [
            'SLKSysTRFormat' => [
                'SortBy'     =>    [
                    [
                        'field' =>    'transaction_date',
                        'sort'  =>    'DESC',
                    ]
                ],
                'PrimaryKey' =>    'order_id',
                'Title'      =>    'Shopee',
                'Connection' =>    'sqlsrv',
				'HTMLThead' => [
					[
						[
							'Sort'     => 'transaction_date',
							'ColText'  => 'transaction_date',
							'ColWidth' => 120,
							'ColAlign' => 1,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'transaction_type',
							'ColText'  => 'transaction_type',
							'ColWidth' => 150,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'description',
							'ColText'  => 'description',
							'ColWidth' => 200,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'order_id',
							'ColText'  => 'order_id',
							'ColWidth' => 150,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'transaction_channel',
							'ColText'  => 'transaction_channel',
							'ColWidth' => 150,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'amount',
							'ColText'  => 'amount',
							'ColWidth' => 120,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'status',
							'ColText'  => 'status',
							'ColWidth' => 100,
							'ColAlign' => 1,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'balance_after',
							'ColText'  => 'balance_after',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
					],
				],
                'fromTo' => [
                    // 'tables' =>    'agent_sys_bills',
                    // 'type'   =>    'main',
                    // 'fields' =>    [
                    //     "created_at" => [
                    //         "label"     =>    "วันที่แจ้งงาน",
                    //         "field"     =>    "created_at",
                    //         "inputType" =>    'date',
                    //         "whereType" =>    null,
                    //     ],
                    // ],
                ]
            ],
			'SLKSysTRFind' => [
				[
					'FieldName' => 'transaction_date',
					'ColText'   => 'transaction_date',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'transaction_type',
					'ColText'   => 'transaction_type',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'description',
					'ColText'   => 'description',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'order_id',
					'ColText'   => 'order_id',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'transaction_channel',
					'ColText'   => 'transaction_channel',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'amount',
					'ColText'   => 'amount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'status',
					'ColText'   => 'status',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'balance_after',
					'ColText'   => 'balance_after',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
			],
            'SLKSysTRReport' => [
                [
                    'id'         =>    'report1',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานที่ 1',
                    'titleEng'  =>    'รายงานที่ 1',
                    'statusShow' =>    'show',
                    'group'      =>    'report01',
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
                        'tables' => 'api_shopee_income',
                        'fields' => [
                            "created_at" => [
                                "label"     =>    "transaction_date",
                                "field"     =>    "transaction_date",
                                "inputType" =>    'date',
                                "whereType" =>    null,
                            ],
                        ],
                    ]
                ],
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
		public string $transKey = 'Broker-Policy-Index';
    // ตัวแปร

    // ฟังก์ชั่นพิเศษ
        public function __construct() {
            Reconnection::run();

            $this->applySet = [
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
                                            ->orWhere(function ($q) use ($rawField, $from, $to) {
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

						// Log::info('Schema SQL', [
						// 	'sql'      => $schemaSql,
						// 	'bindings' => $schemaQb->getBindings(),
						// ]);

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
        }

        public function replaceBindings($query) {
            $sql = $query->toSql();
            $bindings = $query->getBindings();

            foreach ($bindings as $binding) {
                // หาก binding เป็นตัวเลข ไม่ต้องใส่ quote
                if (is_numeric($binding)) {
                    $value = $binding;
                }
                else {
                    $value = "'" . addslashes($binding) . "'";
                }

                // แทนค่าทีละอัน
                $sql = preg_replace('/\?/', $value, $sql, 1);
            }

            return $sql;

            // $shopee ไม่ get()
            // Log::info($this->replaceBindings($shopee));
        }
    // ฟังก์ชั่นพิเศษ

    // ฟังก์ชั่น
        public function sqldata($pl){
            $pl = [
                'type' => (function() use($pl){
                    $default =    '';
                    $result = data_get(
                        $pl,
                        'type',
                        $default
                    );

                    return $result;
                })(),
                'formId' => (function() use($pl){
                    $default =    '';
                    $result = data_get(
                        $pl,
                        'formId',
                        $default
                    );

                    return $result;
                })(),
                'select' => (function() use($pl){
                    $default =    null;
                    $result  =    data_get(
                        $pl,
                        'select',
                        $default
                    );

                    return $result;
                })(),
                'connection' => (function() use($pl){
                    $default =    DB::connection();
                    $result  =    data_get(
                        $pl,
                        'connection',
                        $default
                    );

                    return $result;
                })(),
            ];

            $all = [
                'api_shopee_income' => [
                    'รวมแล้ว' => [
                        'select'  =>    [],
                        'groupBy' =>    [],
                    ],
					"ยังไม่รวม" => [
						"transaction_date" => [
							"select"  => "
								MAINTB.transaction_date
								AS transaction_date
							",
							"field"   => "
								MAINTB.transaction_date
							",
							"groupBy" => [
								"MAINTB.transaction_date",
							],
						],
						"transaction_type" => [
							"select"  => "
								MAINTB.transaction_type
								AS transaction_type
							",
							"field"   => "
								MAINTB.transaction_type
							",
							"groupBy" => [
								"MAINTB.transaction_type",
							],
						],
						"description" => [
							"select"  => "
								MAINTB.description
								AS description
							",
							"field"   => "
								MAINTB.description
							",
							"groupBy" => [
								"MAINTB.description",
							],
						],
						"order_id" => [
							"select"  => "
								MAINTB.order_id
								AS order_id
							",
							"field"   => "
								MAINTB.order_id
							",
							"groupBy" => [
								"MAINTB.order_id",
							],
						],
						"transaction_channel" => [
							"select"  => "
								MAINTB.transaction_channel
								AS transaction_channel
							",
							"field"   => "
								MAINTB.transaction_channel
							",
							"groupBy" => [
								"MAINTB.transaction_channel",
							],
						],
						"amount" => [
							"select"  => "
								MAINTB.amount
								AS amount
							",
							"field"   => "
								MAINTB.amount
							",
							"groupBy" => [
								"MAINTB.amount",
							],
						],
						"status" => [
							"select"  => "
								MAINTB.status
								AS status
							",
							"field"   => "
								MAINTB.status
							",
							"groupBy" => [
								"MAINTB.status",
							],
						],
						"balance_after" => [
							"select"  => "
								MAINTB.balance_after
								AS balance_after
							",
							"field"   => "
								MAINTB.balance_after
							",
							"groupBy" => [
								"MAINTB.balance_after",
							],
						],
					]
                ],
            ];

            if($pl['type'] === 'main'){
                //
            }
            else {
                throw new UserMessageException(
                    'เกิดข้อผิดพลาดในระบบ',
                    500
                );
            }

            return $all = app('global')->buildAggregateQuery([
                'all'        =>    $all,
                'connection' =>    $pl['connection'],
                'select'     =>    $pl['select'],
            ]);
        }
        public function deleteCacheByPrefix(string $prefix) {
            $registry = Cache::store('db_center_cache')
                ->get($prefix, [])
            ;

            // 2) ลบ key ทั้งหมดที่ถูกลงทะเบียนไว้
            foreach (array_keys($registry) as $key) {
                Cache::store('db_center_cache')
                    ->forget($key)
                ;
            }

            // 3) ลบ registry ตัวมันเอง
            Cache::store('db_center_cache')
                ->forget($prefix)
            ;

            return true;
        }

        public function report($pl){
            $pl = [
                'groupType' => (function() use($pl){
                    $default =    null;
                    $result  =    data_get(
                        $pl,
                        'groupType',
                        $default
                    );

                    return $result;
                })(),
                'formId' => (function() use($pl){
                    $default =    '';
                    $result  =    data_get(
                        $pl,
                        'formId',
                        $default
                    );

                    return $result;
                })(),
                'select' => [
                    'search' => (function() use($pl){
                        $default =    [
                            'value' => '',
                            'field' => '',
                        ];
                        $result = data_get(
                            $pl,
                            'select.search',
                            $default
                        );

                        $check = (
                            !is_array($result)
                        );
                        if ($check) {
                            return $default;
                        }

                        $check = (
                            array_key_exists('value', $result)
                            &&
                            array_key_exists('field', $result)
                        );
                        if (!$check) {
                            return $default;
                        }

                        return [
                            'value' => trim(
                                strval($result['value'])
                            ),
                            'field' => trim(
                                strval($result['field'])
                            ),
                        ];
                    })(),
                    'perPage' => (function() use($pl){
                        $result = data_get(
                            $pl,
                            'select.perPage',
                            5
                        );
                        $int = (int) $result;

                        if($int <= 0){
                            $int = 5;
                        }

                        return $int;
                    })(),
                    'fromTo' => (function() use($pl){
                        $default = [
                            'type'   => '',
                            'select' => [],
                        ];

                        $fromTo = data_get($pl, 'select.fromTo');

                        // type
                            // ต้องเป็น array
                                if (!is_array($fromTo)) {
                                    return $default;
                                }
                            // ต้องเป็น array

                            // ต้องมี type เป็น string
                                if (
                                    !isset($fromTo['type']) ||
                                    !is_string($fromTo['type'])
                                ) {
                                    return $default;
                                }
                            // ต้องมี type เป็น string
                        // type

                        // select
                            // ต้องมี select เป็น array
                                if (
                                    !isset($fromTo['select']) ||
                                    !is_array($fromTo['select'])
                                ) {
                                    return $default;
                                }
                            // ต้องมี select เป็น array

                            // // ตรวจโครงสร้าง select แต่ละตัว
                            //     $validSelect = [];

                            //     foreach ($fromTo['select'] as $key => $item) {
                            //         if (!is_array($item)) {
                            //             continue;
                            //         }

                            //         $requiredKeys = [
                            //             'field',
                            //             'label',
                            //             'inputType',
                            //             'whereType',
                            //             'from',
                            //             'to',
                            //         ];

                            //         foreach ($requiredKeys as $key2) {
                            //             if (!array_key_exists($key2, $item)) {
                            //                 continue 2; // ข้าม item นี้
                            //             }
                            //         }

                            //         // ทุก field ต้องเป็น string
                            //             foreach ($requiredKeys as $key2) {
                            //                 if (!is_string($item[$key2])) {
                            //                     continue 2;
                            //                 }
                            //             }
                            //         // ทุก field ต้องเป็น string

                            //         $validSelect[$key] = $item;
                            //     }
                            // // ตรวจโครงสร้าง select แต่ละตัว
                        // select

                        return [
                            'type'   => $fromTo['type'],
                            'select' => $fromTo['select'],
                        ];
                    })(),
                ],
                'checkbox' => [
                    'tables' => (function() use($pl){
                        $default = [];
                        $result = data_get(
                            $pl,
                            'checkbox.tables',
                            $default
                        );

                        $check = (
                            !is_array($result)
                        );
                        if ($check) {
                            return $default;
                        }

                        return $result;
                    })(),
                    'platform' => (function() use($pl){
                        $default = [];
                        $result = data_get(
                            $pl,
                            'checkbox.platform',
                            $default
                        );

                        $check = (
                            !is_array($result)
                        );
                        if ($check) {
                            return $default;
                        }

                        return $result;
                    })(),
                ],
                'orderBy' => [
                    'field' => (function() use($pl){
                        $default =    '';
                        $result  =    data_get(
                            $pl,
                            'orderBy.field',
                            $default
                        );

                        $string =    strval($result);
                        $trim   =    trim($string);

                        return $trim;
                    })(),
                    'sort' => (function() use($pl){
                        $default =    '';
                        $result  =    data_get(
                            $pl,
                            'orderBy.sort',
                            $default
                        );

                        $trim = trim($result);

                        return $trim;
                    })(),
                ],
            ];

            if($pl['groupType'] === 'report01'){
                if($pl['formId'] === 'report1'){
                    $mF = $this->mF;

                    $query = [
                        'connection' =>    $this->fnGlobals['connection']([
                            'connection' => $mF['SLKSysTRFormat']['Connection']
                        ]),
                    ];

					$all = $this->sqldata([
                        'type'   =>    'main',
                        'formId' =>    $pl['formId'],
						'select' => [
							'transaction_date',
							'transaction_type',
							'description',
							'order_id',
							'transaction_channel',
							'amount',
							'status',
							'balance_after',
						],
					]);

                    // main
						// union
							$main = $query['connection']
								->table(
									'api_shopee_income as MAINTB'
								)
                                ->tap(function ($q) use ($pl, $all) {
                                    $this->applySet['fromTo'](
                                        $q,
                                        'api_shopee_income',
                                        $pl,
                                        $all,
                                    );
                                })
								->select([
									...$all['api_shopee_income']['รวมแล้ว']['select']
								])
								->groupBy(
									...$all['api_shopee_income']['รวมแล้ว']['groupBy']
								)
							;

							$union = $main
								// ->unionAll($shopee)
							;

							$base01 = $query['connection']
								->query()
								->fromSub(
									(clone $union),
									'combined'
								)
							;
						// union

                        $loopData = (clone $base01)
                            ->get()
                            ->toArray()
                        ;
                        if(!$loopData){
                            throw new UserMessageException(
                                'ไม่มีข้อมูลสำหรับสร้างรายงาน',
                                422
                            );
                        }
                        $loopData = array_map(
                            function ($row) {
                                return (array) $row;
                            },
                            $loopData
                        );

                        // index
                            foreach ($loopData as $index => $item) {
                                $loopData[$index]['_index'] = $index + 1;
                            }
                        // index
                    // main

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

                    // fromTo
                        $fromTo = [];

                        foreach ($pl['select']['fromTo']['select'] as $key => $val) {
                            $fromTo[] = $val;
                        }
                    // fromTo

                    // typeTable
                        $typeTable = [
                            'loopData' => []
                        ];
                        $columnTypes = $this->fnGlobals['getTableColumnTypes'](
                            $base01,
                            $query['connection']
                        );

                        foreach ($columnTypes as $fieldName => $meta) {
                            $decl = $meta['decl'] ?? null;
                            $typeTable['loopData'][$fieldName] = $decl;
                        }
                    // typeTable

                    return [
                        'excel'    =>    Exports\SalesTaxSummaryByRevenueType::class,
                        'filename' =>    'รายงานขายสินค้า',

                        'data' => [
                            'SLKConfigurations' =>    $SLKConfigurations,
                            'loopData'          =>    $loopData,
                            'fromTo'            =>    $fromTo,

                            'typeTable'         =>    [
                                'loopData' => $typeTable['loopData']
                            ],
                        ],
                        'pdf' => [
                            'view'   =>    'pdf.ntr-broker.policy.main.report.test',
                            'format' =>    'A4'
                        ],
                    ];
                }
                else {
                    throw new UserMessageException(
                        'ไม่มีแบบฟอร์มที่ระบุ',
                        422
                    );
                }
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
                'cacheKey' =>    'Broker:Policy:Index',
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
                ->get(Set::mykey().":Broker:Policy:Index:pdf")
            ;
            $subData = Cache::store('db_center_cache')
                ->get(Set::mykey().":Broker:Policy:Index:pdf:part:{$cacheKey}")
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

                // $consoleMessages = (clone $base)->consoleMessages();
                // $pageErrors      = (clone $base)->pageErrors();
                // $failedRequests  = (clone $base)->failedRequests();

                // Log::info([
                //     $consoleMessages,
                //     $pageErrors,
                //     $failedRequests,
                // ]);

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



            if($pl['conditional1'] === 'income'){
                $pl = [
                    ...$pl,

                    'select' => [
                        'search' => (function() use($pl){
                            $default =    [
                                'value' => '',
                                'field' => '',
                            ];
                            $result = data_get(
                                $pl,
                                'select.search',
                                $default
                            );

                            $check = (
                                !is_array($result)
                            );
                            if ($check) {
                                return $default;
                            }

                            $check = (
                                array_key_exists('value', $result)
                                &&
                                array_key_exists('field', $result)
                            );
                            if (!$check) {
                                return $default;
                            }

                            return [
                                'value' => trim(
                                    strval($result['value'])
                                ),
                                'field' => trim(
                                    strval($result['field'])
                                ),
                            ];
                        })(),
                        'perPage' => (function() use($pl){
                            $result = data_get(
                                $pl,
                                'select.perPage',
                                5
                            );
                            $int = (int) $result;

                            if($int <= 0){
                                $int = 5;
                            }

                            return $int;
                        })(),
                        'fromTo' => (function() use($pl){
                            $default = [
                                'type'   => '',
                                'select' => [],
                            ];

                            $fromTo = data_get($pl, 'select.fromTo');

                            // type
                                // ต้องเป็น array
                                    if (!is_array($fromTo)) {
                                        return $default;
                                    }
                                // ต้องเป็น array

                                // ต้องมี type เป็น string
                                    if (
                                        !isset($fromTo['type']) ||
                                        !is_string($fromTo['type'])
                                    ) {
                                        return $default;
                                    }
                                // ต้องมี type เป็น string
                            // type

                            // select
                                // ต้องมี select เป็น array
                                    if (
                                        !isset($fromTo['select']) ||
                                        !is_array($fromTo['select'])
                                    ) {
                                        return $default;
                                    }
                                // ต้องมี select เป็น array

                                // ตรวจโครงสร้าง select แต่ละตัว
                                    $validSelect = [];

                                    foreach ($fromTo['select'] as $key => $item) {
                                        if (!is_array($item)) {
                                            continue;
                                        }

                                        $requiredKeys = [
                                            'field',
                                            'label',
                                            'inputType',
                                            'whereType',
                                            'from',
                                            'to',
                                        ];

                                        foreach ($requiredKeys as $key2) {
                                            if (!array_key_exists($key2, $item)) {
                                                continue 2; // ข้าม item นี้
                                            }
                                        }

                                        // ทุก field ต้องเป็น string
                                            foreach ($requiredKeys as $key2) {
                                                if (!is_string($item[$key2])) {
                                                    continue 2;
                                                }
                                            }
                                        // ทุก field ต้องเป็น string

                                        $validSelect[$key] = $item;
                                    }
                                // ตรวจโครงสร้าง select แต่ละตัว
                            // select

                            return [
                                'type'   => $fromTo['type'],
                                'select' => $validSelect,
                            ];
                        })(),
                    ],
                    'checkbox' => [
                        'tables' => (function() use($pl){
                            $default = [];
                            $result = data_get(
                                $pl,
                                'checkbox.tables',
                                $default
                            );

                            $check = (
                                !is_array($result)
                            );
                            if ($check) {
                                return $default;
                            }

                            return $result;
                        })(),
                    ],
                    'orderBy' => [
                        'field' => (function() use($pl){
                            $default =    '';
                            $result  =    data_get(
                                $pl,
                                'orderBy.field',
                                $default
                            );

                            $string =    strval($result);
                            $trim   =    trim($string);

                            return $trim;
                        })(),
                        'sort' => (function() use($pl){
                            $default =    '';
                            $result  =    data_get(
                                $pl,
                                'orderBy.sort',
                                $default
                            );

                            $trim = trim($result);

                            return $trim;
                        })(),
                    ],
                ];

                $mF = $this->mF;

				$all = $this->sqldata([
					'type'   =>    'main',
					'select' => [
						'transaction_date',
						'transaction_type',
						'description',
						'order_id',
						'transaction_channel',
						'amount',
						'status',
						'balance_after',
					],
				]);


				$query = [
					'connection' =>    $this->fnGlobals['connection']([
						'connection' => $mF['SLKSysTRFormat']['Connection']
					]),
					'orderBy'    =>    '',
				];

				// union
					$main = $query['connection']
						->table(
							'api_shopee_income as MAINTB'
						)
						->tap(function ($q) use ($pl, $all, $mF) {
							$this->applySet['search'](
								$q,
								'api_shopee_income',
								$pl,
								$all,
								$mF
							);
						})
						->select([
							...$all['api_shopee_income']['รวมแล้ว']['select']
						])
						->groupBy(
							...$all['api_shopee_income']['รวมแล้ว']['groupBy']
						)
					;

					$union = $main
						// ->unionAll($shopee)
					;

					$base01 = $query['connection']
						->query()
						->fromSub(
							(clone $union),
							'combined'
						)
					;

					// orderBy
						$field =    $pl['orderBy']['field'];
						$sort  =    $pl['orderBy']['sort'];

						if($field && $sort){
							$base01
								->orderBy(
									$field,
									$sort
								)
							;
						}
						else {
							$base01
								->orderBy(
									$mF['SLKSysTRFormat']['SortBy'][0]['field'],
									$mF['SLKSysTRFormat']['SortBy'][0]['sort']
								)
							;
						}
					// orderBy
				// union

				// type
					$columnTypes = $this->fnGlobals['getTableColumnTypes'](
						$base01,
						$query['connection']
					);

					foreach ($mF['SLKSysTRFind'] as $key => $item) {
						$typeData  =    $item['TypeData'];
						$fieldName =    $item['FieldName'];

						if ($typeData === 'thead') {
							continue;
						}
						if (!isset($columnTypes[$fieldName])) {
							continue;
						}

						$myData = $columnTypes[$fieldName];
						$mF['SLKSysTRFind'][$key]['TypeField'] = $myData['decl'] ?? null;
					}
				// type

				$table1 =  (clone $base01)
					->paginate(
						$pl['select']['perPage']
					)
				;

				return [
					'dataAll' =>    $table1,
					'systr' => [
						'find'   =>    $mF['SLKSysTRFind'],
						'format' =>    $mF['SLKSysTRFormat'],
						'report' =>    $mF['SLKSysTRReport'],
						'form'   =>    $mF['SLKSysTRForm'],
					],
				];
            }
            else if($pl['conditional1'] === 'getSystr'){
                $pl = [
                    ...$pl,

                    'conditional2' => (function() use($pl){
                        $default =    '';
                        $result  =    data_get(
                            $pl,
                            'conditional2',
                            $default
                        );

                        $check = (
                            !is_string($result)
                        );
                        if ($check) {
                            return $default;
                        }

                        return $result;
                    })(),
                ];

                if($pl['conditional2'] === 'report'){
                    $reports =    $this->mF['SLKSysTRReport'];

                    $grouped = collect($reports)
                        ->groupBy('group')
                        ->toArray()
                    ;

                    return [
                        'reportGrouped' =>    $grouped,
                    ];
                }
                else if($pl['conditional2'] === 'form'){
                    return [
                        'formList' =>    $this->mF['SLKSysTRForm'],
                    ];
                }
                else {
                    return response()
                        ->json(
                            [
                                "message" =>    "ไม่สามารถดำเนินการได้",
                            ],
                            403
                        )
                    ;
                }
            }
			else if($pl['conditional1'] === 'getInCustomerReport'){
				$mF = $this->mF;

				$query = [
					'connection' =>    $this->fnGlobals['connection']([
						'connection' => $mF['SLKSysTRFormat']['Connection']
					]),
				];

				$statusList = $query['connection']
					->table('TBOrder_TikTok')
					->select('TypeGroup_SalesReport_And_TypeReport_SalesReport_StatusInCustomerReport')
					->distinct()
					->pluck('TypeGroup_SalesReport_And_TypeReport_SalesReport_StatusInCustomerReport')
				;

				$remarkStatusList = $query['connection']
					->table('TBOrder_TikTok')
					->select('TypeGroup_SalesReport_And_TypeReport_SalesReport_RemarkStatusInCustomerReport')
					->distinct()
					->pluck('TypeGroup_SalesReport_And_TypeReport_SalesReport_RemarkStatusInCustomerReport')
				;

				return [
					'statusList'       =>    $statusList,
					'remarkStatusList' =>    $remarkStatusList,
				];
			}
            else {
                return response()
                    ->json(
                        [
                            "message" =>    "ไม่สามารถดำเนินการได้",
                        ],
                        403
                    )
                ;
            }
        }
    // ฟังก์ชั่น

	public function index(){
		return Inertia::render('api/shopee/index');
	}
}
