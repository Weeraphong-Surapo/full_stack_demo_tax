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

class Order extends BaseController {
   	// ตัวแปร
        public array $mF =    [
            'SLKSysTRFormat' => [
                'SortBy'     =>    [
                    [
                        'field' =>    'order_id',
                        'sort'  =>    'DESC',
                    ]
                ],
                'PrimaryKey' =>    'order_id',
                'Title'      =>    'Shopee',
                'Connection' =>    'sqlsrv',
				'HTMLThead' => [
					[
						['Sort'=>'order_id','ColText'=>'order_id','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_status','ColText'=>'order_status','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'hot_listing','ColText'=>'hot_listing','ColWidth'=>100,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'cancellation_reason','ColText'=>'cancellation_reason','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'refund_return_status','ColText'=>'refund_return_status','ColWidth'=>150,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_date','ColText'=>'order_date','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'payment_time','ColText'=>'payment_time','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'payment_method','ColText'=>'payment_method','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_option','ColText'=>'shipping_option','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_method','ColText'=>'shipping_method','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tracking_number','ColText'=>'tracking_number','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'estimated_ship_date','ColText'=>'estimated_ship_date','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'ship_time','ColText'=>'ship_time','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'delivered_date','ColText'=>'delivered_date','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_balance_credit_date','ColText'=>'seller_balance_credit_date','ColWidth'=>160,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_completion_time','ColText'=>'order_completion_time','ColWidth'=>160,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'cancellation_date','ColText'=>'cancellation_date','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'fulfilled_by_shopee','ColText'=>'fulfilled_by_shopee','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'parent_sku_ref','ColText'=>'parent_sku_ref','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'product_name','ColText'=>'product_name','ColWidth'=>220,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_ref_no','ColText'=>'sku_ref_no','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'variant_name','ColText'=>'variant_name','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shopee_owned','ColText'=>'shopee_owned','ColWidth'=>100,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],

						['Sort'=>'original_price','ColText'=>'original_price','ColWidth'=>120,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'selling_price','ColText'=>'selling_price','ColWidth'=>120,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'quantity','ColText'=>'quantity','ColWidth'=>100,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'returned_quantity','ColText'=>'returned_quantity','ColWidth'=>120,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'total_payment','ColText'=>'total_payment','ColWidth'=>130,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shopee_discount','ColText'=>'shopee_discount','ColWidth'=>130,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_voucher_discount','ColText'=>'seller_voucher_discount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_coins_cashback','ColText'=>'seller_coins_cashback','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shopee_voucher_discount','ColText'=>'shopee_voucher_discount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'voucher_code','ColText'=>'voucher_code','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'bundle_deal_flag','ColText'=>'bundle_deal_flag','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_bundle_discount','ColText'=>'seller_bundle_discount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shopee_bundle_discount','ColText'=>'shopee_bundle_discount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'coins_discount','ColText'=>'coins_discount','ColWidth'=>130,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'payment_channel_promo','ColText'=>'payment_channel_promo','ColWidth'=>160,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tradein_discount','ColText'=>'tradein_discount','ColWidth'=>140,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tradein_bonus','ColText'=>'tradein_bonus','ColWidth'=>140,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'commission_fee','ColText'=>'commission_fee','ColWidth'=>140,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'transaction_fee','ColText'=>'transaction_fee','ColWidth'=>140,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_paid_amount','ColText'=>'buyer_paid_amount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_shipping_fee','ColText'=>'buyer_shipping_fee','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'return_shipping_fee','ColText'=>'return_shipping_fee','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'service_fee','ColText'=>'service_fee','ColWidth'=>140,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'total_amount','ColText'=>'total_amount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'estimated_shipping_fee','ColText'=>'estimated_shipping_fee','ColWidth'=>170,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_tradein_bonus','ColText'=>'seller_tradein_bonus','ColWidth'=>170,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],

						['Sort'=>'buyer_username','ColText'=>'buyer_username','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'recipient_name','ColText'=>'recipient_name','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'phone_number','ColText'=>'phone_number','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_note','ColText'=>'buyer_note','ColWidth'=>200,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_address','ColText'=>'shipping_address','ColWidth'=>250,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'country','ColText'=>'country','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'province','ColText'=>'province','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'district','ColText'=>'district','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'postal_code','ColText'=>'postal_code','ColWidth'=>100,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_type','ColText'=>'order_type','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'remark','ColText'=>'remark','ColWidth'=>200,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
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
				// ใช้ pattern เดียวกันทั้งหมด
				['FieldName'=>'order_id','ColText'=>'order_id','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'order_status','ColText'=>'order_status','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'hot_listing','ColText'=>'hot_listing','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'cancellation_reason','ColText'=>'cancellation_reason','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'refund_return_status','ColText'=>'refund_return_status','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'order_date','ColText'=>'order_date','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'payment_time','ColText'=>'payment_time','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'payment_method','ColText'=>'payment_method','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shipping_option','ColText'=>'shipping_option','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shipping_method','ColText'=>'shipping_method','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'tracking_number','ColText'=>'tracking_number','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'estimated_ship_date','ColText'=>'estimated_ship_date','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'ship_time','ColText'=>'ship_time','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'delivered_date','ColText'=>'delivered_date','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'seller_balance_credit_date','ColText'=>'seller_balance_credit_date','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'order_completion_time','ColText'=>'order_completion_time','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'cancellation_date','ColText'=>'cancellation_date','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'fulfilled_by_shopee','ColText'=>'fulfilled_by_shopee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'parent_sku_ref','ColText'=>'parent_sku_ref','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'product_name','ColText'=>'product_name','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'sku_ref_no','ColText'=>'sku_ref_no','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'variant_name','ColText'=>'variant_name','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shopee_owned','ColText'=>'shopee_owned','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'original_price','ColText'=>'original_price','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'selling_price','ColText'=>'selling_price','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'quantity','ColText'=>'quantity','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'returned_quantity','ColText'=>'returned_quantity','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'total_payment','ColText'=>'total_payment','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shopee_discount','ColText'=>'shopee_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'seller_voucher_discount','ColText'=>'seller_voucher_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'seller_coins_cashback','ColText'=>'seller_coins_cashback','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shopee_voucher_discount','ColText'=>'shopee_voucher_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'voucher_code','ColText'=>'voucher_code','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'bundle_deal_flag','ColText'=>'bundle_deal_flag','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'seller_bundle_discount','ColText'=>'seller_bundle_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shopee_bundle_discount','ColText'=>'shopee_bundle_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'coins_discount','ColText'=>'coins_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'payment_channel_promo','ColText'=>'payment_channel_promo','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'tradein_discount','ColText'=>'tradein_discount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'tradein_bonus','ColText'=>'tradein_bonus','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'commission_fee','ColText'=>'commission_fee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'transaction_fee','ColText'=>'transaction_fee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'buyer_paid_amount','ColText'=>'buyer_paid_amount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'buyer_shipping_fee','ColText'=>'buyer_shipping_fee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'return_shipping_fee','ColText'=>'return_shipping_fee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'service_fee','ColText'=>'service_fee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'total_amount','ColText'=>'total_amount','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'estimated_shipping_fee','ColText'=>'estimated_shipping_fee','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'seller_tradein_bonus','ColText'=>'seller_tradein_bonus','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'buyer_username','ColText'=>'buyer_username','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'recipient_name','ColText'=>'recipient_name','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'phone_number','ColText'=>'phone_number','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'buyer_note','ColText'=>'buyer_note','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'shipping_address','ColText'=>'shipping_address','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'country','ColText'=>'country','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'province','ColText'=>'province','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'district','ColText'=>'district','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'postal_code','ColText'=>'postal_code','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'order_type','ColText'=>'order_type','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
				['FieldName'=>'remark','ColText'=>'remark','ColAlign'=>0,'TypeField'=>'','TypeData'=>''],
			],
            'SLKSysTRReport' => [
                [
                    'id'         =>    'report1',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานทะเบียนรับแจ้งงาน พรบ. สรุปตามตัวแทน',
                    'titleEng'  =>    'รายงานทะเบียนรับแจ้งงาน พรบ. สรุปตามตัวแทน',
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
                        'tables' => 'policy_sys_agents',
                        'fields' => [
                            "created_at" => [
                                "label"     =>    "วันที่แจ้งงาน",
                                "field"     =>    "created_at",
                                "inputType" =>    'date',
                                "whereType" =>    null,
                            ],
                        ],
                    ]
                ],
                [
                    'id'         =>    'report2',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานรับแจ้งงาน พรบ. แจกแจงตามตัวแทน',
                    'titleEng'  =>    'รายงานรับแจ้งงาน พรบ. แจกแจงตามตัวแทน',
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
                        'tables' => 'policy_sys_agents',
                        'fields' => [
                            "created_at" => [
                                "label"     =>    "วันที่แจ้งงาน",
                                "field"     =>    "created_at",
                                "inputType" =>    'date',
                                "whereType" =>    null,
                            ],
                        ],
                    ]
                ],
                [
                    'id'         =>    'report3',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานทะเบียนรับแจ้งงาน พรบ. สรุปเรียงตามวันที่',
                    'titleEng'  =>    'รายงานทะเบียนรับแจ้งงาน พรบ. สรุปเรียงตามวันที่',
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
                ],
                [
                    'id'         =>    'report4',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานทะเบียนรับแจ้งงาน พรบ. แจกแจงเรียงตามวันที่',
                    'titleEng'  =>    'รายงานทะเบียนรับแจ้งงาน พรบ. แจกแจงเรียงตามวันที่',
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
                ],
                [
                    'id'         =>    'report5',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานรับแจ้งงาน พรบ. สรุปเรียงตามบริษัทประกันภัย',
                    'titleEng'  =>    'รายงานรับแจ้งงาน พรบ. สรุปเรียงตามบริษัทประกันภัย',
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
                ],
                [
                    'id'         =>    'report6',
                    'TrFormId'   =>    '1',
                    'titleThai' =>    'รายงานรับแจ้งงาน พรบ. แจกแจงเรียงตามบริษัท',
                    'titleEng'  =>    'รายงานรับแจ้งงาน พรบ. แจกแจงเรียงตามบริษัท',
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
						"order_status" => [
							"select"  => "
								MAINTB.order_status
								AS order_status
							",
							"field"   => "
								MAINTB.order_status
							",
							"groupBy" => [
								"MAINTB.order_status",
							],
						],
						"hot_listing" => [
							"select"  => "
								MAINTB.hot_listing
								AS hot_listing
							",
							"field"   => "
								MAINTB.hot_listing
							",
							"groupBy" => [
								"MAINTB.hot_listing",
							],
						],
						"cancellation_reason" => [
							"select"  => "
								MAINTB.cancellation_reason
								AS cancellation_reason
							",
							"field"   => "
								MAINTB.cancellation_reason
							",
							"groupBy" => [
								"MAINTB.cancellation_reason",
							],
						],
						"refund_return_status" => [
							"select"  => "
								MAINTB.refund_return_status
								AS refund_return_status
							",
							"field"   => "
								MAINTB.refund_return_status
							",
							"groupBy" => [
								"MAINTB.refund_return_status",
							],
						],
						"order_date" => [
							"select"  => "
								MAINTB.order_date
								AS order_date
							",
							"field"   => "
								MAINTB.order_date
							",
							"groupBy" => [
								"MAINTB.order_date",
							],
						],
						"payment_time" => [
							"select"  => "
								MAINTB.payment_time
								AS payment_time
							",
							"field"   => "
								MAINTB.payment_time
							",
							"groupBy" => [
								"MAINTB.payment_time",
							],
						],
						"payment_method" => [
							"select"  => "
								MAINTB.payment_method
								AS payment_method
							",
							"field"   => "
								MAINTB.payment_method
							",
							"groupBy" => [
								"MAINTB.payment_method",
							],
						],
						"shipping_option" => [
							"select"  => "
								MAINTB.shipping_option
								AS shipping_option
							",
							"field"   => "
								MAINTB.shipping_option
							",
							"groupBy" => [
								"MAINTB.shipping_option",
							],
						],
						"shipping_method" => [
							"select"  => "
								MAINTB.shipping_method
								AS shipping_method
							",
							"field"   => "
								MAINTB.shipping_method
							",
							"groupBy" => [
								"MAINTB.shipping_method",
							],
						],
						"tracking_number" => [
							"select"  => "
								MAINTB.tracking_number
								AS tracking_number
							",
							"field"   => "
								MAINTB.tracking_number
							",
							"groupBy" => [
								"MAINTB.tracking_number",
							],
						],
						"estimated_ship_date" => [
							"select"  => "
								MAINTB.estimated_ship_date
								AS estimated_ship_date
							",
							"field"   => "
								MAINTB.estimated_ship_date
							",
							"groupBy" => [
								"MAINTB.estimated_ship_date",
							],
						],
						"ship_time" => [
							"select"  => "
								MAINTB.ship_time
								AS ship_time
							",
							"field"   => "
								MAINTB.ship_time
							",
							"groupBy" => [
								"MAINTB.ship_time",
							],
						],
						"delivered_date" => [
							"select"  => "
								MAINTB.delivered_date
								AS delivered_date
							",
							"field"   => "
								MAINTB.delivered_date
							",
							"groupBy" => [
								"MAINTB.delivered_date",
							],
						],
						"seller_balance_credit_date" => [
							"select"  => "
								MAINTB.seller_balance_credit_date
								AS seller_balance_credit_date
							",
							"field"   => "
								MAINTB.seller_balance_credit_date
							",
							"groupBy" => [
								"MAINTB.seller_balance_credit_date",
							],
						],
						"order_completion_time" => [
							"select"  => "
								MAINTB.order_completion_time
								AS order_completion_time
							",
							"field"   => "
								MAINTB.order_completion_time
							",
							"groupBy" => [
								"MAINTB.order_completion_time",
							],
						],
						"cancellation_date" => [
							"select"  => "
								MAINTB.cancellation_date
								AS cancellation_date
							",
							"field"   => "
								MAINTB.cancellation_date
							",
							"groupBy" => [
								"MAINTB.cancellation_date",
							],
						],
						"fulfilled_by_shopee" => [
							"select"  => "
								MAINTB.fulfilled_by_shopee
								AS fulfilled_by_shopee
							",
							"field"   => "
								MAINTB.fulfilled_by_shopee
							",
							"groupBy" => [
								"MAINTB.fulfilled_by_shopee",
							],
						],
						"parent_sku_ref" => [
							"select"  => "
								MAINTB.parent_sku_ref
								AS parent_sku_ref
							",
							"field"   => "
								MAINTB.parent_sku_ref
							",
							"groupBy" => [
								"MAINTB.parent_sku_ref",
							],
						],
						"product_name" => [
							"select"  => "
								MAINTB.product_name
								AS product_name
							",
							"field"   => "
								MAINTB.product_name
							",
							"groupBy" => [
								"MAINTB.product_name",
							],
						],
						"sku_ref_no" => [
							"select"  => "
								MAINTB.sku_ref_no
								AS sku_ref_no
							",
							"field"   => "
								MAINTB.sku_ref_no
							",
							"groupBy" => [
								"MAINTB.sku_ref_no",
							],
						],
						"variant_name" => [
							"select"  => "
								MAINTB.variant_name
								AS variant_name
							",
							"field"   => "
								MAINTB.variant_name
							",
							"groupBy" => [
								"MAINTB.variant_name",
							],
						],
						"shopee_owned" => [
							"select"  => "
								MAINTB.shopee_owned
								AS shopee_owned
							",
							"field"   => "
								MAINTB.shopee_owned
							",
							"groupBy" => [
								"MAINTB.shopee_owned",
							],
						],
						"original_price" => [
							"select"  => "
								MAINTB.original_price
								AS original_price
							",
							"field"   => "
								MAINTB.original_price
							",
							"groupBy" => [
								"MAINTB.original_price",
							],
						],
						"selling_price" => [
							"select"  => "
								MAINTB.selling_price
								AS selling_price
							",
							"field"   => "
								MAINTB.selling_price
							",
							"groupBy" => [
								"MAINTB.selling_price",
							],
						],
						"quantity" => [
							"select"  => "
								MAINTB.quantity
								AS quantity
							",
							"field"   => "
								MAINTB.quantity
							",
							"groupBy" => [
								"MAINTB.quantity",
							],
						],
						"returned_quantity" => [
							"select"  => "
								MAINTB.returned_quantity
								AS returned_quantity
							",
							"field"   => "
								MAINTB.returned_quantity
							",
							"groupBy" => [
								"MAINTB.returned_quantity",
							],
						],
						"total_payment" => [
							"select"  => "
								MAINTB.total_payment
								AS total_payment
							",
							"field"   => "
								MAINTB.total_payment
							",
							"groupBy" => [
								"MAINTB.total_payment",
							],
						],
						"shopee_discount" => [
							"select"  => "
								MAINTB.shopee_discount
								AS shopee_discount
							",
							"field"   => "
								MAINTB.shopee_discount
							",
							"groupBy" => [
								"MAINTB.shopee_discount",
							],
						],
						"seller_voucher_discount" => [
							"select"  => "
								MAINTB.seller_voucher_discount
								AS seller_voucher_discount
							",
							"field"   => "
								MAINTB.seller_voucher_discount
							",
							"groupBy" => [
								"MAINTB.seller_voucher_discount",
							],
						],
						"seller_coins_cashback" => [
							"select"  => "
								MAINTB.seller_coins_cashback
								AS seller_coins_cashback
							",
							"field"   => "
								MAINTB.seller_coins_cashback
							",
							"groupBy" => [
								"MAINTB.seller_coins_cashback",
							],
						],
						"shopee_voucher_discount" => [
							"select"  => "
								MAINTB.shopee_voucher_discount
								AS shopee_voucher_discount
							",
							"field"   => "
								MAINTB.shopee_voucher_discount
							",
							"groupBy" => [
								"MAINTB.shopee_voucher_discount",
							],
						],
						"voucher_code" => [
							"select"  => "
								MAINTB.voucher_code
								AS voucher_code
							",
							"field"   => "
								MAINTB.voucher_code
							",
							"groupBy" => [
								"MAINTB.voucher_code",
							],
						],
						"bundle_deal_flag" => [
							"select"  => "
								MAINTB.bundle_deal_flag
								AS bundle_deal_flag
							",
							"field"   => "
								MAINTB.bundle_deal_flag
							",
							"groupBy" => [
								"MAINTB.bundle_deal_flag",
							],
						],
						"seller_bundle_discount" => [
							"select"  => "
								MAINTB.seller_bundle_discount
								AS seller_bundle_discount
							",
							"field"   => "
								MAINTB.seller_bundle_discount
							",
							"groupBy" => [
								"MAINTB.seller_bundle_discount",
							],
						],
						"shopee_bundle_discount" => [
							"select"  => "
								MAINTB.shopee_bundle_discount
								AS shopee_bundle_discount
							",
							"field"   => "
								MAINTB.shopee_bundle_discount
							",
							"groupBy" => [
								"MAINTB.shopee_bundle_discount",
							],
						],
						"coins_discount" => [
							"select"  => "
								MAINTB.coins_discount
								AS coins_discount
							",
							"field"   => "
								MAINTB.coins_discount
							",
							"groupBy" => [
								"MAINTB.coins_discount",
							],
						],
						"payment_channel_promo" => [
							"select"  => "
								MAINTB.payment_channel_promo
								AS payment_channel_promo
							",
							"field"   => "
								MAINTB.payment_channel_promo
							",
							"groupBy" => [
								"MAINTB.payment_channel_promo",
							],
						],
						"tradein_discount" => [
							"select"  => "
								MAINTB.tradein_discount
								AS tradein_discount
							",
							"field"   => "
								MAINTB.tradein_discount
							",
							"groupBy" => [
								"MAINTB.tradein_discount",
							],
						],
						"tradein_bonus" => [
							"select"  => "
								MAINTB.tradein_bonus
								AS tradein_bonus
							",
							"field"   => "
								MAINTB.tradein_bonus
							",
							"groupBy" => [
								"MAINTB.tradein_bonus",
							],
						],
						"commission_fee" => [
							"select"  => "
								MAINTB.commission_fee
								AS commission_fee
							",
							"field"   => "
								MAINTB.commission_fee
							",
							"groupBy" => [
								"MAINTB.commission_fee",
							],
						],
						"transaction_fee" => [
							"select"  => "
								MAINTB.transaction_fee
								AS transaction_fee
							",
							"field"   => "
								MAINTB.transaction_fee
							",
							"groupBy" => [
								"MAINTB.transaction_fee",
							],
						],
						"buyer_paid_amount" => [
							"select"  => "
								MAINTB.buyer_paid_amount
								AS buyer_paid_amount
							",
							"field"   => "
								MAINTB.buyer_paid_amount
							",
							"groupBy" => [
								"MAINTB.buyer_paid_amount",
							],
						],
						"buyer_shipping_fee" => [
							"select"  => "
								MAINTB.buyer_shipping_fee
								AS buyer_shipping_fee
							",
							"field"   => "
								MAINTB.buyer_shipping_fee
							",
							"groupBy" => [
								"MAINTB.buyer_shipping_fee",
							],
						],
						"return_shipping_fee" => [
							"select"  => "
								MAINTB.return_shipping_fee
								AS return_shipping_fee
							",
							"field"   => "
								MAINTB.return_shipping_fee
							",
							"groupBy" => [
								"MAINTB.return_shipping_fee",
							],
						],
						"service_fee" => [
							"select"  => "
								MAINTB.service_fee
								AS service_fee
							",
							"field"   => "
								MAINTB.service_fee
							",
							"groupBy" => [
								"MAINTB.service_fee",
							],
						],
						"total_amount" => [
							"select"  => "
								MAINTB.total_amount
								AS total_amount
							",
							"field"   => "
								MAINTB.total_amount
							",
							"groupBy" => [
								"MAINTB.total_amount",
							],
						],
						"estimated_shipping_fee" => [
							"select"  => "
								MAINTB.estimated_shipping_fee
								AS estimated_shipping_fee
							",
							"field"   => "
								MAINTB.estimated_shipping_fee
							",
							"groupBy" => [
								"MAINTB.estimated_shipping_fee",
							],
						],
						"seller_tradein_bonus" => [
							"select"  => "
								MAINTB.seller_tradein_bonus
								AS seller_tradein_bonus
							",
							"field"   => "
								MAINTB.seller_tradein_bonus
							",
							"groupBy" => [
								"MAINTB.seller_tradein_bonus",
							],
						],
						"buyer_username" => [
							"select"  => "
								MAINTB.buyer_username
								AS buyer_username
							",
							"field"   => "
								MAINTB.buyer_username
							",
							"groupBy" => [
								"MAINTB.buyer_username",
							],
						],
						"recipient_name" => [
							"select"  => "
								MAINTB.recipient_name
								AS recipient_name
							",
							"field"   => "
								MAINTB.recipient_name
							",
							"groupBy" => [
								"MAINTB.recipient_name",
							],
						],
						"phone_number" => [
							"select"  => "
								MAINTB.phone_number
								AS phone_number
							",
							"field"   => "
								MAINTB.phone_number
							",
							"groupBy" => [
								"MAINTB.phone_number",
							],
						],
						"buyer_note" => [
							"select"  => "
								MAINTB.buyer_note
								AS buyer_note
							",
							"field"   => "
								MAINTB.buyer_note
							",
							"groupBy" => [
								"MAINTB.buyer_note",
							],
						],
						"shipping_address" => [
							"select"  => "
								MAINTB.shipping_address
								AS shipping_address
							",
							"field"   => "
								MAINTB.shipping_address
							",
							"groupBy" => [
								"MAINTB.shipping_address",
							],
						],
						"country" => [
							"select"  => "
								MAINTB.country
								AS country
							",
							"field"   => "
								MAINTB.country
							",
							"groupBy" => [
								"MAINTB.country",
							],
						],
						"province" => [
							"select"  => "
								MAINTB.province
								AS province
							",
							"field"   => "
								MAINTB.province
							",
							"groupBy" => [
								"MAINTB.province",
							],
						],
						"district" => [
							"select"  => "
								MAINTB.district
								AS district
							",
							"field"   => "
								MAINTB.district
							",
							"groupBy" => [
								"MAINTB.district",
							],
						],
						"postal_code" => [
							"select"  => "
								MAINTB.postal_code
								AS postal_code
							",
							"field"   => "
								MAINTB.postal_code
							",
							"groupBy" => [
								"MAINTB.postal_code",
							],
						],
						"order_type" => [
							"select"  => "
								MAINTB.order_type
								AS order_type
							",
							"field"   => "
								MAINTB.order_type
							",
							"groupBy" => [
								"MAINTB.order_type",
							],
						],
						"remark" => [
							"select"  => "
								MAINTB.remark
								AS remark
							",
							"field"   => "
								MAINTB.remark
							",
							"groupBy" => [
								"MAINTB.remark",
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
                        'type'   =>    'report01',
                        'formId' =>    $pl['formId'],
                        'select' =>    [
                            'id',
                            'table_name',
                            'เลขที่กรมธรรม์',
                        ]
                    ]);

                    // main
                        // union
                            $agent_sys_bills = $query['connection']
                                ->table('agent_sys_bills as MAINTB')
                                ->leftJoin(
                                    'agent_sys_agents as SUBTB_agents',

                                    function ($join) {
                                        $join
                                            ->on(
                                                'MAINTB.agent_id',
                                                '=',
                                                'SUBTB_agents.id'
                                            )
                                        ;
                                    }
                                )
                                ->leftJoin(
                                    'agent_sys_company as SUBTB_company',
                                        function ($join) {
                                        $join
                                            ->on(
                                                'MAINTB.company_id',
                                                '=',
                                                'SUBTB_company.id'
                                            )
                                        ;
                                    }
                                )
                                ->select([
                                    ...$all['agent_sys_bills']['รวมแล้ว']['select']
                                ])
                                ->where(
                                    'MAINTB.approved',
                                    '=',
                                    1
                                )
                                ->tap(function ($q) use ($pl, $all) {
                                    $this->applySet['fromTo'](
                                        $q,
                                        'agent_sys_bills',
                                        $pl,
                                        $all,
                                    );
                                })
                                ->groupBy([
                                    ...$all['agent_sys_bills']['รวมแล้ว']['groupBy']
                                ])
                            ;
                            $policy_sys_bills = $query['connection']
                                ->table('policy_sys_bills as MAINTB')
                                ->leftJoin(
                                    'policy_sys_agents as SUBTB_agents',

                                    function ($join) {
                                        $join
                                            ->on(
                                                'MAINTB.agent_id',
                                                '=',
                                                'SUBTB_agents.viriyah'
                                            )
                                            ->orOn(
                                                'MAINTB.agent_id',
                                                '=',
                                                'SUBTB_agents.dhipaya'
                                            )
                                            ->orOn(
                                                'MAINTB.agent_id',
                                                '=',
                                                'SUBTB_agents.thaisri'
                                            )
                                        ;
                                    }
                                )
                                ->select([
                                    ...$all['policy_sys_bills']['รวมแล้ว']['select']
                                ])
                                ->where(
                                    'MAINTB.approved',
                                    '=',
                                    1
                                )
                                ->where(
                                    'MAINTB.insure_type',
                                    'like',
                                    'พรบ%'
                                )
                                ->tap(function ($q) use ($pl, $all, $mF) {
                                    $this->applySet['search'](
                                        $q,
                                        'policy_sys_bills',
                                        $pl,
                                        $all,
                                        $mF
                                    );
                                })
                                ->groupBy([
                                    ...$all['policy_sys_bills']['รวมแล้ว']['groupBy']
                                ])
                            ;

                            $union = $agent_sys_bills
                                ->unionAll($policy_sys_bills)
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
                                // else {
                                //     $base01
                                //         ->orderBy(
                                //             'แพลตฟอร์ม',
                                //             'desc'
                                //         )
                                //     ;
                                // }
                            // orderBy
                        // union

                        $loopData = (clone $base01)
                            ->limit(5)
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
                if($pl['formId'] === 'report2'){
                    $all = $this->sqldata([
                        'type'   =>    'report01',
                        'formId' =>    $pl['formId'],
                        'select' =>    [
                            'created_at',
                        ]
                    ]);

                    // select
                        $monthNumbers =    [];
                        $start        =    Carbon::parse($pl['select']['fromTo']['select']['created_at']['from']);    // 2023-01-01
                        $end          =    Carbon::parse($pl['select']['fromTo']['select']['created_at']['to']);      // 2023-12-31

                        $select = [
                            'agent_sys_agents'  =>    [],
                            'policy_sys_agents' =>    [],
                        ];

                        while ($start <= $end) {
                            $periodStart =    $start->copy()->startOfMonth();    // 2025-07-18 เป็น 2025-07-01
                            $periodEnd   =    $start->copy()->endOfMonth();      // 2025-07-18 เป็น 2025-07-31

                            if ($periodEnd > $end) {
                                $periodEnd = $end->copy();
                            }

                            $monthLabel     =    $periodStart->format('M');                 // 2025-07-18 เป็น Jul
                            $monthNumber    =    (int) $periodStart->format('n');           // ได้เลขเดือน เช่น 1, 2, 3
                            $monthNumbers[] =    $monthNumber;

                            $from =    $periodStart->format('Y-m-d');
                            $to   =    $periodEnd->format('Y-m-d');

                            $select['agent_sys_agents'] = [
                                ...$select['agent_sys_agents'],

                                DB::raw("
                                    SUM(
                                        CASE
                                            WHEN
                                                {$all['agent_sys_agents']['ยังไม่รวม']['created_at']['field']}
                                                    BETWEEN
                                                        '{$from}'
                                                        AND
                                                        '{$to}'
                                                THEN
                                                    SUBTB_bills.policy_fee_net
                                            ELSE
                                                0
                                        END
                                    )
                                    AS
                                    {$monthLabel}_PolicyFeeNet
                                "),
                                DB::raw("
                                    SUM(
                                        CASE
                                            WHEN
                                                {$all['agent_sys_agents']['ยังไม่รวม']['created_at']['field']}
                                                    BETWEEN
                                                        '{$from}'
                                                        AND
                                                        '{$to}'
                                                THEN
                                                    SUBTB_bills.policy_fee
                                            ELSE
                                                0
                                        END
                                    )
                                    AS
                                    {$monthLabel}_PolicyFee
                                ")
                            ];
                            $select['policy_sys_agents'] = [
                                ...$select['policy_sys_agents'],

                                DB::raw("
                                    SUM(
                                        CASE
                                            WHEN
                                                {$all['policy_sys_agents']['ยังไม่รวม']['created_at']['field']}
                                                    BETWEEN
                                                        '{$from}'
                                                        AND
                                                        '{$to}'
                                                THEN
                                                    SUBTB_bills.policy_fee_net
                                            ELSE
                                                0
                                        END
                                    )
                                    AS
                                    {$monthLabel}_PolicyFeeNet
                                "),
                                DB::raw("
                                    SUM(
                                        CASE
                                            WHEN
                                                {$all['policy_sys_agents']['ยังไม่รวม']['created_at']['field']}
                                                    BETWEEN
                                                        '{$from}'
                                                        AND
                                                        '{$to}'
                                                THEN
                                                    SUBTB_bills.policy_fee
                                            ELSE
                                                0
                                        END
                                    )
                                    AS
                                    {$monthLabel}_PolicyFee
                                ")
                            ];

                            $start->addMonth()->startOfMonth();
                        }
                    // select

                    // union
                        $policy_sys_agents =    DB::table('policy_sys_agents as MAINTB')
                            ->leftJoin(
                                'policy_sys_bills as SUBTB_bills',

                                function ($join) use($pl) {
                                    $join
                                        ->on(function ($q) {
                                            $q
                                                ->on(
                                                    'SUBTB_bills.agent_id',
                                                    '=',
                                                    'MAINTB.viriyah'
                                                )
                                                ->orOn(
                                                    'SUBTB_bills.agent_id',
                                                    '=',
                                                    'MAINTB.viriyah2'
                                                )
                                                ->orOn(
                                                    'SUBTB_bills.agent_id',
                                                    '=',
                                                    'MAINTB.dhipaya'
                                                )
                                                ->orOn(
                                                    'SUBTB_bills.agent_id',
                                                    '=',
                                                    'MAINTB.thaisri'
                                                )
                                            ;
                                        })
                                        ->whereBetween(
                                            'SUBTB_bills.created_at',
                                            [
                                                $pl['select']['fromTo']['select']['created_at']['from'],
                                                $pl['select']['fromTo']['select']['created_at']['to'],
                                            ]
                                        )
                                        ->where(
                                            'SUBTB_bills.insure_type',
                                            '=',
                                            'พรบ.'
                                        )
                                        ->where(function ($q2) {
                                            $q2
                                                ->where(
                                                    'SUBTB_bills.delete_reason',
                                                    '=',
                                                    ''
                                                )
                                                ->orWhereNull(
                                                    'SUBTB_bills.delete_reason'
                                                )
                                            ;
                                        })
                                    ;

                                    return $join;
                                }
                            )
                            ->select([
                                ...$all['policy_sys_agents']['รวมแล้ว']['select'],
                                ...$select['policy_sys_agents'],
                            ])
                            ->tap(function ($q) use ($pl, $all) {
                                $this->applySet['fromTo'](
                                    $q,
                                    'policy_sys_agents',
                                    $pl,
                                    $all,
                                );
                            })
                            ->orwhereNull(
                                'SUBTB_bills.agent_id'
                            )
                            ->groupBy([
                                ...$all['policy_sys_agents']['รวมแล้ว']['groupBy'],
                            ])
                        ;

                        $union = $policy_sys_agents
                            // ->unionAll($policy_sys_agents)
                        ;

                        $base01 = DB::
                            query()
                            ->fromSub(
                                $union,
                                'combined'
                            )
                        ;

                        // orderBy
                            if(
                                $pl['orderBy']['field']
                                ||
                                $pl['orderBy']['sort']
                            ){
                                $field =    $pl['orderBy']['field'];
                                $sort  =    $pl['orderBy']['sort'];

                                $orderBy = "{$field} {$sort}";
                            }
                            else {
                                $orderBy = 'agent_group asc';
                            }
                        // orderBy
                    // union

                    $loopData = $base01->get();

                    Log::info([$loopData]);

                    throw new UserMessageException(
                        'ไม่มีแบบฟอร์มที่ระบุ',
                        422
                    );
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



            if($pl['conditional1'] === 'order'){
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
						'order_id',
						'order_status',
						'hot_listing',
						'cancellation_reason',
						'refund_return_status',
						'order_date',
						'payment_time',
						'payment_method',
						'shipping_option',
						'shipping_method',
						'tracking_number',
						'estimated_ship_date',
						'ship_time',
						'delivered_date',
						'seller_balance_credit_date',
						'order_completion_time',
						'cancellation_date',
						'fulfilled_by_shopee',
						'parent_sku_ref',
						'product_name',
						'sku_ref_no',
						'variant_name',
						'shopee_owned',
						'original_price',
						'selling_price',
						'quantity',
						'returned_quantity',
						'total_payment',
						'shopee_discount',
						'seller_voucher_discount',
						'seller_coins_cashback',
						'shopee_voucher_discount',
						'voucher_code',
						'bundle_deal_flag',
						'seller_bundle_discount',
						'shopee_bundle_discount',
						'coins_discount',
						'payment_channel_promo',
						'tradein_discount',
						'tradein_bonus',
						'commission_fee',
						'transaction_fee',
						'buyer_paid_amount',
						'buyer_shipping_fee',
						'return_shipping_fee',
						'service_fee',
						'total_amount',
						'estimated_shipping_fee',
						'seller_tradein_bonus',
						'buyer_username',
						'recipient_name',
						'phone_number',
						'buyer_note',
						'shipping_address',
						'country',
						'province',
						'district',
						'postal_code',
						'order_type',
						'remark',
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
							'api_shopee_order as MAINTB'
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
