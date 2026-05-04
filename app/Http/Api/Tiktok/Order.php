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
						['Sort'=>'order_id','ColText'=>'order_id','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_status','ColText'=>'order_status','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_substatus','ColText'=>'order_substatus','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'cancellation_return_type','ColText'=>'cancellation_return_type','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_type','ColText'=>'order_type','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_id','ColText'=>'sku_id','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_sku','ColText'=>'seller_sku','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'product_name','ColText'=>'product_name','ColWidth'=>220,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'variation','ColText'=>'variation','ColWidth'=>160,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'quantity','ColText'=>'quantity','ColWidth'=>100,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'return_quantity','ColText'=>'return_quantity','ColWidth'=>120,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_unit_price','ColText'=>'sku_unit_price','ColWidth'=>120,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_subtotal_before_discount','ColText'=>'sku_subtotal_before_discount','ColWidth'=>180,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_platform_discount','ColText'=>'sku_platform_discount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_seller_discount','ColText'=>'sku_seller_discount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sku_subtotal_after_discount','ColText'=>'sku_subtotal_after_discount','ColWidth'=>180,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_fee_after_discount','ColText'=>'shipping_fee_after_discount','ColWidth'=>180,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_fee_original','ColText'=>'shipping_fee_original','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_fee_seller_discount','ColText'=>'shipping_fee_seller_discount','ColWidth'=>180,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_fee_platform_discount','ColText'=>'shipping_fee_platform_discount','ColWidth'=>190,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'payment_platform_discount','ColText'=>'payment_platform_discount','ColWidth'=>180,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'taxes','ColText'=>'taxes','ColWidth'=>120,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_amount','ColText'=>'order_amount','ColWidth'=>130,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'order_refund_amount','ColText'=>'order_refund_amount','ColWidth'=>150,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'created_at','ColText'=>'created_at','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'paid_at','ColText'=>'paid_at','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'rts_at','ColText'=>'rts_at','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipped_at','ColText'=>'shipped_at','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'delivered_at','ColText'=>'delivered_at','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'cancelled_at','ColText'=>'cancelled_at','ColWidth'=>140,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'cancel_by','ColText'=>'cancel_by','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'cancel_reason','ColText'=>'cancel_reason','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'fulfillment_type','ColText'=>'fulfillment_type','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'warehouse_name','ColText'=>'warehouse_name','ColWidth'=>160,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tracking_id','ColText'=>'tracking_id','ColWidth'=>160,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'delivery_option','ColText'=>'delivery_option','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'shipping_provider_name','ColText'=>'shipping_provider_name','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_message','ColText'=>'buyer_message','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_username','ColText'=>'buyer_username','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'recipient_name','ColText'=>'recipient_name','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'phone_number','ColText'=>'phone_number','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'zipcode','ColText'=>'zipcode','ColWidth'=>100,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'country','ColText'=>'country','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'province','ColText'=>'province','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'district','ColText'=>'district','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'sub_district','ColText'=>'sub_district','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'address_detail','ColText'=>'address_detail','ColWidth'=>220,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'address_additional','ColText'=>'address_additional','ColWidth'=>220,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'payment_method','ColText'=>'payment_method','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'weight_kg','ColText'=>'weight_kg','ColWidth'=>100,'ColAlign'=>2,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'product_category','ColText'=>'product_category','ColWidth'=>160,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'package_id','ColText'=>'package_id','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'seller_note','ColText'=>'seller_note','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'checked_status','ColText'=>'checked_status','ColWidth'=>120,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'checked_by','ColText'=>'checked_by','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'request_tax_invoice','ColText'=>'request_tax_invoice','ColWidth'=>150,'ColAlign'=>1,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_tax_id','ColText'=>'buyer_tax_id','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tax_type','ColText'=>'tax_type','ColWidth'=>120,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'buyer_full_name','ColText'=>'buyer_full_name','ColWidth'=>160,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tax_email','ColText'=>'tax_email','ColWidth'=>180,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tax_phone','ColText'=>'tax_phone','ColWidth'=>140,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tax_registered_address','ColText'=>'tax_registered_address','ColWidth'=>220,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
						['Sort'=>'tax_address_type','ColText'=>'tax_address_type','ColWidth'=>150,'ColAlign'=>0,'TrIndex'=>1,'ColSpan'=>1,'RowSpan'=>2],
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
				['FieldName' => 'order_id', 'ColText' => 'order_id', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'order_status', 'ColText' => 'order_status', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'order_substatus', 'ColText' => 'order_substatus', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'cancellation_return_type', 'ColText' => 'cancellation_return_type', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'order_type', 'ColText' => 'order_type', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sku_id', 'ColText' => 'sku_id', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'seller_sku', 'ColText' => 'seller_sku', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'product_name', 'ColText' => 'product_name', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'variation', 'ColText' => 'variation', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'quantity', 'ColText' => 'quantity', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'return_quantity', 'ColText' => 'return_quantity', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sku_unit_price', 'ColText' => 'sku_unit_price', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sku_subtotal_before_discount', 'ColText' => 'sku_subtotal_before_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sku_platform_discount', 'ColText' => 'sku_platform_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sku_seller_discount', 'ColText' => 'sku_seller_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sku_subtotal_after_discount', 'ColText' => 'sku_subtotal_after_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'shipping_fee_after_discount', 'ColText' => 'shipping_fee_after_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'shipping_fee_original', 'ColText' => 'shipping_fee_original', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'shipping_fee_seller_discount', 'ColText' => 'shipping_fee_seller_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'shipping_fee_platform_discount', 'ColText' => 'shipping_fee_platform_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'payment_platform_discount', 'ColText' => 'payment_platform_discount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'taxes', 'ColText' => 'taxes', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'order_amount', 'ColText' => 'order_amount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'order_refund_amount', 'ColText' => 'order_refund_amount', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'created_at', 'ColText' => 'created_at', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'paid_at', 'ColText' => 'paid_at', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'rts_at', 'ColText' => 'rts_at', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'shipped_at', 'ColText' => 'shipped_at', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'delivered_at', 'ColText' => 'delivered_at', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'cancelled_at', 'ColText' => 'cancelled_at', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'cancel_by', 'ColText' => 'cancel_by', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'cancel_reason', 'ColText' => 'cancel_reason', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'fulfillment_type', 'ColText' => 'fulfillment_type', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'warehouse_name', 'ColText' => 'warehouse_name', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'tracking_id', 'ColText' => 'tracking_id', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'delivery_option', 'ColText' => 'delivery_option', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'shipping_provider_name', 'ColText' => 'shipping_provider_name', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'buyer_message', 'ColText' => 'buyer_message', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'buyer_username', 'ColText' => 'buyer_username', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'recipient_name', 'ColText' => 'recipient_name', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'phone_number', 'ColText' => 'phone_number', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'zipcode', 'ColText' => 'zipcode', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'country', 'ColText' => 'country', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'province', 'ColText' => 'province', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'district', 'ColText' => 'district', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'sub_district', 'ColText' => 'sub_district', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'address_detail', 'ColText' => 'address_detail', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'address_additional', 'ColText' => 'address_additional', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'payment_method', 'ColText' => 'payment_method', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'weight_kg', 'ColText' => 'weight_kg', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'product_category', 'ColText' => 'product_category', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'package_id', 'ColText' => 'package_id', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'seller_note', 'ColText' => 'seller_note', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'checked_status', 'ColText' => 'checked_status', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'checked_by', 'ColText' => 'checked_by', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'request_tax_invoice', 'ColText' => 'request_tax_invoice', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'buyer_tax_id', 'ColText' => 'buyer_tax_id', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'tax_type', 'ColText' => 'tax_type', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'buyer_full_name', 'ColText' => 'buyer_full_name', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'tax_email', 'ColText' => 'tax_email', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'tax_phone', 'ColText' => 'tax_phone', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'tax_registered_address', 'ColText' => 'tax_registered_address', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
				['FieldName' => 'tax_address_type', 'ColText' => 'tax_address_type', 'ColAlign' => 0, 'TypeField' => '', 'TypeData' => ''],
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
						'order_substatus',
						'cancellation_return_type',
						'order_type',
						'sku_id',
						'seller_sku',
						'product_name',
						'variation',
						'quantity',
						'return_quantity',
						'sku_unit_price',
						'sku_subtotal_before_discount',
						'sku_platform_discount',
						'sku_seller_discount',
						'sku_subtotal_after_discount',
						'shipping_fee_after_discount',
						'shipping_fee_original',
						'shipping_fee_seller_discount',
						'shipping_fee_platform_discount',
						'payment_platform_discount',
						'taxes',
						'order_amount',
						'order_refund_amount',
						'created_at',
						'paid_at',
						'rts_at',
						'shipped_at',
						'delivered_at',
						'cancelled_at',
						'cancel_by',
						'cancel_reason',
						'fulfillment_type',
						'warehouse_name',
						'tracking_id',
						'delivery_option',
						'shipping_provider_name',
						'buyer_message',
						'buyer_username',
						'recipient_name',
						'phone_number',
						'zipcode',
						'country',
						'province',
						'district',
						'sub_district',
						'address_detail',
						'address_additional',
						'payment_method',
						'weight_kg',
						'product_category',
						'package_id',
						'seller_note',
						'checked_status',
						'checked_by',
						'request_tax_invoice',
						'buyer_tax_id',
						'tax_type',
						'buyer_full_name',
						'tax_email',
						'tax_phone',
						'tax_registered_address',
						'tax_address_type',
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
