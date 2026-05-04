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

class Income extends BaseController {
   	// ตัวแปร
        public array $mF =    [
            'SLKSysTRFormat' => [
                'SortBy'     =>    [
                    [
                        'field' =>    'adjustment_id',
                        'sort'  =>    'DESC',
                    ]
                ],
                'PrimaryKey' =>    'adjustment_id',
                'Title'      =>    'Tiktok',
                'Connection' =>    'sqlsrv',
				'HTMLThead' => [
					[
						[
							'Sort'     => 'adjustment_id',
							'ColText'  => 'adjustment_id',
							'ColWidth' => 140,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'transaction_type',
							'ColText'  => 'transaction_type',
							'ColWidth' => 140,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'order_created_at',
							'ColText'  => 'order_created_at',
							'ColWidth' => 140,
							'ColAlign' => 1,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'order_settled_at',
							'ColText'  => 'order_settled_at',
							'ColWidth' => 140,
							'ColAlign' => 1,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'currency',
							'ColText'  => 'currency',
							'ColWidth' => 100,
							'ColAlign' => 1,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'total_settlement_amount',
							'ColText'  => 'total_settlement_amount',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'total_revenue',
							'ColText'  => 'total_revenue',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'subtotal_after_seller_discount',
							'ColText'  => 'subtotal_after_seller_discount',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'subtotal_before_discount',
							'ColText'  => 'subtotal_before_discount',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'seller_discount',
							'ColText'  => 'seller_discount',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refund_subtotal_after_seller_discount',
							'ColText'  => 'refund_subtotal_after_seller_discount',
							'ColWidth' => 190,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refund_subtotal_before_discount',
							'ColText'  => 'refund_subtotal_before_discount',
							'ColWidth' => 190,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refund_seller_discount',
							'ColText'  => 'refund_seller_discount',
							'ColWidth' => 160,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'total_fees',
							'ColText'  => 'total_fees',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'transaction_fee',
							'ColText'  => 'transaction_fee',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'tiktok_commission_fee',
							'ColText'  => 'tiktok_commission_fee',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'installment_interest_fee',
							'ColText'  => 'installment_interest_fee',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'seller_shipping_fee',
							'ColText'  => 'seller_shipping_fee',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'actual_shipping_fee',
							'ColText'  => 'actual_shipping_fee',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'platform_shipping_discount',
							'ColText'  => 'platform_shipping_discount',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'customer_shipping_fee',
							'ColText'  => 'customer_shipping_fee',
							'ColWidth' => 160,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'actual_return_shipping_fee',
							'ColText'  => 'actual_return_shipping_fee',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refunded_customer_shipping_fee',
							'ColText'  => 'refunded_customer_shipping_fee',
							'ColWidth' => 200,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'shipping_subsidy',
							'ColText'  => 'shipping_subsidy',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'exchange_shipping_fee_customer',
							'ColText'  => 'exchange_shipping_fee_customer',
							'ColWidth' => 210,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'replacement_shipping_fee_customer',
							'ColText'  => 'replacement_shipping_fee_customer',
							'ColWidth' => 220,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_commission',
							'ColText'  => 'affiliate_commission',
							'ColWidth' => 160,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_commission_before_pit',
							'ColText'  => 'affiliate_commission_before_pit',
							'ColWidth' => 210,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_pit_withheld',
							'ColText'  => 'affiliate_pit_withheld',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_partner_commission',
							'ColText'  => 'affiliate_partner_commission',
							'ColWidth' => 190,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_ads_commission',
							'ColText'  => 'affiliate_ads_commission',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_ads_commission_before_pit',
							'ColText'  => 'affiliate_ads_commission_before_pit',
							'ColWidth' => 230,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_ads_pit_withheld',
							'ColText'  => 'affiliate_ads_pit_withheld',
							'ColWidth' => 190,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_commission_deposit',
							'ColText'  => 'affiliate_commission_deposit',
							'ColWidth' => 200,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_commission_refund',
							'ColText'  => 'affiliate_commission_refund',
							'ColWidth' => 190,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'affiliate_partner_ads_commission',
							'ColText'  => 'affiliate_partner_ads_commission',
							'ColWidth' => 220,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'sfp_service_fee',
							'ColText'  => 'sfp_service_fee',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'cashback_service_fee',
							'ColText'  => 'cashback_service_fee',
							'ColWidth' => 160,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'live_special_service_fee',
							'ColText'  => 'live_special_service_fee',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'voucher_xtra_service_fee',
							'ColText'  => 'voucher_xtra_service_fee',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'eams_service_fee',
							'ColText'  => 'eams_service_fee',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'flash_sale_service_fee',
							'ColText'  => 'flash_sale_service_fee',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'paylater_program_fee',
							'ColText'  => 'paylater_program_fee',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'commerce_growth_fee',
							'ColText'  => 'commerce_growth_fee',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'infrastructure_fee',
							'ColText'  => 'infrastructure_fee',
							'ColWidth' => 160,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'campaign_resource_fee',
							'ColText'  => 'campaign_resource_fee',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'preorder_service_fee',
							'ColText'  => 'preorder_service_fee',
							'ColWidth' => 170,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'adjustment_amount',
							'ColText'  => 'adjustment_amount',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'related_order_id',
							'ColText'  => 'related_order_id',
							'ColWidth' => 150,
							'ColAlign' => 0,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'customer_payment',
							'ColText'  => 'customer_payment',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'customer_refund',
							'ColText'  => 'customer_refund',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'seller_cofunded_voucher_discount',
							'ColText'  => 'seller_cofunded_voucher_discount',
							'ColWidth' => 210,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refund_seller_cofunded_voucher_discount',
							'ColText'  => 'refund_seller_cofunded_voucher_discount',
							'ColWidth' => 250,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'platform_discount',
							'ColText'  => 'platform_discount',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refund_platform_discount',
							'ColText'  => 'refund_platform_discount',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'platform_cofunded_voucher_discount',
							'ColText'  => 'platform_cofunded_voucher_discount',
							'ColWidth' => 230,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'refund_platform_cofunded_voucher_discount',
							'ColText'  => 'refund_platform_cofunded_voucher_discount',
							'ColWidth' => 270,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'seller_shipping_discount',
							'ColText'  => 'seller_shipping_discount',
							'ColWidth' => 180,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'estimated_weight_g',
							'ColText'  => 'estimated_weight_g',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'actual_weight_g',
							'ColText'  => 'actual_weight_g',
							'ColWidth' => 140,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'shopping_center_items',
							'ColText'  => 'shopping_center_items',
							'ColWidth' => 150,
							'ColAlign' => 2,
							'TrIndex'  => 1,
							'ColSpan'  => 1,
							'RowSpan'  => 2,
						],
						[
							'Sort'     => 'customer_payment_bank',
							'ColText'  => 'customer_payment_bank',
							'ColWidth' => 170,
							'ColAlign' => 0,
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
					'FieldName' => 'adjustment_id',
					'ColText'   => 'adjustment_id',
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
					'FieldName' => 'order_created_at',
					'ColText'   => 'order_created_at',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'order_settled_at',
					'ColText'   => 'order_settled_at',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'currency',
					'ColText'   => 'currency',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'total_settlement_amount',
					'ColText'   => 'total_settlement_amount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'total_revenue',
					'ColText'   => 'total_revenue',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'subtotal_after_seller_discount',
					'ColText'   => 'subtotal_after_seller_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'subtotal_before_discount',
					'ColText'   => 'subtotal_before_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'seller_discount',
					'ColText'   => 'seller_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refund_subtotal_after_seller_discount',
					'ColText'   => 'refund_subtotal_after_seller_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refund_subtotal_before_discount',
					'ColText'   => 'refund_subtotal_before_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refund_seller_discount',
					'ColText'   => 'refund_seller_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'total_fees',
					'ColText'   => 'total_fees',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'transaction_fee',
					'ColText'   => 'transaction_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'tiktok_commission_fee',
					'ColText'   => 'tiktok_commission_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'installment_interest_fee',
					'ColText'   => 'installment_interest_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'seller_shipping_fee',
					'ColText'   => 'seller_shipping_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'actual_shipping_fee',
					'ColText'   => 'actual_shipping_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'platform_shipping_discount',
					'ColText'   => 'platform_shipping_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'customer_shipping_fee',
					'ColText'   => 'customer_shipping_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'actual_return_shipping_fee',
					'ColText'   => 'actual_return_shipping_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refunded_customer_shipping_fee',
					'ColText'   => 'refunded_customer_shipping_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'shipping_subsidy',
					'ColText'   => 'shipping_subsidy',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'exchange_shipping_fee_customer',
					'ColText'   => 'exchange_shipping_fee_customer',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'replacement_shipping_fee_customer',
					'ColText'   => 'replacement_shipping_fee_customer',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_commission',
					'ColText'   => 'affiliate_commission',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_commission_before_pit',
					'ColText'   => 'affiliate_commission_before_pit',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_pit_withheld',
					'ColText'   => 'affiliate_pit_withheld',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_partner_commission',
					'ColText'   => 'affiliate_partner_commission',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_ads_commission',
					'ColText'   => 'affiliate_ads_commission',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_ads_commission_before_pit',
					'ColText'   => 'affiliate_ads_commission_before_pit',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_ads_pit_withheld',
					'ColText'   => 'affiliate_ads_pit_withheld',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_commission_deposit',
					'ColText'   => 'affiliate_commission_deposit',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_commission_refund',
					'ColText'   => 'affiliate_commission_refund',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'affiliate_partner_ads_commission',
					'ColText'   => 'affiliate_partner_ads_commission',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'sfp_service_fee',
					'ColText'   => 'sfp_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'cashback_service_fee',
					'ColText'   => 'cashback_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'live_special_service_fee',
					'ColText'   => 'live_special_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'voucher_xtra_service_fee',
					'ColText'   => 'voucher_xtra_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'eams_service_fee',
					'ColText'   => 'eams_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'flash_sale_service_fee',
					'ColText'   => 'flash_sale_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'paylater_program_fee',
					'ColText'   => 'paylater_program_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'commerce_growth_fee',
					'ColText'   => 'commerce_growth_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'infrastructure_fee',
					'ColText'   => 'infrastructure_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'campaign_resource_fee',
					'ColText'   => 'campaign_resource_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'preorder_service_fee',
					'ColText'   => 'preorder_service_fee',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'adjustment_amount',
					'ColText'   => 'adjustment_amount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'related_order_id',
					'ColText'   => 'related_order_id',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'customer_payment',
					'ColText'   => 'customer_payment',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'customer_refund',
					'ColText'   => 'customer_refund',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'seller_cofunded_voucher_discount',
					'ColText'   => 'seller_cofunded_voucher_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refund_seller_cofunded_voucher_discount',
					'ColText'   => 'refund_seller_cofunded_voucher_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'platform_discount',
					'ColText'   => 'platform_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refund_platform_discount',
					'ColText'   => 'refund_platform_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'platform_cofunded_voucher_discount',
					'ColText'   => 'platform_cofunded_voucher_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'refund_platform_cofunded_voucher_discount',
					'ColText'   => 'refund_platform_cofunded_voucher_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'seller_shipping_discount',
					'ColText'   => 'seller_shipping_discount',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'estimated_weight_g',
					'ColText'   => 'estimated_weight_g',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'actual_weight_g',
					'ColText'   => 'actual_weight_g',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'shopping_center_items',
					'ColText'   => 'shopping_center_items',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
				[
					'FieldName' => 'customer_payment_bank',
					'ColText'   => 'customer_payment_bank',
					'ColAlign'  => 0,
					'TypeField' => '',
					'TypeData'  => '',
				],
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
                'api_tiktok_income' => [
                    'รวมแล้ว' => [
                        'select'  =>    [],
                        'groupBy' =>    [],
                    ],
					"ยังไม่รวม" => [
						"adjustment_id" => [
							"select"  => "MAINTB.adjustment_id AS adjustment_id",
							"field"   => "MAINTB.adjustment_id",
							"groupBy" => ["MAINTB.adjustment_id"],
						],
						"transaction_type" => [
							"select"  => "MAINTB.transaction_type AS transaction_type",
							"field"   => "MAINTB.transaction_type",
							"groupBy" => ["MAINTB.transaction_type"],
						],
						"order_created_at" => [
							"select"  => "MAINTB.order_created_at AS order_created_at",
							"field"   => "MAINTB.order_created_at",
							"groupBy" => ["MAINTB.order_created_at"],
						],
						"order_settled_at" => [
							"select"  => "MAINTB.order_settled_at AS order_settled_at",
							"field"   => "MAINTB.order_settled_at",
							"groupBy" => ["MAINTB.order_settled_at"],
						],
						"currency" => [
							"select"  => "MAINTB.currency AS currency",
							"field"   => "MAINTB.currency",
							"groupBy" => ["MAINTB.currency"],
						],
						"total_settlement_amount" => [
							"select"  => "MAINTB.total_settlement_amount AS total_settlement_amount",
							"field"   => "MAINTB.total_settlement_amount",
							"groupBy" => ["MAINTB.total_settlement_amount"],
						],
						"total_revenue" => [
							"select"  => "MAINTB.total_revenue AS total_revenue",
							"field"   => "MAINTB.total_revenue",
							"groupBy" => ["MAINTB.total_revenue"],
						],
						"subtotal_after_seller_discount" => [
							"select"  => "MAINTB.subtotal_after_seller_discount AS subtotal_after_seller_discount",
							"field"   => "MAINTB.subtotal_after_seller_discount",
							"groupBy" => ["MAINTB.subtotal_after_seller_discount"],
						],
						"subtotal_before_discount" => [
							"select"  => "MAINTB.subtotal_before_discount AS subtotal_before_discount",
							"field"   => "MAINTB.subtotal_before_discount",
							"groupBy" => ["MAINTB.subtotal_before_discount"],
						],
						"seller_discount" => [
							"select"  => "MAINTB.seller_discount AS seller_discount",
							"field"   => "MAINTB.seller_discount",
							"groupBy" => ["MAINTB.seller_discount"],
						],
						"refund_subtotal_after_seller_discount" => [
							"select"  => "MAINTB.refund_subtotal_after_seller_discount AS refund_subtotal_after_seller_discount",
							"field"   => "MAINTB.refund_subtotal_after_seller_discount",
							"groupBy" => ["MAINTB.refund_subtotal_after_seller_discount"],
						],
						"refund_subtotal_before_discount" => [
							"select"  => "MAINTB.refund_subtotal_before_discount AS refund_subtotal_before_discount",
							"field"   => "MAINTB.refund_subtotal_before_discount",
							"groupBy" => ["MAINTB.refund_subtotal_before_discount"],
						],
						"refund_seller_discount" => [
							"select"  => "MAINTB.refund_seller_discount AS refund_seller_discount",
							"field"   => "MAINTB.refund_seller_discount",
							"groupBy" => ["MAINTB.refund_seller_discount"],
						],
						"total_fees" => [
							"select"  => "MAINTB.total_fees AS total_fees",
							"field"   => "MAINTB.total_fees",
							"groupBy" => ["MAINTB.total_fees"],
						],
						"transaction_fee" => [
							"select"  => "MAINTB.transaction_fee AS transaction_fee",
							"field"   => "MAINTB.transaction_fee",
							"groupBy" => ["MAINTB.transaction_fee"],
						],
						"tiktok_commission_fee" => [
							"select"  => "MAINTB.tiktok_commission_fee AS tiktok_commission_fee",
							"field"   => "MAINTB.tiktok_commission_fee",
							"groupBy" => ["MAINTB.tiktok_commission_fee"],
						],
						"installment_interest_fee" => [
							"select"  => "MAINTB.installment_interest_fee AS installment_interest_fee",
							"field"   => "MAINTB.installment_interest_fee",
							"groupBy" => ["MAINTB.installment_interest_fee"],
						],
						"seller_shipping_fee" => [
							"select"  => "MAINTB.seller_shipping_fee AS seller_shipping_fee",
							"field"   => "MAINTB.seller_shipping_fee",
							"groupBy" => ["MAINTB.seller_shipping_fee"],
						],
						"actual_shipping_fee" => [
							"select"  => "MAINTB.actual_shipping_fee AS actual_shipping_fee",
							"field"   => "MAINTB.actual_shipping_fee",
							"groupBy" => ["MAINTB.actual_shipping_fee"],
						],
						"platform_shipping_discount" => [
							"select"  => "MAINTB.platform_shipping_discount AS platform_shipping_discount",
							"field"   => "MAINTB.platform_shipping_discount",
							"groupBy" => ["MAINTB.platform_shipping_discount"],
						],
						"customer_shipping_fee" => [
							"select"  => "MAINTB.customer_shipping_fee AS customer_shipping_fee",
							"field"   => "MAINTB.customer_shipping_fee",
							"groupBy" => ["MAINTB.customer_shipping_fee"],
						],
						"actual_return_shipping_fee" => [
							"select"  => "MAINTB.actual_return_shipping_fee AS actual_return_shipping_fee",
							"field"   => "MAINTB.actual_return_shipping_fee",
							"groupBy" => ["MAINTB.actual_return_shipping_fee"],
						],
						"refunded_customer_shipping_fee" => [
							"select"  => "MAINTB.refunded_customer_shipping_fee AS refunded_customer_shipping_fee",
							"field"   => "MAINTB.refunded_customer_shipping_fee",
							"groupBy" => ["MAINTB.refunded_customer_shipping_fee"],
						],
						"shipping_subsidy" => [
							"select"  => "MAINTB.shipping_subsidy AS shipping_subsidy",
							"field"   => "MAINTB.shipping_subsidy",
							"groupBy" => ["MAINTB.shipping_subsidy"],
						],
						"exchange_shipping_fee_customer" => [
							"select"  => "MAINTB.exchange_shipping_fee_customer AS exchange_shipping_fee_customer",
							"field"   => "MAINTB.exchange_shipping_fee_customer",
							"groupBy" => ["MAINTB.exchange_shipping_fee_customer"],
						],
						"replacement_shipping_fee_customer" => [
							"select"  => "MAINTB.replacement_shipping_fee_customer AS replacement_shipping_fee_customer",
							"field"   => "MAINTB.replacement_shipping_fee_customer",
							"groupBy" => ["MAINTB.replacement_shipping_fee_customer"],
						],
						"affiliate_commission" => [
							"select"  => "MAINTB.affiliate_commission AS affiliate_commission",
							"field"   => "MAINTB.affiliate_commission",
							"groupBy" => ["MAINTB.affiliate_commission"],
						],
						"affiliate_commission_before_pit" => [
							"select"  => "MAINTB.affiliate_commission_before_pit AS affiliate_commission_before_pit",
							"field"   => "MAINTB.affiliate_commission_before_pit",
							"groupBy" => ["MAINTB.affiliate_commission_before_pit"],
						],
						"affiliate_pit_withheld" => [
							"select"  => "MAINTB.affiliate_pit_withheld AS affiliate_pit_withheld",
							"field"   => "MAINTB.affiliate_pit_withheld",
							"groupBy" => ["MAINTB.affiliate_pit_withheld"],
						],
						"affiliate_partner_commission" => [
							"select"  => "MAINTB.affiliate_partner_commission AS affiliate_partner_commission",
							"field"   => "MAINTB.affiliate_partner_commission",
							"groupBy" => ["MAINTB.affiliate_partner_commission"],
						],
						"affiliate_ads_commission" => [
							"select"  => "MAINTB.affiliate_ads_commission AS affiliate_ads_commission",
							"field"   => "MAINTB.affiliate_ads_commission",
							"groupBy" => ["MAINTB.affiliate_ads_commission"],
						],
						"affiliate_ads_commission_before_pit" => [
							"select"  => "MAINTB.affiliate_ads_commission_before_pit AS affiliate_ads_commission_before_pit",
							"field"   => "MAINTB.affiliate_ads_commission_before_pit",
							"groupBy" => ["MAINTB.affiliate_ads_commission_before_pit"],
						],
						"affiliate_ads_pit_withheld" => [
							"select"  => "MAINTB.affiliate_ads_pit_withheld AS affiliate_ads_pit_withheld",
							"field"   => "MAINTB.affiliate_ads_pit_withheld",
							"groupBy" => ["MAINTB.affiliate_ads_pit_withheld"],
						],
						"affiliate_commission_deposit" => [
							"select"  => "MAINTB.affiliate_commission_deposit AS affiliate_commission_deposit",
							"field"   => "MAINTB.affiliate_commission_deposit",
							"groupBy" => ["MAINTB.affiliate_commission_deposit"],
						],
						"affiliate_commission_refund" => [
							"select"  => "MAINTB.affiliate_commission_refund AS affiliate_commission_refund",
							"field"   => "MAINTB.affiliate_commission_refund",
							"groupBy" => ["MAINTB.affiliate_commission_refund"],
						],
						"affiliate_partner_ads_commission" => [
							"select"  => "MAINTB.affiliate_partner_ads_commission AS affiliate_partner_ads_commission",
							"field"   => "MAINTB.affiliate_partner_ads_commission",
							"groupBy" => ["MAINTB.affiliate_partner_ads_commission"],
						],
						"sfp_service_fee" => [
							"select"  => "MAINTB.sfp_service_fee AS sfp_service_fee",
							"field"   => "MAINTB.sfp_service_fee",
							"groupBy" => ["MAINTB.sfp_service_fee"],
						],
						"cashback_service_fee" => [
							"select"  => "MAINTB.cashback_service_fee AS cashback_service_fee",
							"field"   => "MAINTB.cashback_service_fee",
							"groupBy" => ["MAINTB.cashback_service_fee"],
						],
						"live_special_service_fee" => [
							"select"  => "MAINTB.live_special_service_fee AS live_special_service_fee",
							"field"   => "MAINTB.live_special_service_fee",
							"groupBy" => ["MAINTB.live_special_service_fee"],
						],
						"voucher_xtra_service_fee" => [
							"select"  => "MAINTB.voucher_xtra_service_fee AS voucher_xtra_service_fee",
							"field"   => "MAINTB.voucher_xtra_service_fee",
							"groupBy" => ["MAINTB.voucher_xtra_service_fee"],
						],
						"eams_service_fee" => [
							"select"  => "MAINTB.eams_service_fee AS eams_service_fee",
							"field"   => "MAINTB.eams_service_fee",
							"groupBy" => ["MAINTB.eams_service_fee"],
						],
						"flash_sale_service_fee" => [
							"select"  => "MAINTB.flash_sale_service_fee AS flash_sale_service_fee",
							"field"   => "MAINTB.flash_sale_service_fee",
							"groupBy" => ["MAINTB.flash_sale_service_fee"],
						],
						"paylater_program_fee" => [
							"select"  => "MAINTB.paylater_program_fee AS paylater_program_fee",
							"field"   => "MAINTB.paylater_program_fee",
							"groupBy" => ["MAINTB.paylater_program_fee"],
						],
						"commerce_growth_fee" => [
							"select"  => "MAINTB.commerce_growth_fee AS commerce_growth_fee",
							"field"   => "MAINTB.commerce_growth_fee",
							"groupBy" => ["MAINTB.commerce_growth_fee"],
						],
						"infrastructure_fee" => [
							"select"  => "MAINTB.infrastructure_fee AS infrastructure_fee",
							"field"   => "MAINTB.infrastructure_fee",
							"groupBy" => ["MAINTB.infrastructure_fee"],
						],
						"campaign_resource_fee" => [
							"select"  => "MAINTB.campaign_resource_fee AS campaign_resource_fee",
							"field"   => "MAINTB.campaign_resource_fee",
							"groupBy" => ["MAINTB.campaign_resource_fee"],
						],
						"preorder_service_fee" => [
							"select"  => "MAINTB.preorder_service_fee AS preorder_service_fee",
							"field"   => "MAINTB.preorder_service_fee",
							"groupBy" => ["MAINTB.preorder_service_fee"],
						],
						"adjustment_amount" => [
							"select"  => "MAINTB.adjustment_amount AS adjustment_amount",
							"field"   => "MAINTB.adjustment_amount",
							"groupBy" => ["MAINTB.adjustment_amount"],
						],
						"related_order_id" => [
							"select"  => "MAINTB.related_order_id AS related_order_id",
							"field"   => "MAINTB.related_order_id",
							"groupBy" => ["MAINTB.related_order_id"],
						],
						"customer_payment" => [
							"select"  => "MAINTB.customer_payment AS customer_payment",
							"field"   => "MAINTB.customer_payment",
							"groupBy" => ["MAINTB.customer_payment"],
						],
						"customer_refund" => [
							"select"  => "MAINTB.customer_refund AS customer_refund",
							"field"   => "MAINTB.customer_refund",
							"groupBy" => ["MAINTB.customer_refund"],
						],
						"seller_cofunded_voucher_discount" => [
							"select"  => "MAINTB.seller_cofunded_voucher_discount AS seller_cofunded_voucher_discount",
							"field"   => "MAINTB.seller_cofunded_voucher_discount",
							"groupBy" => ["MAINTB.seller_cofunded_voucher_discount"],
						],
						"refund_seller_cofunded_voucher_discount" => [
							"select"  => "MAINTB.refund_seller_cofunded_voucher_discount AS refund_seller_cofunded_voucher_discount",
							"field"   => "MAINTB.refund_seller_cofunded_voucher_discount",
							"groupBy" => ["MAINTB.refund_seller_cofunded_voucher_discount"],
						],
						"platform_discount" => [
							"select"  => "MAINTB.platform_discount AS platform_discount",
							"field"   => "MAINTB.platform_discount",
							"groupBy" => ["MAINTB.platform_discount"],
						],
						"refund_platform_discount" => [
							"select"  => "MAINTB.refund_platform_discount AS refund_platform_discount",
							"field"   => "MAINTB.refund_platform_discount",
							"groupBy" => ["MAINTB.refund_platform_discount"],
						],
						"platform_cofunded_voucher_discount" => [
							"select"  => "MAINTB.platform_cofunded_voucher_discount AS platform_cofunded_voucher_discount",
							"field"   => "MAINTB.platform_cofunded_voucher_discount",
							"groupBy" => ["MAINTB.platform_cofunded_voucher_discount"],
						],
						"refund_platform_cofunded_voucher_discount" => [
							"select"  => "MAINTB.refund_platform_cofunded_voucher_discount AS refund_platform_cofunded_voucher_discount",
							"field"   => "MAINTB.refund_platform_cofunded_voucher_discount",
							"groupBy" => ["MAINTB.refund_platform_cofunded_voucher_discount"],
						],
						"seller_shipping_discount" => [
							"select"  => "MAINTB.seller_shipping_discount AS seller_shipping_discount",
							"field"   => "MAINTB.seller_shipping_discount",
							"groupBy" => ["MAINTB.seller_shipping_discount"],
						],
						"estimated_weight_g" => [
							"select"  => "MAINTB.estimated_weight_g AS estimated_weight_g",
							"field"   => "MAINTB.estimated_weight_g",
							"groupBy" => ["MAINTB.estimated_weight_g"],
						],
						"actual_weight_g" => [
							"select"  => "MAINTB.actual_weight_g AS actual_weight_g",
							"field"   => "MAINTB.actual_weight_g",
							"groupBy" => ["MAINTB.actual_weight_g"],
						],
						"shopping_center_items" => [
							"select"  => "MAINTB.shopping_center_items AS shopping_center_items",
							"field"   => "MAINTB.shopping_center_items",
							"groupBy" => ["MAINTB.shopping_center_items"],
						],
						"customer_payment_bank" => [
							"select"  => "MAINTB.customer_payment_bank AS customer_payment_bank",
							"field"   => "MAINTB.customer_payment_bank",
							"groupBy" => ["MAINTB.customer_payment_bank"],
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
						'adjustment_id',
						'transaction_type',
						'order_created_at',
						'order_settled_at',
						'currency',
						'total_settlement_amount',
						'total_revenue',
						'subtotal_after_seller_discount',
						'subtotal_before_discount',
						'seller_discount',
						'refund_subtotal_after_seller_discount',
						'refund_subtotal_before_discount',
						'refund_seller_discount',
						'total_fees',
						'transaction_fee',
						'tiktok_commission_fee',
						'installment_interest_fee',
						'seller_shipping_fee',
						'actual_shipping_fee',
						'platform_shipping_discount',
						'customer_shipping_fee',
						'actual_return_shipping_fee',
						'refunded_customer_shipping_fee',
						'shipping_subsidy',
						'exchange_shipping_fee_customer',
						'replacement_shipping_fee_customer',
						'affiliate_commission',
						'affiliate_commission_before_pit',
						'affiliate_pit_withheld',
						'affiliate_partner_commission',
						'affiliate_ads_commission',
						'affiliate_ads_commission_before_pit',
						'affiliate_ads_pit_withheld',
						'affiliate_commission_deposit',
						'affiliate_commission_refund',
						'affiliate_partner_ads_commission',
						'sfp_service_fee',
						'cashback_service_fee',
						'live_special_service_fee',
						'voucher_xtra_service_fee',
						'eams_service_fee',
						'flash_sale_service_fee',
						'paylater_program_fee',
						'commerce_growth_fee',
						'infrastructure_fee',
						'campaign_resource_fee',
						'preorder_service_fee',
						'adjustment_amount',
						'related_order_id',
						'customer_payment',
						'customer_refund',
						'seller_cofunded_voucher_discount',
						'refund_seller_cofunded_voucher_discount',
						'platform_discount',
						'refund_platform_discount',
						'platform_cofunded_voucher_discount',
						'refund_platform_cofunded_voucher_discount',
						'seller_shipping_discount',
						'estimated_weight_g',
						'actual_weight_g',
						'shopping_center_items',
						'customer_payment_bank',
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
							'api_tiktok_income as MAINTB'
						)
						->tap(function ($q) use ($pl, $all, $mF) {
							$this->applySet['search'](
								$q,
								'api_tiktok_income',
								$pl,
								$all,
								$mF
							);
						})
						->select([
							...$all['api_tiktok_income']['รวมแล้ว']['select']
						])
						->groupBy(
							...$all['api_tiktok_income']['รวมแล้ว']['groupBy']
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
