<template>
	<div class="c-con">
		<!-- page -->
		<div class="title">
			<div class="หัวข้อ">Lazada</div>

			<div class="ชื่อบริษัท">
				<div class="text1">ภาษีรู้ไว้ได้เปรียบ</div>
				<div class="text2">(TAX)</div>
			</div>
		</div>

		<div class="head1">
			<div class="left">
				<button class="productsPaginate" :class="{ 'on': setting.tab === 'productsPaginate' }"
					@click="tb.productsPaginate.get()">รายละเอียดสินค้า</button>
				<button class="customerPaginate" :class="{ 'on': setting.tab === 'customerPaginate' }"
					@click="tb.customerPaginate.get()">รายละเอียดลูกค้า</button>
				<button class="financePaginate" :class="{ 'on': setting.tab === 'financePaginate' }"
					@click="tb.financePaginate.get()">รายงานรับเงิน</button>
				<button class="orderItemsPaginate" :class="{ 'on': setting.tab === 'orderItemsPaginate' }"
					@click="tb.order.get()">รายการคําสั่งซื้อ</button>
			</div>

			<div class="right">
				<!-- <button class="setting"                                                         @click="tb.productsPaginate.get()">setting</button> -->

				<button class="pdf" @click="modal.salesReport.status = true">รายงาน PDF</button>
				<button class="excel" @click="tb.main.excelDownload()">EXCEL</button>
			</div>
		</div>

		<template v-if="setting.tab === 'productsPaginate'">
			<div class="head2">
				<select class="รายการต่อหน้า" v-model="tb.productsPaginate.select.perPage"
					@change="() => { tb.productsPaginate.pagination.data.current_page = 1; tb.productsPaginate.get() }">
					<option value="5">5 รายการต่อหน้า</option>
					<option value="10">10 รายการต่อหน้า</option>
					<option value="50">50 รายการต่อหน้า</option>
					<option value="100">100 รายการต่อหน้า</option>
				</select>

				<div class="ค้นหา">
					<input class="" type="text" placeholder="ค้นหา item_id, SKU, ชื่อสินค้า, สถานะ..."
						v-model="tb.productsPaginate.select.search.value"
						@keyup.enter="() => { tb.productsPaginate.pagination.data.current_page = 1; tb.productsPaginate.get() }">

					<button
						@click="() => { tb.productsPaginate.pagination.data.current_page = 1; tb.productsPaginate.get() }">ค้นหา</button>
				</div>

				<button class="save" @click="tb.productsPaginate.recordAuthActivity()">บันทึกเข้าโปรแกรมบัญชี</button>
			</div>

			<div class="table1 productsPaginate">
				<div class="scroll">
					<table class="table">
						<thead>
							<tr :class="{ 'onDrag': tb.productsPaginate.tableResize?.statusDrag }">
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`item_id`, 100)">
									<div>
										<span>item_id</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `item_id`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`SKU`, 150)">
									<div>
										<span>SKU</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `SKU`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`ชื่อสินค้า`, 250)">
									<div>
										<span>ชื่อสินค้า</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `ชื่อสินค้า`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`ราคา`, 120)">
									<div>
										<span>ราคา</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `ราคา`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`จำนวน`, 100)">
									<div>
										<span>จำนวน</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `จำนวน`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`สถานะ`, 100)">
									<div>
										<span>สถานะ</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `สถานะ`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.productsPaginate.tableResize?.F_สไตล์_th(`รูป`, 80)">
									<div>
										<span>รูป</span>
										<div class="darg"
											@mousedown.stop="tb.productsPaginate.tableResize?.F_เริ่มลาก($event, `รูป`)"
											@click.stop></div>
									</div>
								</th>

								<th class="last"></th>
							</tr>
						</thead>

						<tbody>
							<tr v-for="item in productsPaginated" :key="item.item_id">
								<td>
									<div class="x-l">
										{{ item?.item_id }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.skus?.[0]?.SellerSku }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.attributes?.name }}
									</div>
								</td>
								<td>
									<div>
										{{ item.skus?.[0]?.price?.toLocaleString() }}
									</div>
								</td>
								<td>
									<div>
										{{ item.skus?.[0]?.quantity }}
									</div>
								</td>
								<td class="status">
									<div>
										<span class="text"
											:class="{ active: item.status === 'Active', inactive: item.status !== 'Active' }">
											{{ item.status }}
										</span>
									</div>
								</td>
								<td class="img">
									<div class="x-c">
										<img class="img" :src="item.images?.[0]" alt="" />
									</div>
								</td>

								<td class="last">
									<div>
										<span>&nbsp;</span>
									</div>
								</td>
							</tr>
						</tbody>
					</table>
				</div>
			</div>

			<div class="pagination-footer">
				<div class="info">
					แสดง
					{{ productsTotal === 0 ? 0 : ((tb.productsPaginate.pagination.data.current_page - 1) *
						tb.productsPaginate.pagination.data.per_page + 1) }}
					–
					{{ Math.min(tb.productsPaginate.pagination.data.current_page *
						tb.productsPaginate.pagination.data.per_page, productsTotal) }}
					จาก {{ productsTotal }} รายการ
				</div>

				<div class="paginate">
					<template v-for="(link, index) in productsLinks" :key="index">
						<button @click="goToProductPage(link.page)" :disabled="link.disabled" :class="{
							'active': link.active,
							'label': link.disabled && link.page === null,
							'url': !link.active && !link.disabled,
						}" v-html="link.label"></button>
					</template>
				</div>
			</div>
		</template>

		<template v-if="setting.tab === 'customerPaginate'">
			<div class="head2">
				<select class="รายการต่อหน้า" v-model="tb.productsPaginate.select.perPage"
					@change="tb.productsPaginate.get()">
					<option value="5">5 รายการต่อหน้า</option>
					<option value="10">10 รายการต่อหน้า</option>
					<option value="50">50 รายการต่อหน้า</option>
					<option value="100">100 รายการต่อหน้า</option>
				</select>

				<button class="เงื่อนไข" @click="modal.กรอง.show = true">
					กําหนดเงื่อนไข
				</button>

				<div class="ค้นหา">
					<input class="" type="text" placeholder="Search..."
						v-model="tb.productsPaginate.select.search.value" @keyup.enter="tb.productsPaginate.get()">

					<select v-model="tb.productsPaginate.select.search.field">
						<option value="">ทั้งหมด</option>

						<template v-for="(val, index) in tbr.tb1Paginate.searchLoop()" :key="val.FieldName + index">
							<option :value="val.FieldName">{{ val.ColText }}</option>
						</template>
					</select>

					<button @click="tb.productsPaginate.get()">ค้นหา</button>
				</div>

				<button class="save" @click="tb.customerPaginate.recordAuthActivity()">บันทึกเข้าโปรแกรมบัญชี</button>
			</div>

			<div class="table1">
				<div class="scroll">
					<table class="table">
						<thead>
							<tr :class="{ 'onDrag': tb.customerPaginate.tableResize?.statusDrag }">
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`order_id`, 80)">
									<div>
										<span>order_id</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `order_id`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`created_at`, 80)">
									<div>
										<span>created_at</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `created_at`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`first_name`, 80)">
									<div>
										<span>first_name</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `first_name`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`last_name`, 80)">
									<div>
										<span>last_name</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `last_name`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`phone`, 80)">
									<div>
										<span>phone</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `phone`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`address1`, 80)">
									<div>
										<span>address1</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `address1`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`address2`, 80)">
									<div>
										<span>address2</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `address2`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`city`, 80)">
									<div>
										<span>city</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `city`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`post_code`, 80)">
									<div>
										<span>post_code</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `post_code`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`country`, 80)">
									<div>
										<span>country</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `country`)"
											@click.stop></div>
									</div>
								</th>

								<th class="last"></th>
							</tr>
						</thead>

						<tbody>
							<tr v-for="item in tb.customerPaginate.data.productsData" :key="item.order_id">
								<td>
									<div>
										{{ item.order_id }}
									</div>
								</td>
								<td>
									<div>
										{{ item.created_at }}
									</div>
								</td>

								<td>
									<div class="x-l">
										{{ item.customer?.first_name }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.last_name }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.phone }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.address1 }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.address2 }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.city }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.post_code }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ item.customer?.country }}
									</div>
								</td>

								<td class="last">
									<div>
										<span>&nbsp;</span>
									</div>
								</td>
							</tr>
						</tbody>
					</table>
				</div>
			</div>
		</template>

		<template v-if="setting.tab === 'financePaginate'">
			<div class="head2">
				<select class="รายการต่อหน้า" v-model="tb.productsPaginate.select.perPage"
					@change="tb.productsPaginate.get()">
					<option value="5">5 รายการต่อหน้า</option>
					<option value="10">10 รายการต่อหน้า</option>
					<option value="50">50 รายการต่อหน้า</option>
					<option value="100">100 รายการต่อหน้า</option>
				</select>

				<button class="เงื่อนไข" @click="modal.กรอง.show = true">
					กําหนดเงื่อนไข
				</button>

				<div class="ค้นหา">
					<input class="" type="text" placeholder="Search..."
						v-model="tb.productsPaginate.select.search.value" @keyup.enter="tb.productsPaginate.get()">

					<select v-model="tb.productsPaginate.select.search.field">
						<option value="">ทั้งหมด</option>

						<template v-for="(val, index) in tbr.tb1Paginate.searchLoop()" :key="val.FieldName + index">
							<option :value="val.FieldName">{{ val.ColText }}</option>
						</template>
					</select>

					<button @click="tb.productsPaginate.get()">ค้นหา</button>
				</div>

				<button class="save" @click="tb.financePaginate.recordAuthActivity()">บันทึกเข้าโปรแกรมบัญชี</button>
			</div>

			<div class="financePaginate table1">
				<div class="scroll">
					<table class="table">
						<thead>
							<tr :class="{ 'onDrag': tb.customerPaginate.tableResize?.statusDrag }">
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`index`, 80)">
									<div>
										<span>index</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `index`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`เลขรายการ`, 80)">
									<div>
										<span>เลขรายการ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `เลขรายการ`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`วันที่`, 80)">
									<div>
										<span>วันที่</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `วันที่`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`รายรับสินค้า`, 80)">
									<div>
										<span>รายรับสินค้า</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `รายรับสินค้า`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`ค่าธรรมเนียม`, 80)">
									<div>
										<span>ค่าธรรมเนียม</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `ค่าธรรมเนียม`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`ยอดสุทธิ`, 80)">
									<div>
										<span>ยอดสุทธิ (Payout)</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `ยอดสุทธิ`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`ยอดคงเหลือ`, 80)">
									<div>
										<span>ยอดคงเหลือ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `ยอดคงเหลือ`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`สถานะ`, 80)">
									<div>
										<span>สถานะ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `สถานะ`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Action`, 80)">
									<div>
										<span>Action</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Action`)"
											@click.stop></div>
									</div>
								</th>

								<th class="last"></th>
							</tr>
						</thead>

						<tbody>
							<tr v-for="(item, index) in tb.financePaginate.data.productsData" :key="item.order_id">
								<td>
									<div>
										{{ index + 1 }}
									</div>
								</td>
								<td>
									<div>
										{{ item.statement_number }}
									</div>
								</td>

								<td>
									<div class="x-l">
										{{ formatDate(item.created_at) }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ formatMoney(item.item_revenue) }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ formatMoney(item.fees_total) }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ formatMoney(item.payout) }}
									</div>
								</td>
								<td>
									<div class="x-l">
										{{ formatMoney(item.closing_balance) }}
									</div>
								</td>
								<td>
									<div class="x-l">
										<span class="status"
											:class="{ success: item.paid === '1', fail: item.paid !== '1' }">
											{{ item.paid === '1' ? 'จ่ายแล้ว' : 'ยังไม่จ่าย' }}
										</span>
									</div>
								</td>
								<td class="action">
									<div class="x-c">
										<button class="pdf">pdf</button>
									</div>
								</td>

								<td class="last">
									<div>
										<span>&nbsp;</span>
									</div>
								</td>
							</tr>
						</tbody>
					</table>
				</div>
			</div>
		</template>

		<template v-if="setting.tab === 'orderItemsPaginate'">
			<div class="head2">
				<select class="รายการต่อหน้า" v-model="tb.order.select.perPage"
					@change="() => { tb.order.pagination.data.current_page = 1; tb.order.get() }">
					<option value="5">5 รายการต่อหน้า</option>
					<option value="10">10 รายการต่อหน้า</option>
					<option value="50">50 รายการต่อหน้า</option>
					<option value="100">100 รายการต่อหน้า</option>
				</select>

				<div class="ค้นหา">
					<input class="" type="text" placeholder="ค้นหา…" v-model="tb.order.select.search.value"
						@keyup.enter="orderRunSearch">

					<select v-model="tb.order.select.search.field">
						<option value="">ทุกคอลัมน์ (ตามหัวตาราง)</option>
						<option value="order">Order</option>
						<option value="price">ยอดรวม</option>
						<option value="items_count">จำนวนรายการ</option>
						<option value="shipping_fee">ค่าจัดส่ง</option>
						<option value="statuses">สถานะ</option>
						<option value="payment">ชำระเงิน</option>
						<option value="customer">ผู้รับ</option>
						<option value="created_at">สร้างเมื่อ</option>
						<option value="warehouse">คลัง</option>
					</select>

					<button @click="orderRunSearch">ค้นหา</button>
				</div>

				<button class="save" @click="tb.order.updateOrdersInDatabase()">บันทึกเข้าโปรแกรมบัญชี</button>

			<!-- Modal เลือกช่วงวันที่ sync -->
			<div v-if="syncModal.show" class="modal-overlay" @click.self="syncModal.show = false">
				<div class="modal-box">
					<div class="modal-header">
						<span>เลือกช่วงวันที่ที่ต้องการซิงค์</span>
						<button class="modal-close" @click="syncModal.show = false">✕</button>
					</div>
					<div class="modal-body">
						<div class="form-row">
							<label>วันที่เริ่มต้น</label>
							<input type="date" v-model="syncModal.dateFrom" />
						</div>
						<div class="form-row">
							<label>วันที่สิ้นสุด</label>
							<input type="date" v-model="syncModal.dateTo" />
						</div>
					</div>
					<div class="modal-footer">
						<button class="btn-cancel" @click="syncModal.show = false">ยกเลิก</button>
						<button class="btn-confirm" @click="syncModal.confirm()">ซิงค์</button>
					</div>
				</div>
			</div>
			</div>

			<div class="orderItemsPaginate table1">
				<div class="scroll">
					<table class="table">
						<thead>
							<tr :class="{ 'onDrag': tb.customerPaginate.tableResize?.statusDrag }">
								<th class="order-line-toggle">
									<div class="x-c">
										<span>&nbsp;</span>
									</div>
								</th>
								<th class="index">
									<div style="min-width: 44px;">
										<span>ลำดับ</span>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Order`, 100)">
									<div :class="tb.order.orderBy.cssClass('order')"
										@click="tb.order.orderBy.orderByThead($event, 'order')">
										<span>Order</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Order`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`OrderPrice`, 90)">
									<div :class="tb.order.orderBy.cssClass('price')"
										@click="tb.order.orderBy.orderByThead($event, 'price')">
										<span>ยอดรวม</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `OrderPrice`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`OrderItems`, 72)">
									<div :class="tb.order.orderBy.cssClass('items_count')"
										@click="tb.order.orderBy.orderByThead($event, 'items_count')">
										<span>จำนวนรายการ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `OrderItems`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`OrderShip`, 90)">
									<div :class="tb.order.orderBy.cssClass('shipping_fee')"
										@click="tb.order.orderBy.orderByThead($event, 'shipping_fee')">
										<span>ค่าจัดส่ง</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `OrderShip`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Status`, 100)">
									<div :class="tb.order.orderBy.cssClass('statuses')"
										@click="tb.order.orderBy.orderByThead($event, 'statuses')">
										<span>สถานะ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Status`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Payment`, 120)">
									<div :class="tb.order.orderBy.cssClass('payment')"
										@click="tb.order.orderBy.orderByThead($event, 'payment')">
										<span>ชำระเงิน</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Payment`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Customer`, 120)">
									<div :class="tb.order.orderBy.cssClass('customer')"
										@click="tb.order.orderBy.orderByThead($event, 'customer')">
										<span>ผู้รับ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Customer`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Date`, 110)">
									<div :class="tb.order.orderBy.cssClass('created_at')"
										@click="tb.order.orderBy.orderByThead($event, 'created_at')">
										<span>สร้างเมื่อ</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Date`)"
											@click.stop></div>
									</div>
								</th>
								<th :style="tb.customerPaginate.tableResize?.F_สไตล์_th(`Warehouse`, 100)">
									<div :class="tb.order.orderBy.cssClass('warehouse')"
										@click="tb.order.orderBy.orderByThead($event, 'warehouse')">
										<span>คลัง</span>
										<div class="darg"
											@mousedown.stop="tb.customerPaginate.tableResize?.F_เริ่มลาก($event, `Warehouse`)"
											@click.stop></div>
									</div>
								</th>

								<th class="last"></th>
							</tr>
						</thead>

						<tbody>
							<template v-for="(item, index) in tb.order.data.productsData"
								:key="`${item.order_id}-${index}`">
								<tr class="order-doc-row">
									<td class="order-line-toggle">
										<div class="x-c">
											<button type="button" class="toggle-line-items"
												:disabled="item.order_id == null || item.order_id === ''"
												@click="toggleOrderLineItems(item)">
												{{ orderLineItemsExpanded[orderLineItemKey(item)] ? 'ซ่อน' : 'แสดง' }}
											</button>
										</div>
									</td>
									<td class="index">
										<div class="x-c">
											{{ (tb.order.pagination.data.current_page - 1) *
												(Number(tb.order.select.perPage) || tb.order.pagination.data.per_page || 10)
												+ index + 1 }}
										</div>
									</td>
									<td>
										<div class="x-l">
											#{{ item.order_id ?? item.order_number }}
										</div>
									</td>
									<td>
										<div class="x-r">
											฿{{ Number(item.price ?? 0).toLocaleString() }}
										</div>
									</td>
									<td>
										<div class="x-r">
											{{ item.items_count ?? '-' }}
										</div>
									</td>
									<td>
										<div class="x-r">
											฿{{ Number(item.shipping_fee ?? 0).toLocaleString() }}
										</div>
									</td>
									<td>
										<div class="x-l">
											<div class="status"
												:class="Array.isArray(item.statuses) && item.statuses[0] ? String(item.statuses[0]) : ''">
												{{ Array.isArray(item.statuses) ? item.statuses.join(', ') :
													(item.statuses ?? '-') }}
											</div>
										</div>
									</td>
									<td>
										<div class="x-l">
											{{ item.payment_method ?? '-' }}
										</div>
									</td>
									<td>
										<div class="x-l">
											{{ item.address_shipping?.first_name || item.customer_first_name || '-' }}
										</div>
									</td>
									<td>
										<div class="x-l">
											{{ formatDate(item.created_at) }}
										</div>
									</td>
									<td>
										<div class="x-l">
											{{ item.warehouse_code ?? '-' }}
										</div>
									</td>

									<td class="last">
										<div>
											<span>&nbsp;</span>
										</div>
									</td>
								</tr>
								<tr v-show="orderLineItemsExpanded[orderLineItemKey(item)]"
									class="order-line-items-detail">
									<td colspan="12">
										<div class="order-line-items-panel"
											v-if="orderLineItemsLoading[orderLineItemKey(item)]">
											กำลังโหลดรายการจาก /order/items/get…
										</div>
										<div class="order-line-items-panel"
											v-else-if="(orderLineItemsByOrder[orderLineItemKey(item)] ?? []).length === 0">
											ไม่มีรายการสินค้า
										</div>
										<div class="order-line-items-panel" v-else>
											<table class="table inner-line-items">
												<thead>
													<tr>
														<th>SKU</th>
														<th>สินค้า</th>
														<th class="x-r">จำนวน</th>
														<th class="x-r">ราคา</th>
														<th>สถานะ</th>
													</tr>
												</thead>
												<tbody>
													<tr v-for="(line, li) in orderLineItemsByOrder[orderLineItemKey(item)]"
														:key="`${orderLineItemKey(item)}-${li}`">
														<td>
															{{ line.sku ?? line.shop_sku ?? line.sku_id ?? '-' }}
														</td>
														<td>
															{{ line.name ?? '-' }}
														</td>
														<td class="x-r">
															{{ line.quantity ?? '-' }}
														</td>
														<td class="x-r">
															฿{{ Number(line.paid_price ?? line.item_price ??
																0).toLocaleString() }}
														</td>
														<td>
															{{ line.status ?? '-' }}
														</td>
													</tr>
												</tbody>
											</table>
										</div>
									</td>
								</tr>
							</template>
						</tbody>
					</table>
				</div>
			</div>

			<div class="pagination-footer">
				<div class="info">
					แสดง
					{{ orderTotal === 0 ? 0 : ((tb.order.pagination.data.current_page - 1) *
						tb.order.pagination.data.per_page + 1)
					}}
					–
					{{ Math.min(tb.order.pagination.data.current_page * tb.order.pagination.data.per_page, orderTotal)
					}}
					จาก {{ orderTotal }} รายการ
				</div>

				<div class="paginate">
					<template v-for="(link, index) in orderLinks" :key="'o' + index">
						<button @click="goToOrderPage(link.page)" :disabled="link.disabled" :class="{
							'active': link.active,
							'label': link.disabled && link.page === null,
							'url': !link.active && !link.disabled,
						}" v-html="link.label"></button>
					</template>
				</div>
			</div>
		</template>
		<!-- page -->

		<!-- modal -->
		<div class="m-รายงานขาย" v-show="modal.salesReport.status === true">
			<div class="area" v-drag>
				<div class="title drag-mark">ค้นหา</div>

				<div class="main-body" v-if="modal.salesReport.sub.pdf.status !== true">
					<div class="กรอกข้อมูล">

					</div>

					<div class="footer">
						<div class="button">
							<button class="pdf" @click="modal.salesReport.pdfCalculate()">PDF</button>
							<button class="ปิด" @click="modal.salesReport.status = false">ปิด</button>
						</div>
					</div>
				</div>

				<div class="pdf-body" v-if="modal.salesReport.sub.pdf.status === true">
					<div class="boxs">
						<div class="loading" v-if="modal.salesReport.sub.pdf.loadData === true">
							<svg class="spinner" viewBox="0 0 50 50">
								<circle class="path" cx="25" cy="25" r="20" fill="none" stroke-width="5" />
							</svg>
						</div>

						<div class="box" v-for="(val, key) in modal.salesReport.sub.pdf.arrayFiles"
							:key="val.filename + key">
							<div class="left">
								<div class="name">{{ val.filename }}</div>

								<div class="countdown">
									<template v-if="modal.salesReport.sub.pdf.pdfController?.isActive()">- เหลือเวลา: {{
										modal.salesReport.sub.pdf.pdfController?.getFormattedCountdown() }}</template>
								</div>
							</div>

							<div class="right">
								<button class="preview"
									@click="modal.salesReport.sub.pdf.previewSub(val.cacheKey)">preview</button>
								<button class="download">download</button>
							</div>
						</div>
					</div>

					<div class="footer">
						<div class="button">
							<button class="cancel" @click="modal.salesReport.sub.pdf.cancel()">ยกเลิก</button>
							<button class="close" @click="modal.salesReport.sub.pdf.close()">ปิด</button>
						</div>
					</div>
				</div>
			</div>
		</div>
		<!-- modal -->
	</div>
</template>

<script setup lang="ts">
// import
import axios from 'axios'
import cloneDeep from 'lodash/cloneDeep'
import { usePage, router } from '@inertiajs/vue3'
import { watch, ref, reactive, onMounted, defineAsyncComponent, computed, ComputedRef, WritableComputedRef, onBeforeUnmount, toRef, Ref, markRaw } from 'vue'
import { TableResize, DragModal, PdfCountdownController } from '@@/lib/mylib'
import Swal from 'sweetalert2';
import { handleAxiosError } from '@@/utils/handleAxiosError';

// type
import type {
	_TbType,
	_Tb,
	_TbrType,
	_Tbr
} from '@@/types/tb1-paginate'

import type {
	Expand,
	ExpandKeys,
	Override,
	OverrideDeep
} from '@@/types/helper'
// type

// stores
import { _appLayout } from '@@/stores/user2'
const appLayout = _appLayout()
// stores

// component
let C_Input = defineAsyncComponent(() => import('@@/components/global/input.vue'))
let C_Date = defineAsyncComponent(() => import('@@/components/global/input-date.vue'))
// component
// import

// ตัวแปร
type OrderItem = {
	[key: string]: any
}
type Order = {
	order_id: number
	items: OrderItem[]
}
type ApiResponse = {
	total_orders: number
	total_items: number
	data: Order[]
}

interface Setting {
	pagePath: string,
	tab: string,
}

const LAZADA_TAB_QUERY_KEY = 'tab'
const LAZADA_TABS = [
	'productsPaginate',
	'customerPaginate',
	'financePaginate',
	'orderItemsPaginate',
] as const
type LazadaTab = (typeof LAZADA_TABS)[number]

function isLazadaTab(v: string): v is LazadaTab {
	return (LAZADA_TABS as readonly string[]).includes(v)
}

function readLazadaTabFromUrl(): LazadaTab | null {
	if (typeof window === 'undefined') {
		return null
	}
	const params = new URLSearchParams(window.location.search)
	const t = params.get(LAZADA_TAB_QUERY_KEY)
	if (t && isLazadaTab(t)) {
		return t
	}
	return null
}

function lazadaInitialTab(): LazadaTab {
	return readLazadaTabFromUrl() ?? 'productsPaginate'
}

function syncLazadaTabToUrl(tab: string) {
	if (typeof window === 'undefined') {
		return
	}
	if (!isLazadaTab(tab)) {
		return
	}
	const url = new URL(window.location.href)
	url.searchParams.set(LAZADA_TAB_QUERY_KEY, tab)
	window.history.replaceState(window.history.state, '', url.toString())
}

let setting = ref<Setting>({
	pagePath: '/api/lazada',
	tab: lazadaInitialTab(),
})

type TbType = {
	tb1Paginate: Expand<_TbType>
}
interface Tb {
	main: {
		excelDownload: () => Promise<void> | void
	},
	productsPaginate: (
		Expand<Override<
			ExpandKeys<
				_Tb,

				'frist'
				|
				'tableResize'
				|

				'tableDataType'
				|
				'pagination'
				|
				'orderBy'
				|
				'getSystr'
				|
				'get'
			>,
			{
				data: (
					_Tb['data']
					&
					{
						statusList: string[],
						remarkStatusList: string[],
						productsData: {
							[platform: string]: any,
						}
					}
				);
				select: (
					_Tb['select']
					&
					{}
				);
				checkbox: {
					tables: {
						policy_sys_bills: boolean;
						agent_sys_bills: boolean;
					},
					platform: {
						all: {
							[platform: string]: {
								field: string,
								label: string,
								status: boolean,

								brands: {
									[string: string]: boolean
								},
								order_status: {
									[string: string]: boolean
								},
								htxf: {
									chevron: boolean
								},
							},
						},

						brands: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							},
						},
						order_status: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							}
						}
					},
					statusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
					remarkStatusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
				}

				recordAuthActivity: () => Promise<void>,

				getInCustomerReport: (
					(
						options?: {
							urlpage?: string | null,
							groupMounted?: boolean
						}
					)
						=> Promise<void>
				),
			}
		>>
	),
	customerPaginate: (
		Expand<Override<
			ExpandKeys<
				_Tb,

				'frist'
				|
				'tableResize'
				|

				'tableDataType'
				|
				'pagination'
				|
				'orderBy'
				|
				'getSystr'
				|
				'get'
			>,
			{
				data: (
					_Tb['data']
					&
					{
						statusList: string[],
						remarkStatusList: string[],
						productsData: {
							[platform: string]: any,
						}
					}
				);
				select: (
					_Tb['select']
					&
					{}
				);
				checkbox: {
					tables: {
						policy_sys_bills: boolean;
						agent_sys_bills: boolean;
					},
					platform: {
						all: {
							[platform: string]: {
								field: string,
								label: string,
								status: boolean,

								brands: {
									[string: string]: boolean
								},
								order_status: {
									[string: string]: boolean
								},
								htxf: {
									chevron: boolean
								},
							},
						},

						brands: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							},
						},
						order_status: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							}
						}
					},
					statusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
					remarkStatusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
				}

				recordAuthActivity: () => Promise<void>,

				getInCustomerReport: (
					(
						options?: {
							urlpage?: string | null,
							groupMounted?: boolean
						}
					)
						=> Promise<void>
				),
			}
		>>
	),
	financePaginate: (
		Expand<Override<
			ExpandKeys<
				_Tb,

				'frist'
				|
				'tableResize'
				|

				'tableDataType'
				|
				'pagination'
				|
				'orderBy'
				|
				'getSystr'
				|
				'get'
			>,
			{
				data: (
					_Tb['data']
					&
					{
						statusList: string[],
						remarkStatusList: string[],
						productsData: {
							[platform: string]: any,
						}
					}
				);
				select: (
					_Tb['select']
					&
					{}
				);
				checkbox: {
					tables: {
						policy_sys_bills: boolean;
						agent_sys_bills: boolean;
					},
					platform: {
						all: {
							[platform: string]: {
								field: string,
								label: string,
								status: boolean,

								brands: {
									[string: string]: boolean
								},
								order_status: {
									[string: string]: boolean
								},
								htxf: {
									chevron: boolean
								},
							},
						},

						brands: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							},
						},
						order_status: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							}
						}
					},
					statusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
					remarkStatusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
				}

				recordAuthActivity: () => Promise<void>,

				getInCustomerReport: (
					(
						options?: {
							urlpage?: string | null,
							groupMounted?: boolean
						}
					)
						=> Promise<void>
				),
			}
		>>
	),
	order: (
		Expand<Override<
			ExpandKeys<
				_Tb,

				'frist'
				|
				'tableResize'
				|

				'tableDataType'
				|
				'pagination'
				|
				'orderBy'
				|
				'getSystr'
				|
				'get'
			>,
			{
				data: (
					_Tb['data']
					&
					{
						statusList: string[],
						remarkStatusList: string[],
						productsData: {
							[platform: string]: any,
						}
					}
				);
				select: (
					_Tb['select']
					&
					{}
				);
				checkbox: {
					tables: {
						policy_sys_bills: boolean;
						agent_sys_bills: boolean;
					},
					platform: {
						all: {
							[platform: string]: {
								field: string,
								label: string,
								status: boolean,

								brands: {
									[string: string]: boolean
								},
								order_status: {
									[string: string]: boolean
								},
								htxf: {
									chevron: boolean
								},
							},
						},

						brands: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							},
						},
						order_status: {
							เลือกทั้งหมด: {
								F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
								F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
							}
						}
					},
					statusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
					remarkStatusList: {
						data: {
							[key: string]: boolean
						},
						toggleAll: () => void;
					},
				}

				updateOrdersInDatabase: () => Promise<void>,

				getInCustomerReport: (
					(
						options?: {
							urlpage?: string | null,
							groupMounted?: boolean
						}
					)
						=> Promise<void>
				),
			}
		>>
	),
}
let tb = ref<Tb>({
	main: {
		async excelDownload() {
			appLayout.loading.start()

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/report/excel/download`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: setting.value.tab
							})
						)

						return formData
					})(),
					{
						responseType: 'blob'
					}
				)

				const httpData = res.data
				const httpStatus = res.status
				const httpHeaders = res.headers

				const disposition = httpHeaders['content-disposition'];
				let filename = 'download.xlsx';

				if (disposition) {
					let utf8filename = disposition.match(/filename\*\=utf-8''(.+)/i);

					if (utf8filename && utf8filename.length > 1) {
						filename = decodeURIComponent(utf8filename[1]);
					}
					else {
						let normalName = disposition.match(/filename="?([^"]+)"?/);

						if (normalName && normalName.length > 1) {
							filename = normalName[1];
						}
					}
				}

				const link = document.createElement('a');
				link.href = URL.createObjectURL(httpData);
				link.download = filename;
				link.click();
				URL.revokeObjectURL(link.href);
			}
			finally {
				appLayout.loading.end()
			}
		},
	},
	productsPaginate: {
		frist: true,
		tableResize: new TableResize(),

		tableDataType: {
			type: 'หน้าหลัก',
			formId: '',
		},
		data: {
			productsData: {},

			original: [],
			aggregates: {},
			systr: {
				format: {
					Title: '',
					HTMLThead: [],
					HtmlTdLast: [],
					fromTo: {
						fields: {}
					}
				},
				find: [],
				report: {},
				form: [],
			},

			statusList: [],
			remarkStatusList: [],
		},
		select: {
			search: {
				value: '',
				field: '',
			},
			fromTo: {
				type: '',
				select: computed(() => {
					let type = tb.value.productsPaginate.tableDataType.type
					let result: TbType['tb1Paginate']['select']['fromTo']['select'] = {}

					console.log(type)

					if (type === 'หน้าหลัก') {
						let format = tb.value.productsPaginate.data.systr.format
						let fromTo = format.fromTo
						let fields = fromTo.fields

						if (!fields) return {}

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}
					else {
						let type = tb.value.productsPaginate.tableDataType.type
						let formId = tb.value.productsPaginate.tableDataType.formId

						let reports = tb.value.productsPaginate.data.systr.report[type]
						if (!Array.isArray(reports)) {
							console.log(reports, tb.value.productsPaginate.data.systr.report)
							return {}
						}

						let report = reports.find(r => r.id === formId)

						if (!report?.fromTo?.fields) {
							console.log(2)
							return {}
						}

						let fields = report.fromTo.fields

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}

					console.log(result)

					return result
				})
			},
			perPage: 5,
		},
		checkbox: {
			tables: {
				policy_sys_bills: true,
				agent_sys_bills: true,
			},
			platform: {
				all: {},

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, val] of Object.entries(brands)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['brands'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, status] of Object.entries(brands)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked;
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, val] of Object.entries(order_status)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['order_status'][key] = ค่าทีกด
							}


						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, status] of Object.entries(order_status)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
			},
			statusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.statusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				},
			},
			remarkStatusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.remarkStatusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				}
			},
		},
		orderBy: {
			field: '',
			sort: '',

			orderByThead(event, newField) {
				const selection = window.getSelection();

				if (
					selection &&
					selection.toString() &&
					selection.toString().trim().length > 0 ||
					event.detail > 1
				) {
					// ข้อความถูก select

					return;
				}

				if (tb.value.productsPaginate.orderBy.field == newField) {
					if (tb.value.productsPaginate.orderBy.sort === 'ASC') {
						tb.value.productsPaginate.orderBy.sort = 'DESC';
					}
					else {
						tb.value.productsPaginate.orderBy.sort = 'ASC';
					}
				}
				else {
					tb.value.productsPaginate.orderBy.field = newField
					tb.value.productsPaginate.orderBy.sort = 'ASC'
				}

				tb.value.productsPaginate.get()
			},
			cssClass(field) {
				let allClass = ['filter']

				if (tb.value.productsPaginate.orderBy.field == field) {
					allClass.push('ปกติ')

					if (tb.value.productsPaginate.orderBy.sort == 'ASC') {
						allClass.push('ASC')
					}
					else {
						allClass.push('DESC')
					}
				}
				else {
					allClass.push('ปกติ')
				}

				return allClass
			},
		},
		pagination: {
			data: {
				current_page: 1,
				per_page: 0,
				last_page: 0,
				links: [],
			},
		},

		async get(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			// url
			let url = `${setting.value.pagePath}/get`

			if (tb.value.productsPaginate.frist === true) {
				let params = new URLSearchParams(window.location.search);
				let tb1Raw = params.get('tb1') || null;

				if (
					tb1Raw
					&&
					typeof tb1Raw === 'string'
					&&
					tb1Raw.length > 2
				) {
					let tb1: any = null;
					let isJson = false;

					try {
						const parsed = JSON.parse(tb1Raw);

						if (
							parsed
							&&
							typeof parsed === 'object'
						) {
							tb1 = parsed;
							isJson = true;
						}
					}
					catch (e) {
						console.warn('❌ tb1Raw is not valid JSON:', e);
					}

					if (
						isJson === true
						&&
						tb1
						&&
						typeof tb1 === 'object'
					) {
						// type
						if (
							Object.hasOwn(tb1, 'type')
							&&
							typeof tb1.type === 'string'
							&&
							tb1.type.length > 0
						) {
							tb.value.productsPaginate.tableDataType.type = tb1.type;
						}
						// type

						// form
						if (
							Object.hasOwn(tb1, 'form')
							&&
							(
								(
									typeof tb1.form === 'string'
									&&
									tb1.form.length > 0
								)
								||
								(
									Number.isInteger(Number(tb1.form))
								)
							)
						) {
							tb.value.productsPaginate.tableDataType.formId = tb1.form;
						}
						// form

						// select
						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'value')
							&&
							typeof tb1.select.search.value === 'string'
							&&
							tb1.select.search.value.length > 0
						) {
							tb.value.productsPaginate.select.search.value = tb1.select.search.value;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'field')
							&&
							typeof tb1.select.search.field === 'string'
							&&
							tb1.select.search.field.length > 0
						) {
							tb.value.productsPaginate.select.search.field = tb1.select.search.field;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'perPage')
							&&
							!isNaN(Number(tb1.select.perPage))
						) {
							tb.value.productsPaginate.select.perPage = Number(tb1.select.perPage);
						}
						// select

						// checkbox
						if (
							Object.hasOwn(tb1, 'checkbox')
							&&
							Object.hasOwn(tb1.checkbox, 'tables')
							&&
							typeof tb1.checkbox.tables === "object"
							&&
							!Array.isArray(tb1.checkbox.tables)
						) {
							tb.value.productsPaginate.checkbox = tb1.checkbox;
						}
						else {
							tb.value.productsPaginate.checkbox.tables = {
								policy_sys_bills: true,
								agent_sys_bills: true,
							};
						}
						// checkbox

						// orderBy
						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'field')
							&&
							typeof tb1.orderBy.field === 'string'
							&&
							tb1.orderBy.field.length > 0
						) {
							tb.value.productsPaginate.orderBy.field = tb1.orderBy.field;
						}

						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'sort')
							&&
							typeof tb1.orderBy.sort === 'string'
							&&
							['asc', 'desc'].includes(tb1.orderBy.sort.toLowerCase())
						) {
							tb.value.productsPaginate.orderBy.sort = tb1.orderBy.sort.toLowerCase();
						}
						// orderBy

						// pagination
						if (
							Object.hasOwn(tb1, 'pagination')
							&&
							typeof tb1.pagination === 'string'
							&&
							tb1.pagination.length > 5
						) {
							url = tb1.pagination;
						}
						// pagination
					}
				}

				tb.value.productsPaginate.frist = false
			}

			if (urlpage != null) {
				url = urlpage
			}
			// url

			try {
				let res = await axios.post(
					url,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'productsPaginate',
								page: tb.value.productsPaginate.pagination.data.current_page || 1,
								perPage: Number(tb.value.productsPaginate.select.perPage) || 10,
								search: tb.value.productsPaginate.select.search.value.trim(),
							})
						)

						return formData
					})(),
				)

				const httpData = res.data

				console.log(httpData)

				tb.value.productsPaginate.data.productsData = httpData.data ?? []
				tb.value.productsPaginate.pagination.data.current_page = httpData.current_page ?? 1
				tb.value.productsPaginate.pagination.data.per_page = httpData.per_page ?? 10
				tb.value.productsPaginate.pagination.data.last_page = httpData.last_page ?? 1

				productsTotal.value = httpData.total ?? 0

				setting.value.tab = 'productsPaginate'
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		async getInCustomerReport(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/get`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'getInCustomerReport',
							})
						)

						return formData
					})(),
				)

				const httpData = res.data

				{
					type mytype = Tb['productsPaginate']['data']['statusList']
					let data: mytype = httpData.statusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.statusList = initial
				} // statusList

				{
					type mytype = Tb['productsPaginate']['data']['remarkStatusList']
					let data: mytype = httpData.remarkStatusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.remarkStatusList = initial
				} // remarkStatusList
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		getSystr: {
			async report(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'report',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['report']
						let data: mytype = httpData.reportGrouped ?? {}
						let initial: mytype = {}

						{
							if (
								typeof data === 'object'
								&&
								data !== null
								&&
								!Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('reportGrouped');
							}
						} // data

						tb.value.productsPaginate.data.systr.report = initial
					} // reportGrouped
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			},
			async form(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'form',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['form']
						let data: mytype = httpData.formList ?? []
						let initial: mytype = []

						{
							if (
								Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('formList');
							}
						} // data

						tb.value.productsPaginate.data.systr.form = initial

					} // formList
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			}
		},
		async recordAuthActivity() {
			await Swal.fire({
				icon: 'info',
				title: 'บันทึกเข้าโปรแกรมบัญชี',
				text: 'ยังไม่รองรับในแท็บรายละเอียดสินค้า',
			})
		},
	},
	customerPaginate: {
		frist: true,
		tableResize: new TableResize(),

		tableDataType: {
			type: 'หน้าหลัก',
			formId: '',
		},
		data: {
			productsData: {},

			original: [],
			aggregates: {},
			systr: {
				format: {
					Title: '',
					HTMLThead: [],
					HtmlTdLast: [],
					fromTo: {
						fields: {}
					}
				},
				find: [],
				report: {},
				form: [],
			},

			statusList: [],
			remarkStatusList: [],
		},
		select: {
			search: {
				value: '',
				field: '',
			},
			fromTo: {
				type: '',
				select: computed(() => {
					let type = tb.value.productsPaginate.tableDataType.type
					let result: TbType['tb1Paginate']['select']['fromTo']['select'] = {}

					console.log(type)

					if (type === 'หน้าหลัก') {
						let format = tb.value.productsPaginate.data.systr.format
						let fromTo = format.fromTo
						let fields = fromTo.fields

						if (!fields) return {}

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}
					else {
						let type = tb.value.productsPaginate.tableDataType.type
						let formId = tb.value.productsPaginate.tableDataType.formId

						let reports = tb.value.productsPaginate.data.systr.report[type]
						if (!Array.isArray(reports)) {
							console.log(reports, tb.value.productsPaginate.data.systr.report)
							return {}
						}

						let report = reports.find(r => r.id === formId)

						if (!report?.fromTo?.fields) {
							console.log(2)
							return {}
						}

						let fields = report.fromTo.fields

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}

					console.log(result)

					return result
				})
			},
			perPage: 5,
		},
		checkbox: {
			tables: {
				policy_sys_bills: true,
				agent_sys_bills: true,
			},
			platform: {
				all: {},

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, val] of Object.entries(brands)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['brands'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, status] of Object.entries(brands)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked;
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, val] of Object.entries(order_status)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['order_status'][key] = ค่าทีกด
							}


						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, status] of Object.entries(order_status)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
			},
			statusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.statusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				},
			},
			remarkStatusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.remarkStatusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				}
			},
		},
		orderBy: {
			field: '',
			sort: '',

			orderByThead(event, newField) {
				const selection = window.getSelection();

				if (
					selection &&
					selection.toString() &&
					selection.toString().trim().length > 0 ||
					event.detail > 1
				) {
					// ข้อความถูก select

					return;
				}

				if (tb.value.productsPaginate.orderBy.field == newField) {
					if (tb.value.productsPaginate.orderBy.sort === 'ASC') {
						tb.value.productsPaginate.orderBy.sort = 'DESC';
					}
					else {
						tb.value.productsPaginate.orderBy.sort = 'ASC';
					}
				}
				else {
					tb.value.productsPaginate.orderBy.field = newField
					tb.value.productsPaginate.orderBy.sort = 'ASC'
				}

				tb.value.productsPaginate.get()
			},
			cssClass(field) {
				let allClass = ['filter']

				if (tb.value.productsPaginate.orderBy.field == field) {
					allClass.push('ปกติ')

					if (tb.value.productsPaginate.orderBy.sort == 'ASC') {
						allClass.push('ASC')
					}
					else {
						allClass.push('DESC')
					}
				}
				else {
					allClass.push('ปกติ')
				}

				return allClass
			},
		},
		pagination: {
			data: {
				current_page: 1,
				per_page: 0,
				last_page: 0,
				links: [],
			},
		},

		async get(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			// url
			let url = `${setting.value.pagePath}/get`

			if (tb.value.productsPaginate.frist === true) {
				let params = new URLSearchParams(window.location.search);
				let tb1Raw = params.get('tb1') || null;

				if (
					tb1Raw
					&&
					typeof tb1Raw === 'string'
					&&
					tb1Raw.length > 2
				) {
					let tb1: any = null;
					let isJson = false;

					try {
						const parsed = JSON.parse(tb1Raw);

						if (
							parsed
							&&
							typeof parsed === 'object'
						) {
							tb1 = parsed;
							isJson = true;
						}
					}
					catch (e) {
						console.warn('❌ tb1Raw is not valid JSON:', e);
					}

					if (
						isJson === true
						&&
						tb1
						&&
						typeof tb1 === 'object'
					) {
						// type
						if (
							Object.hasOwn(tb1, 'type')
							&&
							typeof tb1.type === 'string'
							&&
							tb1.type.length > 0
						) {
							tb.value.productsPaginate.tableDataType.type = tb1.type;
						}
						// type

						// form
						if (
							Object.hasOwn(tb1, 'form')
							&&
							(
								(
									typeof tb1.form === 'string'
									&&
									tb1.form.length > 0
								)
								||
								(
									Number.isInteger(Number(tb1.form))
								)
							)
						) {
							tb.value.productsPaginate.tableDataType.formId = tb1.form;
						}
						// form

						// select
						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'value')
							&&
							typeof tb1.select.search.value === 'string'
							&&
							tb1.select.search.value.length > 0
						) {
							tb.value.productsPaginate.select.search.value = tb1.select.search.value;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'field')
							&&
							typeof tb1.select.search.field === 'string'
							&&
							tb1.select.search.field.length > 0
						) {
							tb.value.productsPaginate.select.search.field = tb1.select.search.field;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'perPage')
							&&
							!isNaN(Number(tb1.select.perPage))
						) {
							tb.value.productsPaginate.select.perPage = Number(tb1.select.perPage);
						}
						// select

						// checkbox
						if (
							Object.hasOwn(tb1, 'checkbox')
							&&
							Object.hasOwn(tb1.checkbox, 'tables')
							&&
							typeof tb1.checkbox.tables === "object"
							&&
							!Array.isArray(tb1.checkbox.tables)
						) {
							tb.value.productsPaginate.checkbox = tb1.checkbox;
						}
						else {
							tb.value.productsPaginate.checkbox.tables = {
								policy_sys_bills: true,
								agent_sys_bills: true,
							};
						}
						// checkbox

						// orderBy
						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'field')
							&&
							typeof tb1.orderBy.field === 'string'
							&&
							tb1.orderBy.field.length > 0
						) {
							tb.value.productsPaginate.orderBy.field = tb1.orderBy.field;
						}

						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'sort')
							&&
							typeof tb1.orderBy.sort === 'string'
							&&
							['asc', 'desc'].includes(tb1.orderBy.sort.toLowerCase())
						) {
							tb.value.productsPaginate.orderBy.sort = tb1.orderBy.sort.toLowerCase();
						}
						// orderBy

						// pagination
						if (
							Object.hasOwn(tb1, 'pagination')
							&&
							typeof tb1.pagination === 'string'
							&&
							tb1.pagination.length > 5
						) {
							url = tb1.pagination;
						}
						// pagination
					}
				}

				tb.value.productsPaginate.frist = false
			}

			if (urlpage != null) {
				url = urlpage
			}
			// url

			try {
				let res = await axios.post(
					url,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'customerPaginate',
							})
						)

						return formData
					})(),
				)

				const httpData: ApiResponse = res.data

				console.log(httpData)

				tb.value.customerPaginate.data.productsData = httpData.data

				setting.value.tab = 'customerPaginate'
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		async getInCustomerReport(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/get`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'getInCustomerReport',
							})
						)

						return formData
					})(),
				)

				const httpData = res.data

				{
					type mytype = Tb['productsPaginate']['data']['statusList']
					let data: mytype = httpData.statusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.statusList = initial
				} // statusList

				{
					type mytype = Tb['productsPaginate']['data']['remarkStatusList']
					let data: mytype = httpData.remarkStatusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.remarkStatusList = initial
				} // remarkStatusList
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		getSystr: {
			async report(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'report',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['report']
						let data: mytype = httpData.reportGrouped ?? {}
						let initial: mytype = {}

						{
							if (
								typeof data === 'object'
								&&
								data !== null
								&&
								!Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('reportGrouped');
							}
						} // data

						tb.value.productsPaginate.data.systr.report = initial
					} // reportGrouped
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			},
			async form(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'form',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['form']
						let data: mytype = httpData.formList ?? []
						let initial: mytype = []

						{
							if (
								Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('formList');
							}
						} // data

						tb.value.productsPaginate.data.systr.form = initial

					} // formList
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			}
		},
		async recordAuthActivity() {
			await Swal.fire({
				icon: 'info',
				title: 'บันทึกเข้าโปรแกรมบัญชี',
				text: 'ยังไม่รองรับในแท็บรายละเอียดลูกค้า',
			})
		},
	},
	financePaginate: {
		frist: true,
		tableResize: new TableResize(),

		tableDataType: {
			type: 'หน้าหลัก',
			formId: '',
		},
		data: {
			productsData: {},

			original: [],
			aggregates: {},
			systr: {
				format: {
					Title: '',
					HTMLThead: [],
					HtmlTdLast: [],
					fromTo: {
						fields: {}
					}
				},
				find: [],
				report: {},
				form: [],
			},

			statusList: [],
			remarkStatusList: [],
		},
		select: {
			search: {
				value: '',
				field: '',
			},
			fromTo: {
				type: '',
				select: computed(() => {
					let type = tb.value.productsPaginate.tableDataType.type
					let result: TbType['tb1Paginate']['select']['fromTo']['select'] = {}

					console.log(type)

					if (type === 'หน้าหลัก') {
						let format = tb.value.productsPaginate.data.systr.format
						let fromTo = format.fromTo
						let fields = fromTo.fields

						if (!fields) return {}

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}
					else {
						let type = tb.value.productsPaginate.tableDataType.type
						let formId = tb.value.productsPaginate.tableDataType.formId

						let reports = tb.value.productsPaginate.data.systr.report[type]
						if (!Array.isArray(reports)) {
							console.log(reports, tb.value.productsPaginate.data.systr.report)
							return {}
						}

						let report = reports.find(r => r.id === formId)

						if (!report?.fromTo?.fields) {
							console.log(2)
							return {}
						}

						let fields = report.fromTo.fields

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}

					console.log(result)

					return result
				})
			},
			perPage: 5,
		},
		checkbox: {
			tables: {
				policy_sys_bills: true,
				agent_sys_bills: true,
			},
			platform: {
				all: {},

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, val] of Object.entries(brands)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['brands'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, status] of Object.entries(brands)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked;
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, val] of Object.entries(order_status)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['order_status'][key] = ค่าทีกด
							}


						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, status] of Object.entries(order_status)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
			},
			statusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.statusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				},
			},
			remarkStatusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.remarkStatusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				}
			},
		},
		orderBy: {
			field: '',
			sort: '',

			orderByThead(event, newField) {
				const selection = window.getSelection();

				if (
					selection &&
					selection.toString() &&
					selection.toString().trim().length > 0 ||
					event.detail > 1
				) {
					// ข้อความถูก select

					return;
				}

				if (tb.value.productsPaginate.orderBy.field == newField) {
					if (tb.value.productsPaginate.orderBy.sort === 'ASC') {
						tb.value.productsPaginate.orderBy.sort = 'DESC';
					}
					else {
						tb.value.productsPaginate.orderBy.sort = 'ASC';
					}
				}
				else {
					tb.value.productsPaginate.orderBy.field = newField
					tb.value.productsPaginate.orderBy.sort = 'ASC'
				}

				tb.value.productsPaginate.get()
			},
			cssClass(field) {
				let allClass = ['filter']

				if (tb.value.productsPaginate.orderBy.field == field) {
					allClass.push('ปกติ')

					if (tb.value.productsPaginate.orderBy.sort == 'ASC') {
						allClass.push('ASC')
					}
					else {
						allClass.push('DESC')
					}
				}
				else {
					allClass.push('ปกติ')
				}

				return allClass
			},
		},
		pagination: {
			data: {
				current_page: 1,
				per_page: 0,
				last_page: 0,
				links: [],
			},
		},

		async get(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			// url
			let url = `${setting.value.pagePath}/get`

			if (tb.value.productsPaginate.frist === true) {
				let params = new URLSearchParams(window.location.search);
				let tb1Raw = params.get('tb1') || null;

				if (
					tb1Raw
					&&
					typeof tb1Raw === 'string'
					&&
					tb1Raw.length > 2
				) {
					let tb1: any = null;
					let isJson = false;

					try {
						const parsed = JSON.parse(tb1Raw);

						if (
							parsed
							&&
							typeof parsed === 'object'
						) {
							tb1 = parsed;
							isJson = true;
						}
					}
					catch (e) {
						console.warn('❌ tb1Raw is not valid JSON:', e);
					}

					if (
						isJson === true
						&&
						tb1
						&&
						typeof tb1 === 'object'
					) {
						// type
						if (
							Object.hasOwn(tb1, 'type')
							&&
							typeof tb1.type === 'string'
							&&
							tb1.type.length > 0
						) {
							tb.value.productsPaginate.tableDataType.type = tb1.type;
						}
						// type

						// form
						if (
							Object.hasOwn(tb1, 'form')
							&&
							(
								(
									typeof tb1.form === 'string'
									&&
									tb1.form.length > 0
								)
								||
								(
									Number.isInteger(Number(tb1.form))
								)
							)
						) {
							tb.value.productsPaginate.tableDataType.formId = tb1.form;
						}
						// form

						// select
						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'value')
							&&
							typeof tb1.select.search.value === 'string'
							&&
							tb1.select.search.value.length > 0
						) {
							tb.value.productsPaginate.select.search.value = tb1.select.search.value;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'field')
							&&
							typeof tb1.select.search.field === 'string'
							&&
							tb1.select.search.field.length > 0
						) {
							tb.value.productsPaginate.select.search.field = tb1.select.search.field;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'perPage')
							&&
							!isNaN(Number(tb1.select.perPage))
						) {
							tb.value.productsPaginate.select.perPage = Number(tb1.select.perPage);
						}
						// select

						// checkbox
						if (
							Object.hasOwn(tb1, 'checkbox')
							&&
							Object.hasOwn(tb1.checkbox, 'tables')
							&&
							typeof tb1.checkbox.tables === "object"
							&&
							!Array.isArray(tb1.checkbox.tables)
						) {
							tb.value.productsPaginate.checkbox = tb1.checkbox;
						}
						else {
							tb.value.productsPaginate.checkbox.tables = {
								policy_sys_bills: true,
								agent_sys_bills: true,
							};
						}
						// checkbox

						// orderBy
						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'field')
							&&
							typeof tb1.orderBy.field === 'string'
							&&
							tb1.orderBy.field.length > 0
						) {
							tb.value.productsPaginate.orderBy.field = tb1.orderBy.field;
						}

						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'sort')
							&&
							typeof tb1.orderBy.sort === 'string'
							&&
							['asc', 'desc'].includes(tb1.orderBy.sort.toLowerCase())
						) {
							tb.value.productsPaginate.orderBy.sort = tb1.orderBy.sort.toLowerCase();
						}
						// orderBy

						// pagination
						if (
							Object.hasOwn(tb1, 'pagination')
							&&
							typeof tb1.pagination === 'string'
							&&
							tb1.pagination.length > 5
						) {
							url = tb1.pagination;
						}
						// pagination
					}
				}

				tb.value.productsPaginate.frist = false
			}

			if (urlpage != null) {
				url = urlpage
			}
			// url

			try {
				let res = await axios.post(
					url,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'financePaginate',
							})
						)

						return formData
					})(),
				)

				const httpData = res.data
				// const httpData   =   {
				// 	"data": [
				// 		{
				// 			"subtotal2": "490.89",
				// 			"subtotal1": "490.89",
				// 			"shipment_fee_credit": "0",
				// 			"payout": "350.11 THB",
				// 			"item_revenue": "425.00",
				// 			"created_at": "2026-03-29 02:20:46",
				// 			"other_revenue_total": "0",
				// 			"fees_total": "-65.89",
				// 			"refunds": "0",
				// 			"guarantee_deposit": "0",
				// 			"updated_at": "2026-03-29 02:20:46",
				// 			"fees_on_refunds_total": "0",
				// 			"closing_balance": "350.11",
				// 			"paid": "1",
				// 			"opening_balance": "0.00",
				// 			"statement_number": "TH1JUYVCYX-2026-0328",
				// 			"shipment_fee": "0"
				// 		},
				// 		{
				// 			"subtotal2": "0",
				// 			"subtotal1": "0",
				// 			"shipment_fee_credit": "0",
				// 			"payout": "-7.49 THB",
				// 			"item_revenue": "0",
				// 			"created_at": "2026-03-28 02:20:43",
				// 			"other_revenue_total": "0",
				// 			"fees_total": "0",
				// 			"refunds": "0",
				// 			"guarantee_deposit": "0",
				// 			"updated_at": "2026-03-28 02:20:43",
				// 			"fees_on_refunds_total": "0",
				// 			"closing_balance": "-7.49",
				// 			"paid": "1",
				// 			"opening_balance": "0.00",
				// 			"statement_number": "TH1JUYVCYX-2026-0327",
				// 			"shipment_fee": "0"
				// 		},
				// 		{
				// 			"subtotal2": "202.00",
				// 			"subtotal1": "202.00",
				// 			"shipment_fee_credit": "0",
				// 			"payout": "144.25 THB",
				// 			"item_revenue": "175.00",
				// 			"created_at": "2026-03-27 02:20:46",
				// 			"other_revenue_total": "0",
				// 			"fees_total": "-27.00",
				// 			"refunds": "0",
				// 			"guarantee_deposit": "0",
				// 			"updated_at": "2026-03-27 02:20:46",
				// 			"fees_on_refunds_total": "0",
				// 			"closing_balance": "144.25",
				// 			"paid": "1",
				// 			"opening_balance": "0.00",
				// 			"statement_number": "TH1JUYVCYX-2026-0326",
				// 			"shipment_fee": "0"
				// 		},
				// 		{
				// 			"subtotal2": "0",
				// 			"subtotal1": "0",
				// 			"shipment_fee_credit": "0",
				// 			"payout": "-5.99 THB",
				// 			"item_revenue": "0",
				// 			"created_at": "2026-03-23 02:20:51",
				// 			"other_revenue_total": "0",
				// 			"fees_total": "0",
				// 			"refunds": "0",
				// 			"guarantee_deposit": "0",
				// 			"updated_at": "2026-03-23 02:20:51",
				// 			"fees_on_refunds_total": "0",
				// 			"closing_balance": "-5.99",
				// 			"paid": "1",
				// 			"opening_balance": "0.00",
				// 			"statement_number": "TH1JUYVCYX-2026-0322",
				// 			"shipment_fee": "0"
				// 		}
				// 	],
				// 	"code": "0",
				// 	"request_id": "2101420d17747530036635693",
				// 	"_trace_id_": "2101404617747530036616661e0ae1"
				// }

				// console.log(httpData)

				tb.value.financePaginate.data.productsData = httpData.data ?? {}
				// tb.value.financePaginate.data.productsData = httpData ?? {}

				// console.log(tb.value.financePaginate.data.productsData)

				setting.value.tab = 'financePaginate'
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		async getInCustomerReport(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/get`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'getInCustomerReport',
							})
						)

						return formData
					})(),
				)

				const httpData = res.data

				{
					type mytype = Tb['productsPaginate']['data']['statusList']
					let data: mytype = httpData.statusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.statusList = initial
				} // statusList

				{
					type mytype = Tb['productsPaginate']['data']['remarkStatusList']
					let data: mytype = httpData.remarkStatusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.remarkStatusList = initial
				} // remarkStatusList
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		getSystr: {
			async report(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'report',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['report']
						let data: mytype = httpData.reportGrouped ?? {}
						let initial: mytype = {}

						{
							if (
								typeof data === 'object'
								&&
								data !== null
								&&
								!Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('reportGrouped');
							}
						} // data

						tb.value.productsPaginate.data.systr.report = initial
					} // reportGrouped
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			},
			async form(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'form',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['form']
						let data: mytype = httpData.formList ?? []
						let initial: mytype = []

						{
							if (
								Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('formList');
							}
						} // data

						tb.value.productsPaginate.data.systr.form = initial

					} // formList
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			}
		},
		async recordAuthActivity() {
			await Swal.fire({
				icon: 'info',
				title: 'บันทึกเข้าโปรแกรมบัญชี',
				text: 'ยังไม่รองรับในแท็บรายงานรับเงิน',
			})
		},
	},
	order: {
		frist: true,
		tableResize: new TableResize(),

		tableDataType: {
			type: 'หน้าหลัก',
			formId: '',
		},
		data: {
			productsData: [] as any[],

			original: [],
			aggregates: {},
			systr: {
				format: {
					Title: '',
					HTMLThead: [],
					HtmlTdLast: [],
					fromTo: {
						fields: {}
					}
				},
				find: [],
				report: {},
				form: [],
			},

			statusList: [],
			remarkStatusList: [],
		},
		select: {
			search: {
				value: '',
				field: '',
			},
			fromTo: {
				type: '',
				select: computed(() => {
					let type = tb.value.productsPaginate.tableDataType.type
					let result: TbType['tb1Paginate']['select']['fromTo']['select'] = {}

					console.log(type)

					if (type === 'หน้าหลัก') {
						let format = tb.value.productsPaginate.data.systr.format
						let fromTo = format.fromTo
						let fields = fromTo.fields

						if (!fields) return {}

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}
					else {
						let type = tb.value.productsPaginate.tableDataType.type
						let formId = tb.value.productsPaginate.tableDataType.formId

						let reports = tb.value.productsPaginate.data.systr.report[type]
						if (!Array.isArray(reports)) {
							console.log(reports, tb.value.productsPaginate.data.systr.report)
							return {}
						}

						let report = reports.find(r => r.id === formId)

						if (!report?.fromTo?.fields) {
							console.log(2)
							return {}
						}

						let fields = report.fromTo.fields

						for (const [key, value] of Object.entries(fields)) {
							result[key] = {
								...value,
								from: "",
								to: ""
							}
						}
					}

					console.log(result)

					return result
				})
			},
			perPage: 5,
		},
		checkbox: {
			tables: {
				policy_sys_bills: true,
				agent_sys_bills: true,
			},
			platform: {
				all: {},

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, val] of Object.entries(brands)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['brands'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, status] of Object.entries(brands)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked;
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, val] of Object.entries(order_status)) {
								tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]['order_status'][key] = ค่าทีกด
							}


						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = tb.value.productsPaginate.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, status] of Object.entries(order_status)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
			},
			statusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.statusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				},
			},
			remarkStatusList: {
				data: {},

				toggleAll() {
					const all = tb.value.productsPaginate.checkbox.remarkStatusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				}
			},
		},
		orderBy: {
			field: '',
			sort: '',

			async orderByThead(event, newField) {
				const selection = window.getSelection();

				if (
					selection &&
					selection.toString() &&
					selection.toString().trim().length > 0 ||
					event.detail > 1
				) {
					// ข้อความถูก select

					return;
				}

				if (tb.value.order.orderBy.field == newField) {
					if (tb.value.order.orderBy.sort === 'ASC') {
						tb.value.order.orderBy.sort = 'DESC';
					}
					else {
						tb.value.order.orderBy.sort = 'ASC';
					}
				}
				else {
					tb.value.order.orderBy.field = newField
					tb.value.order.orderBy.sort = 'ASC'
				}

				tb.value.order.pagination.data.current_page = 1
				await tb.value.order.get()
			},
			cssClass(field) {
				let allClass = ['filter']

				if (tb.value.order.orderBy.field == field) {
					allClass.push('ปกติ')

					if (tb.value.order.orderBy.sort == 'ASC') {
						allClass.push('ASC')
					}
					else {
						allClass.push('DESC')
					}
				}
				else {
					allClass.push('ปกติ')
				}

				return allClass
			},
		},
		pagination: {
			data: {
				current_page: 1,
				per_page: 0,
				last_page: 0,
				links: [],
			},
		},

		async get(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			// url
			let url = `${setting.value.pagePath}/order/get`

			if (tb.value.productsPaginate.frist === true) {
				let params = new URLSearchParams(window.location.search);
				let tb1Raw = params.get('tb1') || null;

				if (
					tb1Raw
					&&
					typeof tb1Raw === 'string'
					&&
					tb1Raw.length > 2
				) {
					let tb1: any = null;
					let isJson = false;

					try {
						const parsed = JSON.parse(tb1Raw);

						if (
							parsed
							&&
							typeof parsed === 'object'
						) {
							tb1 = parsed;
							isJson = true;
						}
					}
					catch (e) {
						console.warn('❌ tb1Raw is not valid JSON:', e);
					}

					if (
						isJson === true
						&&
						tb1
						&&
						typeof tb1 === 'object'
					) {
						// type
						if (
							Object.hasOwn(tb1, 'type')
							&&
							typeof tb1.type === 'string'
							&&
							tb1.type.length > 0
						) {
							tb.value.productsPaginate.tableDataType.type = tb1.type;
						}
						// type

						// form
						if (
							Object.hasOwn(tb1, 'form')
							&&
							(
								(
									typeof tb1.form === 'string'
									&&
									tb1.form.length > 0
								)
								||
								(
									Number.isInteger(Number(tb1.form))
								)
							)
						) {
							tb.value.productsPaginate.tableDataType.formId = tb1.form;
						}
						// form

						// select
						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'value')
							&&
							typeof tb1.select.search.value === 'string'
							&&
							tb1.select.search.value.length > 0
						) {
							tb.value.productsPaginate.select.search.value = tb1.select.search.value;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'search')
							&&
							Object.hasOwn(tb1.select.search, 'field')
							&&
							typeof tb1.select.search.field === 'string'
							&&
							tb1.select.search.field.length > 0
						) {
							tb.value.productsPaginate.select.search.field = tb1.select.search.field;
						}

						if (
							Object.hasOwn(tb1, 'select')
							&&
							Object.hasOwn(tb1.select, 'perPage')
							&&
							!isNaN(Number(tb1.select.perPage))
						) {
							tb.value.productsPaginate.select.perPage = Number(tb1.select.perPage);
						}
						// select

						// checkbox
						if (
							Object.hasOwn(tb1, 'checkbox')
							&&
							Object.hasOwn(tb1.checkbox, 'tables')
							&&
							typeof tb1.checkbox.tables === "object"
							&&
							!Array.isArray(tb1.checkbox.tables)
						) {
							tb.value.productsPaginate.checkbox = tb1.checkbox;
						}
						else {
							tb.value.productsPaginate.checkbox.tables = {
								policy_sys_bills: true,
								agent_sys_bills: true,
							};
						}
						// checkbox

						// orderBy
						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'field')
							&&
							typeof tb1.orderBy.field === 'string'
							&&
							tb1.orderBy.field.length > 0
						) {
							tb.value.productsPaginate.orderBy.field = tb1.orderBy.field;
						}

						if (
							Object.hasOwn(tb1, 'orderBy')
							&&
							Object.hasOwn(tb1.orderBy, 'sort')
							&&
							typeof tb1.orderBy.sort === 'string'
							&&
							['asc', 'desc'].includes(tb1.orderBy.sort.toLowerCase())
						) {
							tb.value.productsPaginate.orderBy.sort = tb1.orderBy.sort.toLowerCase();
						}
						// orderBy

						// pagination
						if (
							Object.hasOwn(tb1, 'pagination')
							&&
							typeof tb1.pagination === 'string'
							&&
							tb1.pagination.length > 5
						) {
							url = tb1.pagination;
						}
						// pagination
					}
				}

				tb.value.productsPaginate.frist = false
			}

			if (urlpage != null) {
				url = urlpage
			}
			// url

			try {
				let res = await axios.post(
					url,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'orderPaginate',
								page: tb.value.order.pagination.data.current_page || 1,
								perPage: Number(tb.value.order.select.perPage) || 10,
								search: tb.value.order.select.search.value.trim(),
								searchField: tb.value.order.select.search.field ?? '',
								sortField: tb.value.order.orderBy.field ?? '',
								sortDir: tb.value.order.orderBy.sort === 'DESC' ? 'DESC' : 'ASC',
							})
						)

						return formData
					})(),
				)

				const httpData = res.data

				tb.value.order.data.productsData = httpData.data ?? []
				tb.value.order.pagination.data.current_page = httpData.current_page ?? 1
				tb.value.order.pagination.data.per_page = httpData.per_page ?? 10
				tb.value.order.pagination.data.last_page = httpData.last_page ?? 1

				orderTotal.value = httpData.total ?? 0

				setting.value.tab = 'orderItemsPaginate'
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		async updateOrdersInDatabase() {
			// เปิด modal เลือกช่วงวันที่
			syncModal.show = true
		},
		async getInCustomerReport(options) {
			const { urlpage, groupMounted } = (
				{
					urlpage: options?.urlpage ?? null,
					groupMounted: options?.groupMounted ?? false,
				} satisfies Required<NonNullable<typeof options>>
			)

			if (groupMounted === false) {
				appLayout.loading.start()
			}

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/get`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: 'getInCustomerReport',
							})
						)

						return formData
					})(),
				)

				const httpData = res.data

				{
					type mytype = Tb['productsPaginate']['data']['statusList']
					let data: mytype = httpData.statusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.statusList = initial
				} // statusList

				{
					type mytype = Tb['productsPaginate']['data']['remarkStatusList']
					let data: mytype = httpData.remarkStatusList ?? []
					let initial: mytype = []

					{
						if (
							Array.isArray(data)
						) {
							initial = data
						}
						else {
							console.warn('statusList');
						}
					} // data

					tb.value.productsPaginate.data.remarkStatusList = initial
				} // remarkStatusList
			}
			finally {
				if (groupMounted === false) {
					appLayout.loading.end()
				}
			}
		},
		getSystr: {
			async report(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'report',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['report']
						let data: mytype = httpData.reportGrouped ?? {}
						let initial: mytype = {}

						{
							if (
								typeof data === 'object'
								&&
								data !== null
								&&
								!Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('reportGrouped');
							}
						} // data

						tb.value.productsPaginate.data.systr.report = initial
					} // reportGrouped
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			},
			async form(options) {
				const { groupMounted } = (
					{
						groupMounted: options?.groupMounted ?? false,
					} satisfies Required<NonNullable<typeof options>>
				)

				if (groupMounted === false) {
					appLayout.loading.start()
				}

				try {
					let res = await axios.post(
						`${setting.value.pagePath}/get`,
						(function () {
							let formData = new FormData();

							formData.append(
								'obj',
								JSON.stringify({
									conditional1: 'getSystr',
									conditional2: 'form',
								})
							)

							return formData
						})(),
					)

					const httpData = res.data

					// set
					{
						type mytype = Tb['productsPaginate']['data']['systr']['form']
						let data: mytype = httpData.formList ?? []
						let initial: mytype = []

						{
							if (
								Array.isArray(data)
							) {
								initial = data
							}
							else {
								console.warn('formList');
							}
						} // data

						tb.value.productsPaginate.data.systr.form = initial

					} // formList
					// set
				}
				finally {
					if (groupMounted === false) {
						appLayout.loading.end()
					}
				}
			}
		},
	},
})

type TbrType = {
	//
}
interface Tbr {
	tb1Paginate: {
		tdLoop: (index: number) => {},
		tdLastLoop: () => Tb['productsPaginate']['data']['systr']['format']['HtmlTdLast'],
		tdLastShow: () => boolean,
		searchLoop: () => Tb['productsPaginate']['data']['systr']['find'],
	}
}
let tbr = ref<Tbr>({
	tb1Paginate: {
		tdLoop(index) {
			let mydata = tb.value.productsPaginate.data.original[index]
			let trFind = tb.value.productsPaginate.data.systr.find

			let dataFilter: { [key: string]: any } = {}

			for (const val of trFind) {
				let FieldName = val.FieldName
				let TypeData = val.TypeData
				let TypeField = val.TypeField

				if (TypeData === 'logic') {
					continue
				}

				if (mydata.hasOwnProperty(FieldName)) {
					if (TypeData !== '') {
						continue
					}

					let value = mydata[FieldName]

					if (TypeField === 'date') {
						const date = new Date(value);
						const buddhistYear = date.getFullYear() + 543;
						const day = String(date.getDate()).padStart(2, '0');
						const month = String(date.getMonth() + 1).padStart(2, '0');

						value = `${day}/${month}/${buddhistYear}`;
					}
					if (TypeField === 'decimal') {
						if (typeof value === 'string') {
							// ตัดช่องว่างเผื่อผู้ใช้พิมพ์ space
							value = value.trim();

							// ถ้าเริ่มด้วย . ให้เติม 0 นำหน้า
							value = value.replace(/^\./, '0.');
						}

						if (!isNaN(value) && value !== '') {
							const n = parseFloat(value);
							value = n.toLocaleString('en-US', {
								minimumFractionDigits: 2,
								maximumFractionDigits: 2,
							});
						}

						// บังคับเป็นทศนิยม 2 หลัก ถ้าเป็นตัวเลขที่ parse ได้
						// if (!isNaN(value) && value !== '') {
						//     value = parseFloat(value).toFixed(2);
						// }
					}

					dataFilter[FieldName] = value
				}
				else {
					dataFilter[FieldName] = 'ไม่มีค่านี้'
				}
			}

			return dataFilter
		},
		tdLastLoop() {
			let HtmlTdLast = tb.value.productsPaginate.data.systr.format.HtmlTdLast

			for (let [key, val] of Object.entries(HtmlTdLast)) {
				let FieldName = val.FieldName

				if (FieldName in tb.value.productsPaginate.data.aggregates) {
					const data = tb.value.productsPaginate.data.aggregates[FieldName];
					val.ColText = data
				}
			}

			let result: Tb['productsPaginate']['data']['systr']['format']['HtmlTdLast'] = [
				{
					ColText: 'รวม',
					ColWidth: 0,
					ColAlign: 0,
					FieldName: '',
					TypeField: '',
					TypeData: '',
					tr_index: 0,
					colspan: 0,
					rowspan: 0,
				},

				...tb.value.productsPaginate.data.systr.format.HtmlTdLast,

				{
					ColText: '',
					ColWidth: 0,
					ColAlign: 0,
					FieldName: '',
					TypeField: '',
					TypeData: '',
					tr_index: 0,
					colspan: 0,
					rowspan: 0,
				},
				{
					ColText: '',
					ColWidth: 0,
					ColAlign: 0,
					FieldName: '',
					TypeField: '',
					TypeData: '',
					tr_index: 0,
					colspan: 0,
					rowspan: 0,
				},
			];

			return result
		},
		tdLastShow() {
			let check: boolean

			check = (
				tb.value.productsPaginate.pagination.data.current_page === tb.value.productsPaginate.pagination.data.last_page
				&&
				tb.value.productsPaginate.data.systr.format.HtmlTdLast.length != 0
			)
			if (check) {
				return true
			}
			else {
				return false
			}
		},
		searchLoop() {
			let trFind = tb.value.productsPaginate.data.systr.find
			let dataFilter = []

			for (const val of trFind) {
				let TypeData = val.TypeData
				let TypeField = val.TypeField

				if (TypeData !== '') {
					continue
				}
				if (TypeField.length === 0) {
					continue
				}

				dataFilter.push(val)
			}

			return dataFilter
		},
	}
})

interface Modal {
	salesReport: {
		status: boolean
		formId: string

		sub: {
			pdf: {
				pdfController: null | PdfCountdownController,
				status: boolean
				loadData: boolean
				arrayFiles: {
					filename: string,
					cacheKey: string | number,
				}[],

				previewSub: (key: string | number) => Promise<void> | void;
				cancel: () => Promise<void> | void;
				close: () => void;
			},
		}
		select: {
			fromTo: {
				type: string,
				select: ComputedRef<
					{
						[key: string]: (
							TbType['tb1Paginate']['data']['systr']['fromTo'][string]
							&
							{
								from: string
								to: string
							}
						)
					}
				>
			}
		},
		checkbox: {
			tables: {
				policy_sys_bills: boolean;
				agent_sys_bills: boolean;
			},
			platform: {
				all: {
					[platform: string]: {
						field: string,
						label: string,
						status: boolean,

						brands: {
							[string: string]: boolean
						},
						order_status: {
							[string: string]: boolean
						},
						htxf: {
							chevron: boolean
						},
					},
				},
				toggleAll: () => void;

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
						F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
					},
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
						F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
					}
				}
			},
			statusList: {
				data: {
					[key: string]: boolean
				},
				toggleAll: () => void;
			},
			remarkStatusList: {
				data: {
					[key: string]: boolean
				},
				toggleAll: () => void;
			},
		},
		orderBy: {
			field: string
			sort: 'asc' | 'desc'
		}

		excelDownload: () => Promise<void> | void
		pdfCalculate: () => Promise<void> | void
	},
	revenueDepartmentReport: {
		status: boolean
		formId: string

		sub: {
			pdf: {
				pdfController: null | PdfCountdownController,
				status: boolean
				loadData: boolean
				arrayFiles: {
					filename: string,
					cacheKey: string | number,
				}[],

				previewSub: (key: string | number) => Promise<void> | void;
				cancel: () => Promise<void> | void;
				close: () => void;
			},
		}

		select: {
			fromTo: {
				type: string,
				select: ComputedRef<
					{
						[key: string]: (
							TbType['tb1Paginate']['data']['systr']['fromTo'][string]
							&
							{
								from: string
								to: string
							}
						)
					}
				>
			}
		},
		checkbox: {
			tables: {
				policy_sys_bills: boolean;
				agent_sys_bills: boolean;
			},
			platform: {
				all: {
					[platform: string]: {
						field: string,
						label: string,
						status: boolean,

						brands: {
							[string: string]: boolean
						},
						order_status: {
							[string: string]: boolean
						},
						htxf: {
							chevron: boolean
						},
					},
				},

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
						F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
					},
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า: ({ event, แพลตฟอร์ม_คีย์ }: { event: Event, แพลตฟอร์ม_คีย์: string | number }) => void,
						F_คืนค่า: ({ แพลตฟอร์ม_คีย์ }: { แพลตฟอร์ม_คีย์: string | number }) => boolean
					}
				}
			}
		},
		orderBy: {
			field: string
			sort: 'asc' | 'desc'
		}

		excelDownload: () => Promise<void> | void
		pdfCalculate: () => Promise<void> | void
	},
	กรอง: {
		show: boolean,

		close: () => void,
		search: () => Promise<void> | void,
	}
}
let modal = ref<Modal>({
	salesReport: {
		status: false,
		formId: '',

		sub: {
			pdf: {
				status: false,
				loadData: false,
				arrayFiles: [],
				pdfController: null,

				async previewSub(cacheKey) {
					try {
						// method
						const form = document.createElement('form');
						form.method = 'POST';
						form.action = `${setting.value.pagePath}/report/pdf/preview`;
						form.target = '_blank';
						// method

						// payload
						const input = document.createElement('input')
						input.type = 'hidden'
						input.name = 'payload'
						input.value = JSON.stringify({
							cacheKey: cacheKey
						})
						form.appendChild(input)
						// payload

						// csrf
						const token = document
							.querySelector('meta[name="csrf-token"]')
							?.getAttribute('content')
							;

						if (token) {
							const csrf = document.createElement('input');
							csrf.type = 'hidden';
							csrf.name = '_token';
							csrf.value = token;
							form.appendChild(csrf);
						}
						// csrf

						document.body.appendChild(form);
						form.submit();
						form.remove();
					}
					catch (e) {
						console.error(e);
					}
				},
				cancel() {
					modal.value.salesReport.sub.pdf.status = false
					modal.value.salesReport.sub.pdf.pdfController?.stop()
				},
				close() {
					modal.value.salesReport.status = false
				},
			}
		},
		select: {
			fromTo: {
				type: '',
				select: computed(() => {
					let formId = modal.value.salesReport.formId as Modal['salesReport']['formId']
					let reports = tb.value.productsPaginate.data.systr.report.salesReport

					if (!Array.isArray(reports)) return {}

					let report = reports.find(r => r.id === formId)

					if (!report?.fromTo?.fields) return {}

					let fields = report.fromTo.fields
					let result: TbType['tb1Paginate']['select']['fromTo']['select'] = {}

					for (const [key, value] of Object.entries(fields)) {
						result[key] = {
							...value,
							from: "",
							to: ""
						}
					}

					return result
				})
			},
		},
		checkbox: {
			tables: {
				policy_sys_bills: true,
				agent_sys_bills: true,
			},
			platform: {
				all: {},

				toggleAll() {
					const all = modal.value.salesReport.checkbox.platform.all

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]].status

					for (const key in all) {
						all[key].status = newStatus
					}
				},
				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked
							let platform = modal.value.salesReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, val] of Object.entries(brands)) {
								modal.value.salesReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]['brands'][key] = ค่าทีกด
							}
						},
						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = modal.value.salesReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, status] of Object.entries(brands)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked;
							let platform = modal.value.salesReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, val] of Object.entries(order_status)) {
								modal.value.salesReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]['order_status'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = modal.value.salesReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, status] of Object.entries(order_status)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
			},
			statusList: {
				data: {},

				toggleAll() {
					const all = modal.value.salesReport.checkbox.statusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				},
			},
			remarkStatusList: {
				data: {},

				toggleAll() {
					const all = modal.value.salesReport.checkbox.remarkStatusList.data

					const keys = Object.keys(all)
					if (keys.length === 0) return

					const newStatus = !all[keys[0]]

					for (const key in all) {
						all[key] = newStatus
					}
				}
			},
		},
		orderBy: {
			field: '',
			sort: 'asc',
		},

		async excelDownload() {
			appLayout.loading.start()

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/report/excel/download`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								groupType: 'salesReport',
								formId: modal.value.salesReport.formId,

								select: {
									fromTo: modal.value.salesReport.select.fromTo,
								},
								orderBy: {
									field: modal.value.salesReport.orderBy.field,
									sort: modal.value.salesReport.orderBy.sort,
								},
								checkbox: {
									tables: modal.value.salesReport.checkbox.tables,
									platform: modal.value.salesReport.checkbox.platform.all,
									statusList: modal.value.salesReport.checkbox.statusList.data,
									remarkStatusList: modal.value.salesReport.checkbox.remarkStatusList.data,
								},
							})
						)

						return formData
					})(),
					{
						responseType: 'blob'
					}
				)

				const httpData = res.data
				const httpStatus = res.status
				const httpHeaders = res.headers

				const disposition = httpHeaders['content-disposition'];
				let filename = 'download.xlsx';

				if (disposition) {
					let utf8filename = disposition.match(/filename\*\=utf-8''(.+)/);

					if (utf8filename && utf8filename.length > 1) {
						// decode filename*=utf-8''xxxxx
						filename = decodeURIComponent(utf8filename[1]);
					}
					else {
						let normalName = disposition.match(/filename=\"(.+)\"/);
						if (normalName && normalName.length > 1) {
							filename = normalName[1];
						}
					}
				}

				const link = document.createElement('a');
				link.href = URL.createObjectURL(httpData);
				link.download = filename;
				link.click();
				URL.revokeObjectURL(link.href);
			}
			finally {
				appLayout.loading.end()
			}
		},
		async pdfCalculate() {
			modal.value.salesReport.sub.pdf.status = true
			modal.value.salesReport.sub.pdf.loadData = true

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/report/pdf/calculate`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								conditional1: setting.value.tab
							})
						)

						return formData
					})(),
				)

				const httpData = res.data
				const httpStatus = res.status

				// time
				modal.value.salesReport.sub.pdf.pdfController?.start(
					httpData.expires_at,
					httpData.server_now
				)
				// time

				// arrayFiles
				let arrayFiles = httpData.arrayFiles ?? []

				let arrayFiles2 = ((data: any) => {
					let result = []

					if (
						data !== null
						&&
						Array.isArray(data)
					) {
						result = data
					}
					else {
						console.warn('pdf result สถานะ false');
					}

					return result
				})(arrayFiles)

				modal.value.salesReport.sub.pdf.arrayFiles = arrayFiles2
				// arrayFiles
			}
			catch (err) {
				modal.value.salesReport.sub.pdf.status = false
				handleAxiosError(err);
			}
			finally {
				modal.value.salesReport.sub.pdf.loadData = false
			}
		},
	},
	revenueDepartmentReport: {
		status: false,
		formId: '',

		sub: {
			pdf: {
				status: false,
				loadData: false,
				arrayFiles: [],
				pdfController: null,

				async previewSub(cacheKey) {
					try {
						// method
						const form = document.createElement('form');
						form.method = 'POST';
						form.action = `${setting.value.pagePath}/report/pdf/preview`;
						form.target = '_blank';
						// method

						// payload
						const input = document.createElement('input')
						input.type = 'hidden'
						input.name = 'payload'
						input.value = JSON.stringify({
							cacheKey: cacheKey
						})
						form.appendChild(input)
						// payload

						// csrf
						const token = document
							.querySelector('meta[name="csrf-token"]')
							?.getAttribute('content')
							;

						if (token) {
							const csrf = document.createElement('input');
							csrf.type = 'hidden';
							csrf.name = '_token';
							csrf.value = token;
							form.appendChild(csrf);
						}
						// csrf

						document.body.appendChild(form);
						form.submit();
						form.remove();
					}
					catch (e) {
						console.error(e);
					}
				},
				cancel() {
					modal.value.revenueDepartmentReport.sub.pdf.status = false
				},
				close() {
					modal.value.revenueDepartmentReport.status = false
				},
			}
		},

		select: {
			fromTo: {
				type: '',
				select: computed(() => {
					let formId = modal.value.revenueDepartmentReport.formId as Modal['revenueDepartmentReport']['formId']
					let reports = tb.value.productsPaginate.data.systr.report.revenueDepartmentReport

					if (!Array.isArray(reports)) return {}

					let report = reports.find(r => r.id === formId)

					if (!report?.fromTo?.fields) return {}

					let fields = report.fromTo.fields
					let result: TbType['tb1Paginate']['select']['fromTo']['select'] = {}

					for (const [key, value] of Object.entries(fields)) {
						result[key] = {
							...value,
							from: "",
							to: ""
						}
					}

					return result
				})
			},
		},
		checkbox: {
			tables: {
				policy_sys_bills: true,
				agent_sys_bills: true,
			},
			platform: {
				all: {},

				brands: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked
							let platform = modal.value.revenueDepartmentReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, val] of Object.entries(brands)) {
								modal.value.revenueDepartmentReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]['brands'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = modal.value.revenueDepartmentReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let brands = platform.brands

							for (let [key, status] of Object.entries(brands)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
				order_status: {
					เลือกทั้งหมด: {
						F_กําหนดค่า({ event, แพลตฟอร์ม_คีย์ }) {
							let ค่าทีกด = (event.target as HTMLInputElement).checked;
							let platform = modal.value.revenueDepartmentReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, val] of Object.entries(order_status)) {
								modal.value.revenueDepartmentReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]['order_status'][key] = ค่าทีกด
							}
						},

						F_คืนค่า({ แพลตฟอร์ม_คีย์ }) {
							let statusAll = [];
							let platform = modal.value.revenueDepartmentReport.checkbox.platform.all[แพลตฟอร์ม_คีย์]
							let order_status = platform['order_status']

							for (let [key, status] of Object.entries(order_status)) {
								statusAll.push(status)
							}

							if (statusAll.every(val => val === true)) {
								return true
							}
							else {
								return false
							}
						},
					}
				},
			},
		},
		orderBy: {
			field: '',
			sort: 'asc',
		},

		async excelDownload() {
			appLayout.loading.start()

			try {
				let res = await axios.post(
					`${setting.value.pagePath}/report/excel/download`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								groupType: 'revenueDepartmentReport',
								formId: modal.value.revenueDepartmentReport.formId,

								select: {
									fromTo: modal.value.revenueDepartmentReport.select.fromTo,
								},
								orderBy: {
									field: modal.value.revenueDepartmentReport.orderBy.field,
									sort: modal.value.revenueDepartmentReport.orderBy.sort,
								},
								checkbox: {
									tables: modal.value.revenueDepartmentReport.checkbox.tables,
									platform: modal.value.revenueDepartmentReport.checkbox.platform.all,
								},
							})
						)

						return formData
					})(),
					{
						responseType: 'blob'
					}
				)

				const httpData = res.data
				const httpStatus = res.status
				const httpHeaders = res.headers

				const disposition = httpHeaders['content-disposition'];
				let filename = 'download.xlsx';

				if (disposition) {
					let utf8filename = disposition.match(/filename\*\=utf-8''(.+)/);

					if (utf8filename && utf8filename.length > 1) {
						filename = decodeURIComponent(utf8filename[1]);
					}
					else {
						let normalName = disposition.match(/filename=\"(.+)\"/);
						if (normalName && normalName.length > 1) {
							filename = normalName[1];
						}
					}
				}

				const blob = new Blob([httpData], { type: httpData.type });
				const link = document.createElement('a');
				link.href = window.URL.createObjectURL(blob);
				link.download = filename;
				link.click();
				window.URL.revokeObjectURL(link.href);
			}
			finally {
				appLayout.loading.end()
			}
		},
		async pdfCalculate() {
			modal.value.revenueDepartmentReport.sub.pdf.status = true
			modal.value.revenueDepartmentReport.sub.pdf.loadData = true

			try {
				let res = await axios.post(
					`${setting.value.pagePath}//report/pdf/calculate`,
					(function () {
						let formData = new FormData();

						formData.append(
							'obj',
							JSON.stringify({
								groupType: 'revenueDepartmentReport',
								formId: modal.value.revenueDepartmentReport.formId,

								select: {
									fromTo: modal.value.revenueDepartmentReport.select.fromTo,
								},
								orderBy: {
									field: modal.value.revenueDepartmentReport.orderBy.field,
									sort: modal.value.revenueDepartmentReport.orderBy.sort,
								},
								checkbox: {
									tables: modal.value.revenueDepartmentReport.checkbox.tables,
									platform: modal.value.revenueDepartmentReport.checkbox.platform.all,
								},
							})
						)

						return formData
					})(),
					{
						meta: {
							skipGlobalError: true
						},
					}
				)

				const httpData = res.data
				const httpStatus = res.status

				// time
				modal.value.revenueDepartmentReport.sub.pdf.pdfController?.start(
					httpData.expires_at,
					httpData.server_now
				)
				// time

				// arrayFiles
				let arrayFiles = httpData.arrayFiles ?? []

				let arrayFiles2 = ((data: any) => {
					let check: boolean
					let result = []

					check = (
						data !== null
						&&
						Array.isArray(data)
					)
					if (check) {
						result = data
					}
					else {
						console.warn('pdf result สถานะ false');
					}

					return result
				})(arrayFiles)

				modal.value.revenueDepartmentReport.sub.pdf.arrayFiles = arrayFiles2
				// arrayFiles
			}
			catch (err) {
				modal.value.revenueDepartmentReport.sub.pdf.status = false
				handleAxiosError(err);
			}
			finally {
				modal.value.revenueDepartmentReport.sub.pdf.loadData = false
			}
		},
	},
	กรอง: {
		show: false,

		close() {
			modal.value.กรอง.show = false
		},
		async search() {
			await tb.value.productsPaginate.get()
			modal.value.กรอง.show = false
		}
	},
})
interface Modalr {
	salesReport: {
		checkbox: {
			platform: {
				toggleAllStatus: () => boolean;
			},
			statusList: {
				toggleAllStatus: () => boolean;
			},
			remarkStatusList: {
				toggleAllStatus: () => boolean;
			},
		}
	}
}
let modalr = ref<Modalr>({
	salesReport: {
		checkbox: {
			platform: {
				toggleAllStatus() {
					const all = modal.value.salesReport.checkbox.platform.all
					const isAllTrue = Object.values(all).every(p => p.status)

					return isAllTrue
				}
			},
			statusList: {
				toggleAllStatus() {
					const all = modal.value.salesReport.checkbox.statusList.data
					const isAllTrue = Object.values(all).every(p => p)

					return isAllTrue
				}
			},
			remarkStatusList: {
				toggleAllStatus() {
					const all = modal.value.salesReport.checkbox.remarkStatusList.data
					const isAllTrue = Object.values(all).every(p => p)

					return isAllTrue
				}
			}
		},
	}
})
// ตัวแปร

// ฟังก์ชั่น
// computed: productsPaginate pagination
const productsTotal = ref(0)
const orderTotal = ref(0)

// ─── Sync Modal ───────────────────────────────────────────────────────────
const syncModal = reactive({
	show: false,
	dateFrom: new Date(new Date().getFullYear(), new Date().getMonth(), 1)
		.toISOString().slice(0, 10),
	dateTo: new Date().toISOString().slice(0, 10),
	confirm: async () => {
		if (!syncModal.dateFrom || !syncModal.dateTo) {
			await Swal.fire({ title: 'กรุณาระบุช่วงวันที่', icon: 'warning', draggable: true })
			return
		}
		if (syncModal.dateFrom > syncModal.dateTo) {
			await Swal.fire({ title: 'วันที่เริ่มต้นต้องน้อยกว่าวันที่สิ้นสุด', icon: 'warning', draggable: true })
			return
		}
		syncModal.show = false
		appLayout.loading.start()
		try {
			const res = await axios.post(
				`${setting.value.pagePath}/order/updateOrdersInDatabase`,
				(() => {
					const formData = new FormData()
					formData.append('obj', JSON.stringify({
						dateFrom: syncModal.dateFrom,
						dateTo:   syncModal.dateTo,
					}))
					return formData
				})(),
			)
			console.log(res.data)
		}
		catch (e) {
			handleAxiosError(e)
		}
		finally {
			appLayout.loading.end()
			await Swal.fire({ title: 'ซิงค์เสร็จสิ้น', icon: 'success', draggable: true })
		}
	},
})

const productsPaginated = computed(() => {
	const raw = tb.value.productsPaginate.data.productsData
	return Array.isArray(raw) ? (raw as any[]) : []
})

const productsLinks = computed(() => {
	const current = tb.value.productsPaginate.pagination.data.current_page || 1
	const last = tb.value.productsPaginate.pagination.data.last_page || 1
	const delta = 2

	type Link = { page: number | null, label: string, active: boolean, disabled: boolean }
	const links: Link[] = []

	// ← Prev
	links.push({ page: current - 1, label: '&laquo;', active: false, disabled: current <= 1 })

	// หน้าตัวเลขพร้อม ellipsis
	const left = Math.max(1, current - delta)
	const right = Math.min(last, current + delta)
	const range: (number | '...')[] = []

	if (left > 1) { range.push(1); if (left > 2) range.push('...') }
	for (let i = left; i <= right; i++) range.push(i)
	if (right < last) { if (right < last - 1) range.push('...'); range.push(last) }

	for (const p of range) {
		if (p === '...') {
			links.push({ page: null, label: '...', active: false, disabled: true })
		} else {
			links.push({ page: p, label: String(p), active: p === current, disabled: false })
		}
	}

	// → Next
	links.push({ page: current + 1, label: '&raquo;', active: false, disabled: current >= last })

	return links
})

async function goToProductPage(page: number | null) {
	if (!page) return
	tb.value.productsPaginate.pagination.data.current_page = page
	await tb.value.productsPaginate.get()
}

const orderLinks = computed(() => {
	const current = tb.value.order.pagination.data.current_page || 1
	const last = tb.value.order.pagination.data.last_page || 1
	const delta = 2

	type Link = { page: number | null, label: string, active: boolean, disabled: boolean }
	const links: Link[] = []

	links.push({ page: current - 1, label: '&laquo;', active: false, disabled: current <= 1 })

	const left = Math.max(1, current - delta)
	const right = Math.min(last, current + delta)
	const range: (number | '...')[] = []

	if (left > 1) { range.push(1); if (left > 2) range.push('...') }
	for (let i = left; i <= right; i++) range.push(i)
	if (right < last) { if (right < last - 1) range.push('...'); range.push(last) }

	for (const p of range) {
		if (p === '...') {
			links.push({ page: null, label: '...', active: false, disabled: true })
		} else {
			links.push({ page: p, label: String(p), active: p === current, disabled: false })
		}
	}

	links.push({ page: current + 1, label: '&raquo;', active: false, disabled: current >= last })

	return links
})

async function goToOrderPage(page: number | null) {
	if (!page) return
	tb.value.order.pagination.data.current_page = page
	await tb.value.order.get()
}
// computed: productsPaginate filter + pagination

function formatMoney(val: any) {
	if (!val) return '0'

	// 🔥 ลบทุกอย่างที่ไม่ใช่ตัวเลข . หรือ -
	const cleaned = String(val).replace(/[^\d.-]/g, '')

	const num = parseFloat(cleaned)

	return isNaN(num) ? '0' : num.toLocaleString('th-TH', {
		minimumFractionDigits: 2,
		maximumFractionDigits: 2
	})
}

const formatDate = (date: string | Date | null | undefined): string => {
	if (!date) return '-'

	const d = new Date(date)

	if (isNaN(d.getTime())) return '-'

	return d.toLocaleString('th-TH', {
		year: 'numeric',
		month: 'short',
		day: 'numeric',
		hour: '2-digit',
		minute: '2-digit'
	})
}

async function orderRunSearch() {
	tb.value.order.pagination.data.current_page = 1
	await tb.value.order.get()
}

const orderLineItemsExpanded = ref<Record<string, boolean>>({})
const orderLineItemsByOrder = ref<Record<string, any[]>>({})
const orderLineItemsLoading = ref<Record<string, boolean>>({})

function orderLineItemKey(item: { order_id?: unknown; order_number?: unknown }): string {
	const k = item.order_id ?? item.order_number
	return k !== undefined && k !== null ? String(k) : ''
}

async function toggleOrderLineItems(item: { order_id?: unknown; order_number?: unknown }) {
	const key = orderLineItemKey(item)
	if (!key) {
		return
	}
	if (item.order_id === undefined || item.order_id === null) {
		await Swal.fire({
			icon: 'info',
			title: 'ไม่สามารถดึงรายการสินค้า',
			text: 'คำสั่งซื้อนี้ไม่มีเลข order_id สำหรับเรียก Lazada /order/items/get',
		})
		return
	}

	const nextOpen = !orderLineItemsExpanded.value[key]
	orderLineItemsExpanded.value = { ...orderLineItemsExpanded.value, [key]: nextOpen }

	if (!nextOpen) {
		return
	}
	if ((orderLineItemsByOrder.value[key] ?? []).length > 0) {
		return
	}

	orderLineItemsLoading.value = { ...orderLineItemsLoading.value, [key]: true }
	try {
		const res = await axios.post(
			`${setting.value.pagePath}/order/get`,
			(function () {
				const formData = new FormData()
				formData.append(
					'obj',
					JSON.stringify({
						conditional1: 'orderItemsByOrder',
						order_id: item.order_id,
					})
				)
				return formData
			})(),
		)
		const rows = res.data?.data
		orderLineItemsByOrder.value = {
			...orderLineItemsByOrder.value,
			[key]: Array.isArray(rows) ? rows : [],
		}
	}
	catch (e) {
		handleAxiosError(e)
		orderLineItemsExpanded.value = { ...orderLineItemsExpanded.value, [key]: false }
	}
	finally {
		orderLineItemsLoading.value = { ...orderLineItemsLoading.value, [key]: false }
	}
}
// ฟังก์ชั่น

// hook
watch(
	() => setting.value.tab,
	(tab) => {
		syncLazadaTabToUrl(tab)
	}
)

onMounted(async () => {
	appLayout.loading.start()

	try {
		const tab = setting.value.tab

		if (tab === 'productsPaginate') {
			await tb.value.productsPaginate.get({ groupMounted: true })
		}
		else if (tab === 'customerPaginate') {
			await tb.value.customerPaginate.get({ groupMounted: true })
		}
		else if (tab === 'financePaginate') {
			await tb.value.financePaginate.get({ groupMounted: true })
		}
		else if (tab === 'orderItemsPaginate') {
			await tb.value.order.get({ groupMounted: true })
		}

		syncLazadaTabToUrl(setting.value.tab)
	}
	finally {
		appLayout.loading.end()
	}

	modal.value.salesReport.sub.pdf.pdfController =
		markRaw(
			new PdfCountdownController({
				status: toRef(modal.value.salesReport.sub.pdf, 'status'),
			})
		)
		;
	modal.value.revenueDepartmentReport.sub.pdf.pdfController =
		markRaw(
			new PdfCountdownController({
				status: toRef(modal.value.revenueDepartmentReport.sub.pdf, 'status'),
			})
		)
		;
})

onBeforeUnmount(() => {
	modal.value.salesReport.sub.pdf.pdfController?.dispose()
	modal.value.revenueDepartmentReport.sub.pdf.pdfController?.dispose()
})

watch(
	() => tb.value.productsPaginate.data.statusList,
	(
		listNew: Tb['productsPaginate']['data']['statusList']
	) => {
		{
			const oldData = modal.value.salesReport.checkbox.statusList.data
			const newData: Modal['salesReport']['checkbox']['statusList']['data'] = {}

			listNew.forEach((nameNew: string) => {
				newData[nameNew] = oldData[nameNew] ?? false
			})

			modal.value.salesReport.checkbox.statusList.data = newData
		} // modal.value.salesReport.checkbox.statusList.data

		{
			const oldData = tb.value.productsPaginate.checkbox.statusList.data
			const newData: Modal['salesReport']['checkbox']['statusList']['data'] = {}

			listNew.forEach((nameNew: string) => {
				newData[nameNew] = oldData[nameNew] ?? false
			})

			tb.value.productsPaginate.checkbox.statusList.data = newData
		} // tb.value.productsPaginate.checkbox.statusList.data
	},
	{
		immediate: true
	}
) // tb.value.productsPaginate.data.statusList

watch(
	() => tb.value.productsPaginate.data.remarkStatusList,
	(
		listNew: Tb['productsPaginate']['data']['statusList']
	) => {
		{
			const oldData = modal.value.salesReport.checkbox.remarkStatusList.data
			const newData: Modal['salesReport']['checkbox']['remarkStatusList']['data'] = {}

			listNew.forEach((nameNew: string) => {
				newData[nameNew] = oldData[nameNew] ?? false
			})

			modal.value.salesReport.checkbox.remarkStatusList.data = newData
		} // modal.value.salesReport.checkbox.remarkStatusList.data

		{
			const oldData = tb.value.productsPaginate.checkbox.remarkStatusList.data
			const newData: Modal['salesReport']['checkbox']['remarkStatusList']['data'] = {}

			listNew.forEach((nameNew: string) => {
				newData[nameNew] = oldData[nameNew] ?? false
			})

			tb.value.productsPaginate.checkbox.remarkStatusList.data = newData
		} // tb.value.productsPaginate.checkbox.remarkStatusList.data
	},
	{
		immediate: true
	}
) // tb.value.productsPaginate.data.remarkStatusList
// hook
</script>

<style scoped lang="scss">
@use '@@/scss/pages/api/lazada/index.scss';
</style>
